// Copyright (C) 2026 nohuto
// SPDX-License-Identifier: AGPL-3.0-or-later

#include "dialogs/decoder_dialog.h"

#include "dialogs/icon_preview.h"
#include "registry/registry_path.h"
#include "registry/value_decoder.h"
#include "registry/value_format.h"
#include "resource.h"
#include "ui/feedback.h"
#include "win32/translation.h"

#include <win32ui/dialog/combo_box.h>
#include <win32ui/dialog/dialog_layout.h>
#include <win32ui/dialog/dialog_window.h>
#include <win32ui/gdi/buffered_paint.h>
#include <win32ui/gdi/fonts.h>
#include <win32ui/list_view/list_view.h>
#include <win32ui/list_view/sort.h>
#include <win32ui/system/strings.h>
#include <win32ui/system/worker.h>
#include <win32ui/theme/palette.h>
#include <win32ui/theme/theme.h>
#include <win32ui/window.h>
#include <win32ui/window_metrics.h>

#include <algorithm>
#include <cstdlib>
#include <cwchar>
#include <iterator>
#include <memory>
#include <mutex>
#include <span>
#include <type_traits>
#include <utility>

namespace regkit::editors
{

namespace
{

using value_decoder::DecoderEntry;
using value_decoder::DecoderId;
using value_decoder::TransformEntry;
using value_decoder::TransformId;

constexpr size_t kRawBytePreviewLimit = 64 * 1024;
constexpr UINT kIconReady = WM_APP + 1;
constexpr UINT kDpiChanged = 0x02E0;
constexpr UINT kPreviewTimeout = 2000;
constexpr int kPreviewDip = 48;

struct Preview : win32ui::PostedPayload
{
    HWND dialog = nullptr;
    UINT_PTR generation = 0;
    ULONGLONG deadline = 0;
    IconLocation location;
    int pixels = 0;
    std::wstring file;
    win32ui::UniqueIcon icon;
    std::unique_ptr<Preview> next;
};

// callbacks can outlive static destructors, the worker owns both jobs
static_assert(std::is_trivially_destructible_v<std::mutex>);
std::mutex preview_mutex;
UINT_PTR preview_generation = 0;
Preview* active = nullptr;

struct State
{
    const DecodeRequest* request = nullptr;
    std::vector<BYTE> transformed;
    std::vector<TransformEntry> transforms;
    std::vector<DecoderEntry> decoders;
    TransformId transform = TransformId::kNone;
    std::wstring output;
    win32ui::UniqueFont mono_font;
    int icon_index = CB_ERR;
    std::wstring original;
    std::vector<std::wstring> entries;
    std::optional<COLORREF> color;
    std::optional<IconLocation> location;
    UINT_PTR generation = 0;
    std::unique_ptr<Preview> cached;
};

const std::vector<BYTE>& Bytes(const State& state)
{
    return state.transform == TransformId::kNone ? state.request->data : state.transformed;
}

template <typename Entry>
void FillCombo(HWND dialog, int control, const std::vector<Entry>& entries, int selected)
{
    std::vector<std::wstring> names;
    names.reserve(entries.size());
    std::ranges::transform(entries, std::back_inserter(names), &Entry::name);
    const HWND combo = GetDlgItem(dialog, control);
    win32ui::SetComboItems(combo, names);
    win32ui::SetComboIndex(combo, selected);
}

int IndexOfDecoder(const std::vector<DecoderEntry>& entries, DecoderId id)
{
    for (size_t i = 0; i < entries.size(); ++i)
    {
        if (entries[i].id == id)
        {
            return static_cast<int>(i);
        }
    }
    return 0;
}

void ShowOutput(HWND dialog, State* state, std::wstring text, const std::vector<value_decoder::Field>* fields = nullptr)
{
    state->output = std::move(text);
    SetDlgItemTextW(dialog, IDC_EDIT, fields ? L"" : state->output.c_str());
    const HWND list = GetDlgItem(dialog, IDC_DECODE_FIELDS);
    {
        const win32ui::RedrawScope redraw(list, 0);
        win32ui::TextRows rows;
        for (size_t i = 0; fields && i < fields->size(); ++i)
        {
            rows.push_back({(*fields)[i].name, (*fields)[i].value});
        }
        win32ui::SetListRows(list, rows);
        if (ListView_GetColumnWidth(list, 0) > 0)
        {
            win32ui::FitListColumn(list, 0);
        }
        if (ListView_GetColumnWidth(list, 1) > 0)
        {
            ListView_SetColumnWidth(list, 1, LVSCW_AUTOSIZE_USEHEADER);
        }
    }
    ShowWindow(list, fields ? SW_SHOW : SW_HIDE);
    ShowWindow(GetDlgItem(dialog, IDC_EDIT), fields ? SW_HIDE : SW_SHOW);
}

std::wstring FieldsText(const std::vector<value_decoder::Field>& fields)
{
    std::wstring text;
    for (const auto& field : fields)
    {
        text.append(field.name).append(L": ").append(field.value).append(L"\r\n");
    }
    return text;
}

void ShowPreview(HWND dialog, State* state, const wchar_t* reason)
{
    std::vector<value_decoder::Field> fields;
    if (reason)
    {
        fields.push_back({util::Tr(L"Icon preview"), reason});
    }
    fields.push_back({util::Tr(L"Original location"), state->original});
    if (state->location)
    {
        const int selector = state->location->selector;
        fields.push_back({util::Tr(L"Resolved file"), reason ? state->location->path : state->cached->file});
        fields.push_back({selector < 0 ? util::Tr(L"Resource ID") : util::Tr(L"Icon index"), std::to_wstring(std::abs(selector))});
    }
    ShowOutput(dialog, state, FieldsText(fields), &fields);
    ShowWindow(GetDlgItem(dialog, IDC_DECODE_PREVIEW), reason ? SW_HIDE : SW_SHOW);
}

void CALLBACK LoadPreview(PTP_CALLBACK_INSTANCE, void* context)
{
    std::unique_lock lock(preview_mutex);
    std::unique_ptr<Preview> job(static_cast<Preview*>(context));
    while (job)
    {
        if (job->dialog && GetTickCount64() < job->deadline)
        {
            lock.unlock();
            job->icon = LoadPreviewIcon(job->location, job->pixels, &job->file);
            lock.lock();
        }
        auto next = std::move(job->next);
        if (job->dialog && GetTickCount64() < job->deadline)
        {
            win32ui::PostPayload(job->dialog, kIconReady, job->generation, job);
        }
        job = std::move(next);
        active = job.get();
    }
}

void CancelPreview(HWND dialog, State* state)
{
    if (state->generation)
    {
        KillTimer(dialog, state->generation);
        std::lock_guard lock(preview_mutex);
        if (active && active->generation == state->generation)
        {
            active->dialog = nullptr;
        }
        else if (active && active->next && active->next->generation == state->generation)
        {
            active->next.reset();
        }
        state->generation = 0;
    }
    ShowWindow(GetDlgItem(dialog, IDC_DECODE_PREVIEW), SW_HIDE);
}

void ApplyPreview(HWND dialog, State* state, WPARAM generation, LPARAM payload)
{
    auto job = win32ui::TakePayload<Preview>(payload);
    if (generation != state->generation || GetTickCount64() >= job->deadline)
    {
        return;
    }
    CancelPreview(dialog, state);
    if (!job->icon)
    {
        if (!job->file.empty())
        {
            state->location->path = job->file;
        }
        ShowPreview(dialog, state, job->file.empty() ? util::Tr(L"This location is unavailable for preview.") : util::Tr(L"The requested icon could not be loaded."));
        return;
    }
    state->cached = std::move(job);
    ShowPreview(dialog, state, nullptr);
}

void StartPreview(HWND dialog, State* state)
{
    state->location = ParseIconLocation(state->original);
    const auto view = state->request->local_view;
    if (state->location)
    {
        auto& path = state->location->path;
        path = view ? ResolveIconPath(path.c_str(), *view) : L"";
    }
    if (!state->location || state->location->path.empty())
    {
        ShowPreview(dialog, state, view ? util::Tr(L"This location is unavailable for preview.") : util::Tr(L"Icon previews are available for local registry values only."));
        return;
    }
    const int pixels = win32ui::Scale(kPreviewDip, win32ui::WindowDpi(dialog));
    const auto& cached = state->cached;
    if (cached && cached->pixels == pixels && cached->location.selector == state->location->selector && cached->location.path == state->location->path)
    {
        ShowPreview(dialog, state, nullptr);
        return;
    }
    auto job = std::make_unique<Preview>();
    job->dialog = dialog;
    job->deadline = GetTickCount64() + kPreviewTimeout;
    job->location = *state->location;
    job->pixels = pixels;
    {
        std::lock_guard lock(preview_mutex);
        job->generation = ++preview_generation;
        if (active)
        {
            auto& pending = active->next;
            if (pending)
            {
                pending->file = std::move(pending->location.path);
                win32ui::PostPayload(pending->dialog, kIconReady, pending->generation, pending);
            }
            state->generation = job->generation;
            pending = std::move(job);
        }
        else if (TrySubmitThreadpoolCallback(LoadPreview, job.get(), nullptr))
        {
            state->generation = job->generation;
            active = job.release();
        }
    }
    if (!state->generation || !SetTimer(dialog, state->generation, kPreviewTimeout, nullptr))
    {
        CancelPreview(dialog, state);
        ShowPreview(dialog, state, util::Tr(L"The requested icon could not be loaded."));
        return;
    }
    ShowPreview(dialog, state, util::Tr(L"Loading icon..."));
}

void RunDecoder(HWND dialog, State* state)
{
    CancelPreview(dialog, state);
    state->color.reset();
    const int index = static_cast<int>(SendDlgItemMessageW(dialog, IDC_DECODE_FORMAT, CB_GETCURSEL, 0, 0));
    const auto& request = *state->request;
    const bool icon = index >= 0 && index == state->icon_index;
    if (request.type == REG_MULTI_SZ)
    {
        const HWND combo = GetDlgItem(dialog, IDC_DECODE_ENTRY);
        if (icon && state->entries.empty())
        {
            state->entries = value_format::MultiStringItems(request.data);
            std::vector<std::wstring> labels;
            labels.reserve(state->entries.size());
            for (size_t i = 0; i < state->entries.size(); ++i)
            {
                labels.push_back(std::to_wstring(i + 1));
            }
            win32ui::SetComboItems(combo, labels);
            win32ui::SetComboIndex(combo, 0);
        }
        ShowWindow(GetDlgItem(dialog, IDC_DECODE_ENTRY_LABEL), icon ? SW_SHOW : SW_HIDE);
        ShowWindow(combo, icon ? SW_SHOW : SW_HIDE);
        if (icon)
        {
            const auto entry = static_cast<size_t>(SendMessageW(combo, CB_GETCURSEL, 0, 0));
            state->cached.reset();
            state->original = entry < state->entries.size() ? state->entries[entry] : L"";
        }
    }
    if (icon)
    {
        StartPreview(dialog, state);
        return;
    }
    if (index >= static_cast<int>(state->decoders.size()))
    {
        const bool dword = request.type == REG_DWORD;
        state->color = PreviewColor(request.type, request.data, dword && index > static_cast<int>(state->decoders.size()));
        if (!state->color)
        {
            ShowOutput(dialog, state, util::Tr(L"Invalid value data."));
            return;
        }
        const COLORREF color = *state->color;
        wchar_t rgb[12];
        wchar_t hex[8];
        swprintf_s(rgb, L"%u %u %u", GetRValue(color), GetGValue(color), GetBValue(color));
        swprintf_s(hex, L"#%02X%02X%02X", GetRValue(color), GetGValue(color), GetBValue(color));
        std::vector<value_decoder::Field> fields = {{L"RGB", rgb}, {util::Tr(L"Hex"), hex}};
        if (dword)
        {
            fields.push_back({L"Alpha", std::to_wstring(request.data[3])});
        }
        ShowOutput(dialog, state, FieldsText(fields), &fields);
        ShowWindow(GetDlgItem(dialog, IDC_DECODE_PREVIEW), SW_SHOW);
        return;
    }
    if (index < 0)
    {
        return;
    }
    const DecoderId id = state->decoders[static_cast<size_t>(index)].id;
    const std::vector<BYTE>& bytes = Bytes(*state);
    const value_decoder::Decoded decoded = value_decoder::Decode(id, bytes.data(), bytes.size());
    if (!decoded.ok)
    {
        ShowOutput(dialog, state, win32ui::EditLineBreaks(decoded.error));
        return;
    }
    std::wstring text = FieldsText(decoded.fields);
    if (id != DecoderId::kRawBytes)
    {
        ShowOutput(dialog, state, std::move(text), &decoded.fields);
        return;
    }
    // cap formatted preview so large registry values stay responsive
    const size_t shown = std::min(bytes.size(), kRawBytePreviewLimit);
    const std::span<const BYTE> span(bytes.data(), shown);
    text.append(L"\r\n").append(win32ui::HexBytes(span, L' ', true));
    text.append(L"\r\n\r\n").append(win32ui::HexDump(span, 1, false));
    if (shown != bytes.size())
    {
        text.append(L"\r\n\r\n").append(util::TrLabel(L"Bytes shown", std::to_wstring(shown)));
    }
    ShowOutput(dialog, state, std::move(text));
}

void RebuildDecoders(HWND dialog, State* state, bool preview_icon = false)
{
    const std::vector<BYTE>& bytes = Bytes(*state);
    state->decoders = value_decoder::AvailableDecoders(bytes.data(), bytes.size());
    DecoderId wanted = DecoderId::kRawBytes;
    if (state->transform == TransformId::kNone)
    {
        wanted = value_decoder::Suggest(state->request->key_path, state->request->value_name, state->request->type, bytes.size());
    }
    FillCombo(dialog, IDC_DECODE_FORMAT, state->decoders, IndexOfDecoder(state->decoders, wanted));
    state->icon_index = CB_ERR;
    if (state->transform == TransformId::kNone)
    {
        const DWORD type = state->request->type;
        const HWND combo = GetDlgItem(dialog, IDC_DECODE_FORMAT);
        if (((type == REG_SZ || type == REG_EXPAND_SZ) && value_format::DecodeString(bytes, &state->original)) ||
            (type == REG_MULTI_SZ && value_format::HasTypedForm(type, bytes)))
        {
            state->icon_index = static_cast<int>(SendMessageW(combo, CB_ADDSTRING, 0, reinterpret_cast<LPARAM>(util::Tr(L"Icon preview"))));
            if (preview_icon)
            {
                win32ui::SetComboIndex(combo, state->icon_index);
            }
        }
        if (state->request->local_view && (type == REG_SZ || type == REG_DWORD))
        {
            SendMessageW(combo, CB_ADDSTRING, 0, reinterpret_cast<LPARAM>(type == REG_DWORD ? L"COLORREF" : util::Tr(L"Color")));
            if (type == REG_DWORD)
            {
                SendMessageW(combo, CB_ADDSTRING, 0, reinterpret_cast<LPARAM>(L"ARGB"));
            }
        }
    }
    RunDecoder(dialog, state);
}

void ApplyTransform(HWND dialog, State* state)
{
    const int index = static_cast<int>(SendDlgItemMessageW(dialog, IDC_DECODE_ENCODING, CB_GETCURSEL, 0, 0));
    if (index < 0 || static_cast<size_t>(index) >= state->transforms.size())
    {
        return;
    }
    const TransformId id = state->transforms[static_cast<size_t>(index)].id;
    std::vector<BYTE> bytes;
    std::wstring error;
    if (!value_decoder::Transform(id, state->request->type, state->request->data, &bytes, &error))
    {
        CancelPreview(dialog, state);
        state->transformed.clear();
        state->decoders.clear();
        SendDlgItemMessageW(dialog, IDC_DECODE_FORMAT, CB_RESETCONTENT, 0, 0);
        ShowOutput(dialog, state, win32ui::EditLineBreaks(error));
        return;
    }
    state->transform = id;
    state->transformed = std::move(bytes);
    RebuildDecoders(dialog, state);
}

void ConfigureIdentity(HWND dialog, const DecodeRequest& request)
{
    const std::wstring name = request.value_name.empty() ? util::Tr(L"(Default)") : registry_path::DisplayName(request.value_name);
    SetDlgItemTextW(dialog, IDC_VALUE_NAME, name.c_str());
    SendDlgItemMessageW(dialog, IDC_VALUE_NAME, EM_SETREADONLY, TRUE, 0);
    const HWND name_control = GetDlgItem(dialog, IDC_VALUE_NAME);
    SetWindowLongPtrW(name_control, GWL_STYLE, GetWindowLongPtrW(name_control, GWL_STYLE) & ~WS_TABSTOP);
    std::wstring summary = value_format::TypeName(request.type);
    summary.append(L", ").append(value_format::ByteCount(request.data.size()));
    SetDlgItemTextW(dialog, IDC_VALUE_BYTES, summary.c_str());
}

void LayoutPreview(HWND dialog, int, int, const win32ui::FontSet& fonts)
{
    const HWND panel = GetDlgItem(dialog, IDC_DECODE_PREVIEW);
    RECT rect{};
    if (win32ui::ChildRect(dialog, panel, &rect))
    {
        const int pixels = win32ui::Scale(kPreviewDip, fonts.dpi());
        const int width = std::max<int>(pixels, rect.right - rect.left);
        const int height = std::max<int>(pixels, rect.bottom - rect.top);
        win32ui::Place(panel, rect.right - width, rect.top, width, height);
    }
}

INT_PTR CALLBACK DialogProc(HWND dialog, UINT message, WPARAM wparam, LPARAM lparam)
{
    auto* state = reinterpret_cast<State*>(GetWindowLongPtrW(dialog, DWLP_USER));
    if (message == WM_SETFONT && state)
    {
        if (state->mono_font)
        {
            win32ui::SetMonoFont(dialog, {IDC_EDIT}, reinterpret_cast<HFONT>(wparam), &state->mono_font);
        }
        return FALSE;
    }
    if (message == WM_INITDIALOG)
    {
        state = reinterpret_cast<State*>(lparam);
        SetWindowLongPtrW(dialog, DWLP_USER, reinterpret_cast<LONG_PTR>(state));
        ConfigureIdentity(dialog, *state->request);
        SendDlgItemMessageW(dialog, IDC_EDIT, EM_SETREADONLY, TRUE, 0);
        state->transforms = value_decoder::AvailableTransforms(state->request->type, state->request->data);
        FillCombo(dialog, IDC_DECODE_ENCODING, state->transforms, 0);
        win32ui::FitDialogText(dialog);
        win32ui::SetMonoFont(dialog, {IDC_EDIT}, nullptr, &state->mono_font);
        if (!win32ui::SetupDialogList(GetDlgItem(dialog, IDC_DECODE_FIELDS), nullptr, 0, {{util::Tr(L"Property"), 140}, {util::Tr(L"Value"), 200}}))
        {
            win32ui::EndDialogWindow(dialog, -1);
            return TRUE;
        }
        win32ui::AnchorDialogControls(dialog, {
                                                  {IDC_VALUE_NAME, win32ui::kAnchorLeft | win32ui::kAnchorTop | win32ui::kAnchorRight},
                                                  {IDC_VALUE_BYTES, win32ui::kAnchorTop | win32ui::kAnchorRight},
                                                  {IDC_DECODE_ENCODING, win32ui::kAnchorLeft | win32ui::kAnchorTop},
                                                  {IDC_DECODE_FORMAT, win32ui::kAnchorLeft | win32ui::kAnchorTop},
                                                  {IDC_DECODE_PREVIEW, win32ui::kAnchorTop | win32ui::kAnchorRight},
                                                  {IDC_EDIT, win32ui::kAnchorLeft | win32ui::kAnchorTop | win32ui::kAnchorRight | win32ui::kAnchorBottom},
                                                  {IDC_DECODE_FIELDS, win32ui::kAnchorLeft | win32ui::kAnchorTop | win32ui::kAnchorRight | win32ui::kAnchorBottom},
                                                  {IDOK, win32ui::kAnchorRight | win32ui::kAnchorBottom},
                                                  {IDCANCEL, win32ui::kAnchorRight | win32ui::kAnchorBottom},
                                              });
        RebuildDecoders(dialog, state, state->request->preview_icon);
        return TRUE;
    }
    if (!state)
    {
        return FALSE;
    }
    if (message == kIconReady)
    {
        ApplyPreview(dialog, state, wparam, lparam);
        return TRUE;
    }
    if (message == WM_TIMER && state->generation && wparam == state->generation)
    {
        CancelPreview(dialog, state);
        ShowPreview(dialog, state, util::Tr(L"Icon preview timed out."));
        return TRUE;
    }
    if (message == WM_DRAWITEM && wparam == IDC_DECODE_PREVIEW)
    {
        const auto* item = reinterpret_cast<DRAWITEMSTRUCT*>(lparam);
        if (state->color)
        {
            win32ui::PaintColorSwatch(item->hDC, item->rcItem, *state->color);
        }
        else if (state->cached)
        {
            win32ui::PaintIconPreview(item->hDC, item->rcItem, state->cached->icon.get(), win32ui::ThemeBrush(win32ui::ThemeFill::kPanel));
        }
        return TRUE;
    }
    if (message == kDpiChanged && state->icon_index >= 0 && SendDlgItemMessageW(dialog, IDC_DECODE_FORMAT, CB_GETCURSEL, 0, 0) == state->icon_index)
    {
        RunDecoder(dialog, state);
    }
    if ((state->cached || state->color) && (message == WM_THEMECHANGED || message == WM_SYSCOLORCHANGE || message == WM_SETTINGCHANGE))
    {
        InvalidateRect(GetDlgItem(dialog, IDC_DECODE_PREVIEW), nullptr, FALSE);
    }
    if (message == WM_DESTROY)
    {
        CancelPreview(dialog, state);
        MSG queued;
        while (PeekMessageW(&queued, dialog, kIconReady, kIconReady, PM_REMOVE))
        {
            if (queued.message == WM_QUIT)
            {
                PostQuitMessage(static_cast<int>(queued.wParam));
                break;
            }
            win32ui::TakePayload<Preview>(queued.lParam);
        }
    }
    if (message != WM_COMMAND)
    {
        return FALSE;
    }
    const int id = LOWORD(wparam);
    if (HIWORD(wparam) == CBN_SELCHANGE)
    {
        if (id == IDC_DECODE_ENCODING)
        {
            ApplyTransform(dialog, state);
            return TRUE;
        }
        if (id == IDC_DECODE_FORMAT || id == IDC_DECODE_ENTRY)
        {
            RunDecoder(dialog, state);
            return TRUE;
        }
    }
    switch (id)
    {
    case IDOK:
        ui::CopyText(dialog, state->output);
        return TRUE;
    case IDCANCEL:
        win32ui::EndDialogWindow(dialog, IDCANCEL);
        return TRUE;
    default:
        return FALSE;
    }
}

} // namespace

void ShowValueDecoder(HWND owner, const DecodeRequest& request)
{
    State state;
    state.request = &request;
    win32ui::RunProcDialog(owner, MAKEINTRESOURCEW(IDD_DECODE_VALUE), DialogProc, reinterpret_cast<LPARAM>(&state), LayoutPreview);
}

} // namespace regkit::editors
