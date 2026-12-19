// Copyright (C) 2026 nohuto
// SPDX-License-Identifier: AGPL-3.0-or-later

#include "dialogs/value_editor.h"

#include "dialogs/binary_editor.h"
#include "dialogs/bitfield_editor.h"
#include "dialogs/decoder_dialog.h"
#include "registry/registry_path.h"
#include "registry/value_format.h"
#include "resource.h"
#include "ui/feedback.h"
#include "win32/translation.h"

#include <win32ui/dialog/dialog_window.h>
#include <win32ui/dialog/edit.h>
#include <win32ui/gdi/fonts.h>
#include <win32ui/system/strings.h>
#include <win32ui/window.h>

#include <algorithm>
#include <charconv>
#include <cwchar>
#include <cwctype>
#include <initializer_list>
#include <limits>
#include <optional>
#include <span>
#include <utility>

namespace regkit::editors
{

namespace
{

bool IsMultilineEdit(HWND dialog, int id)
{
    HWND edit = GetDlgItem(dialog, id);
    return edit && (GetWindowLongPtrW(edit, GWL_STYLE) & ES_MULTILINE) != 0;
}

struct TraceValueDialogState
{
    std::wstring value_name;
    std::wstring key_path;
    DWORD type = REG_SZ;
    std::vector<BYTE> data;
    std::wstring shown_text;
    bool preserve_empty = true;
    bool read_only = false;
    int dword_base = 16;
    int qword_base = 16;
    BinaryGroupState binary{IDC_REG_BINARY_EDIT, IDC_REG_BINARY_PREVIEW, IDC_REG_BINARY_FORMAT_BYTE, IDC_REG_BINARY_FORMAT_QWORD, IDC_REG_BINARY_TEXT_ANSI, IDC_REG_BINARY_TEXT_UNICODE};
    BinaryGroupState none{IDC_REG_NONE_EDIT, IDC_REG_NONE_PREVIEW, IDC_REG_NONE_FORMAT_BYTE, IDC_REG_NONE_FORMAT_QWORD, IDC_REG_NONE_TEXT_ANSI, IDC_REG_NONE_TEXT_UNICODE};
    win32ui::UniqueFont mono_font;
};

struct ExtendedValueDialogState
{
    DWORD base_type = REG_SZ;
    REGSAM local_view = 0;
    std::wstring value_name;
    std::wstring key_path;
    std::wstring initial_text;
    std::vector<BYTE> data;
    bool read_only = false;
    int number_base = 16;
};

// link targets are stored without a terminator
std::vector<BYTE> TextData(DWORD type, std::wstring_view text)
{
    std::vector<BYTE> data = value_format::StringData(text);
    if (type == REG_LINK)
    {
        data.resize(text.size() * sizeof(wchar_t));
    }
    return data;
}

int TraceEditorId(DWORD type);

DWORD EditorType(DWORD type, std::span<const BYTE> data)
{
    if (type == REG_MULTI_SZ && !data.empty())
    {
        const std::wstring_view units(reinterpret_cast<const wchar_t*>(data.data()), data.size() / sizeof(wchar_t));
        if (units.find_first_of(L"\r\n") != std::wstring_view::npos)
        {
            return REG_BINARY;
        }
    }
    return type;
}

void ConfigureReadOnlyNameField(HWND dlg, const std::wstring& name)
{
    HWND name_value = GetDlgItem(dlg, IDC_VALUE_NAME);
    if (!name_value)
    {
        return;
    }
    SetWindowTextW(name_value, name.empty() ? util::Tr(L"(Default)") : registry_path::DisplayName(name).c_str());
    ShowWindow(name_value, SW_SHOW);
    SendMessageW(name_value, EM_SETREADONLY, TRUE, 0);
    LONG_PTR style = GetWindowLongPtrW(name_value, GWL_STYLE);
    if (style & WS_TABSTOP)
    {
        style &= ~WS_TABSTOP;
        SetWindowLongPtrW(name_value, GWL_STYLE, style);
    }
}

void ConfigureReadOnlyControls(HWND dialog, std::initializer_list<int> edit_ids, std::initializer_list<int> control_ids)
{
    for (const int id : edit_ids)
    {
        SendDlgItemMessageW(dialog, id, EM_SETREADONLY, TRUE, 0);
    }
    for (const int id : control_ids)
    {
        EnableWindow(GetDlgItem(dialog, id), FALSE);
    }
}

int TypeToComboIndex(DWORD type)
{
    const auto types = value_format::TypeLabels();
    const auto found = std::ranges::find(types, type, &value_format::TypeLabel::type);
    // no selection keeps an unlisted type until the user picks one
    return found == types.end() ? -1 : static_cast<int>(found - types.begin());
}

DWORD ComboIndexToType(int index)
{
    const auto types = value_format::TypeLabels();
    return index >= 0 && static_cast<size_t>(index) < types.size() ? types[static_cast<size_t>(index)].type : REG_SZ;
}

void PopulateTraceTypeCombo(HWND dlg)
{
    HWND combo = GetDlgItem(dlg, IDC_TYPE_COMBO);
    if (!combo)
    {
        return;
    }
    SendMessageW(combo, CB_RESETCONTENT, 0, 0);
    for (const auto& entry : value_format::TypeLabels())
    {
        SendMessageW(combo, CB_ADDSTRING, 0, reinterpret_cast<LPARAM>(entry.name));
    }
}

void SetGroupVisibility(HWND dlg, std::span<const int> ids, bool visible)
{
    int cmd = visible ? SW_SHOW : SW_HIDE;
    for (const int id : ids)
    {
        HWND ctrl = GetDlgItem(dlg, id);
        if (ctrl)
        {
            ShowWindow(ctrl, cmd);
        }
    }
}

const int kRegSzGroupIds[] = {IDC_GROUP_REG_SZ, IDC_REG_SZ_EDIT};
const int kRegExpandGroupIds[] = {IDC_GROUP_REG_EXPAND, IDC_REG_EXPAND_EDIT};
const int kRegMultiGroupIds[] = {IDC_GROUP_REG_MULTI, IDC_REG_MULTI_EDIT};
const int kRegDwordGroupIds[] = {IDC_GROUP_REG_DWORD, IDC_REG_DWORD_EDIT, IDC_REG_DWORD_BITS, IDC_REG_DWORD_BASE_GROUP, IDC_REG_DWORD_HEX, IDC_REG_DWORD_DEC, IDC_REG_DWORD_BIN};
const int kRegQwordGroupIds[] = {IDC_GROUP_REG_QWORD, IDC_REG_QWORD_EDIT, IDC_REG_QWORD_BITS, IDC_REG_QWORD_BASE_GROUP, IDC_REG_QWORD_HEX, IDC_REG_QWORD_DEC, IDC_REG_QWORD_BIN};
const int kRegBinaryGroupIds[] = {IDC_GROUP_REG_BINARY, IDC_REG_BINARY_LABEL_HEX, IDC_REG_BINARY_EDIT, IDC_REG_BINARY_LABEL_PREVIEW, IDC_REG_BINARY_PREVIEW, IDC_REG_BINARY_FORMAT_GROUP, IDC_REG_BINARY_FORMAT_BYTE, IDC_REG_BINARY_FORMAT_WORD, IDC_REG_BINARY_FORMAT_DWORD, IDC_REG_BINARY_FORMAT_QWORD, IDC_REG_BINARY_TEXT_GROUP, IDC_REG_BINARY_TEXT_ANSI, IDC_REG_BINARY_TEXT_UNICODE};
const int kRegNoneGroupIds[] = {IDC_GROUP_REG_NONE, IDC_REG_NONE_LABEL_HEX, IDC_REG_NONE_EDIT, IDC_REG_NONE_LABEL_PREVIEW, IDC_REG_NONE_PREVIEW, IDC_REG_NONE_FORMAT_GROUP, IDC_REG_NONE_FORMAT_BYTE, IDC_REG_NONE_FORMAT_WORD, IDC_REG_NONE_FORMAT_DWORD, IDC_REG_NONE_FORMAT_QWORD, IDC_REG_NONE_TEXT_GROUP, IDC_REG_NONE_TEXT_ANSI, IDC_REG_NONE_TEXT_UNICODE};

struct TraceTypeGroup
{
    DWORD type = REG_SZ;
    std::span<const int> ids;
};

const TraceTypeGroup kTraceTypeGroups[] = {
    {REG_SZ, kRegSzGroupIds},
    {REG_EXPAND_SZ, kRegExpandGroupIds},
    {REG_MULTI_SZ, kRegMultiGroupIds},
    {REG_LINK, kRegSzGroupIds},
    {REG_DWORD, kRegDwordGroupIds},
    {REG_DWORD_BIG_ENDIAN, kRegDwordGroupIds},
    {REG_QWORD, kRegQwordGroupIds},
    {REG_BINARY, kRegBinaryGroupIds},
    {REG_RESOURCE_LIST, kRegBinaryGroupIds},
    {REG_FULL_RESOURCE_DESCRIPTOR, kRegBinaryGroupIds},
    {REG_RESOURCE_REQUIREMENTS_LIST, kRegBinaryGroupIds},
    {REG_NONE, kRegNoneGroupIds},
};

bool IsBinaryGroupType(DWORD type)
{
    switch (type)
    {
    case REG_BINARY:
    case REG_RESOURCE_LIST:
    case REG_FULL_RESOURCE_DESCRIPTOR:
    case REG_RESOURCE_REQUIREMENTS_LIST:
        return true;
    default:
        return false;
    }
}

void ShowTraceTypeGroup(HWND dlg, DWORD type)
{
    for (const auto& group : kTraceTypeGroups)
    {
        SetGroupVisibility(dlg, group.ids, false);
    }
    for (const auto& group : kTraceTypeGroups)
    {
        if (group.type == type)
        {
            SetGroupVisibility(dlg, group.ids, true);
            break;
        }
    }
}

void SelectTraceType(HWND dlg, TraceValueDialogState* state, DWORD type)
{
    if (!dlg || !state)
    {
        return;
    }
    state->type = type;
    const int index = TypeToComboIndex(type);
    HWND combo = GetDlgItem(dlg, IDC_TYPE_COMBO);
    if (combo)
    {
        SendMessageW(combo, CB_SETCURSEL, index, 0);
    }
    ShowTraceTypeGroup(dlg, index < 0 ? REG_BINARY : EditorType(type, state->data));
    const bool raw = index >= 0 && (IsBinaryGroupType(type) || type == REG_MULTI_SZ);
    SetDlgItemTextW(dlg, IDC_GROUP_REG_SZ, type == REG_LINK ? L"REG_LINK" : L"REG_SZ");
    SetDlgItemTextW(dlg, IDC_GROUP_REG_DWORD, type == REG_DWORD_BIG_ENDIAN ? L"REG_DWORD_BIG_ENDIAN" : L"REG_DWORD");
    SetDlgItemTextW(dlg, IDC_GROUP_REG_BINARY, raw ? value_format::TypeLabels()[static_cast<size_t>(index)].name : L"REG_BINARY");
}

DWORD ReadTraceType(HWND dlg, const TraceValueDialogState& state)
{
    const HWND combo = GetDlgItem(dlg, IDC_TYPE_COMBO);
    if (!combo)
    {
        return state.type;
    }
    const int index = static_cast<int>(SendMessageW(combo, CB_GETCURSEL, 0, 0));
    return index == CB_ERR ? state.type : ComboIndexToType(index);
}

std::wstring FormatNumberValue(unsigned long long value, int base)
{
    if (base == 16)
    {
        wchar_t buffer[17];
        swprintf_s(buffer, L"%llX", value);
        return buffer;
    }
    if (base == 2)
    {
        char buffer[std::numeric_limits<unsigned long long>::digits];
        const auto result = std::to_chars(buffer, buffer + sizeof(buffer), value, 2);
        return std::wstring(buffer, result.ptr);
    }
    return std::to_wstring(value);
}

void ChangeNumberBase(HWND dlg, int edit_id, int selected, int hex_id, int dec_id, int bin_id, int* base, std::wstring* shown)
{
    const auto value = win32ui::ParseUnsigned(win32ui::DialogItemText(dlg, edit_id), *base, true);
    if (!value)
    {
        selected = *base == 16 ? hex_id : *base == 2 ? bin_id
                                                     : dec_id;
    }
    for (const int id : {hex_id, dec_id, bin_id})
    {
        CheckDlgButton(dlg, id, id == selected ? BST_CHECKED : BST_UNCHECKED);
    }
    if (!value)
    {
        return;
    }
    const auto initial = win32ui::ParseUnsigned(*shown, *base);
    *base = selected == hex_id ? 16 : selected == bin_id ? 2
                                                         : 10;
    if (initial)
    {
        *shown = FormatNumberValue(*initial, *base);
    }
    SetDlgItemTextW(dlg, edit_id, FormatNumberValue(*value, *base).c_str());
    SendDlgItemMessageW(dlg, edit_id, EM_SETSEL, 0, -1);
}

void RunBitfieldEditor(HWND dlg, const std::wstring& value_name, const std::wstring& key_path, int edit_id, int base, unsigned bit_count, bool read_only)
{
    const std::optional<uint64_t> value = win32ui::ParseUnsigned(win32ui::DialogItemText(dlg, edit_id), base, true);
    if (!value)
    {
        ui::ShowError(dlg, util::Tr(L"Enter a valid number before editing its bits."));
        return;
    }
    if (bit_count == 32 && *value > std::numeric_limits<DWORD>::max())
    {
        ui::ShowError(dlg, util::Tr(L"Number is out of range."));
        return;
    }
    BitfieldRequest request;
    request.value_name = value_name;
    request.key_path = key_path;
    request.value = *value;
    request.bit_count = bit_count;
    request.read_only = read_only;
    BitfieldResult result;
    if (!EditBitfield(dlg, request, &result))
    {
        return;
    }
    SetDlgItemTextW(dlg, edit_id, FormatNumberValue(result.value, base).c_str());
    SendDlgItemMessageW(dlg, edit_id, EM_SETSEL, 0, -1);
}

bool ConvertValueData(DWORD from, const std::vector<BYTE>& data, DWORD dst, std::vector<BYTE>* out)
{
    if (!out || from == dst)
    {
        return false;
    }
    const DWORD src = TypeToComboIndex(from) < 0 ? REG_BINARY : from;
    auto is_text = [](DWORD type) { return type == REG_SZ || type == REG_EXPAND_SZ || type == REG_LINK; };
    auto is_number = [](DWORD type) { return type == REG_DWORD || type == REG_DWORD_BIG_ENDIAN || type == REG_QWORD; };
    auto is_raw = [](DWORD type) { return type == REG_BINARY || type == REG_NONE; };
    auto is_readable = [](const std::wstring& text) {
        return !text.empty() && std::none_of(text.begin(), text.end(), [](wchar_t ch) {
            return iswcntrl(ch) && ch != L'\t' && ch != L'\r' && ch != L'\n';
        });
    };

    if ((is_text(src) || src == REG_MULTI_SZ) && !is_raw(dst) && !value_format::HasTypedForm(src, data))
    {
        return false;
    }
    if (is_text(src) && is_text(dst))
    {
        *out = src == REG_LINK || dst == REG_LINK ? TextData(dst, value_format::StringText(data)) : data;
        return true;
    }
    if (is_text(src) && dst == REG_MULTI_SZ)
    {
        *out = value_format::MultiStringData(value_format::StringText(data));
        return true;
    }
    if (src == REG_MULTI_SZ && is_text(dst))
    {
        const std::vector<std::wstring> items = value_format::MultiStringItems(data);
        // converting multiple strings to one would discard item boundaries
        if (items.size() != 1)
        {
            return false;
        }
        *out = TextData(dst, items.front());
        return true;
    }
    if (is_number(src) && is_number(dst))
    {
        const size_t src_size = src == REG_QWORD ? sizeof(unsigned long long) : sizeof(DWORD);
        if (data.size() != src_size)
        {
            return false;
        }
        const uint64_t value = value_format::ReadUnsigned(data, src_size, src == REG_DWORD_BIG_ENDIAN);
        if (dst != REG_QWORD && value > std::numeric_limits<DWORD>::max())
        {
            return false;
        }
        const size_t dst_size = dst == REG_QWORD ? sizeof(unsigned long long) : sizeof(DWORD);
        *out = value_format::UnsignedBytes(value, dst_size, dst == REG_DWORD_BIG_ENDIAN);
        return true;
    }
    if (is_raw(dst))
    {
        *out = data;
        return true;
    }
    if (is_raw(src) && is_number(dst))
    {
        const size_t dst_size = dst == REG_QWORD ? sizeof(unsigned long long) : sizeof(DWORD);
        if (data.size() != dst_size)
        {
            return false;
        }
        *out = data;
        return true;
    }
    if (is_raw(src) && dst == REG_MULTI_SZ)
    {
        const std::vector<std::wstring> items = value_format::MultiStringItems(data);
        if (items.empty() || !std::all_of(items.begin(), items.end(), is_readable))
        {
            return false;
        }
        *out = data;
        return true;
    }
    if (is_raw(src) && is_text(dst))
    {
        std::wstring text;
        if (!value_format::DecodeString(data, &text) || !is_readable(text))
        {
            return false;
        }
        *out = dst == REG_LINK ? TextData(dst, text) : data;
        return true;
    }
    return false;
}

void PopulateTraceValueEditors(HWND dlg, TraceValueDialogState* state)
{
    if (!dlg || !state)
    {
        return;
    }
    const std::vector<BYTE>& data = state->data;
    const bool filled = !data.empty();
    const DWORD type = EditorType(state->type, data);
    switch (type)
    {
    case REG_SZ:
    case REG_LINK:
        SetDlgItemTextW(dlg, IDC_REG_SZ_EDIT, filled ? value_format::StringText(data).c_str() : L"");
        break;
    case REG_EXPAND_SZ:
        SetDlgItemTextW(dlg, IDC_REG_EXPAND_EDIT, filled ? value_format::StringText(data).c_str() : L"");
        break;
    case REG_MULTI_SZ:
        SetDlgItemTextW(dlg, IDC_REG_MULTI_EDIT, filled ? value_format::MultiStringText(data).c_str() : L"");
        break;
    case REG_DWORD:
    case REG_DWORD_BIG_ENDIAN:
    case REG_QWORD:
        {
            std::wstring text;
            if (filled)
            {
                const bool qword = type == REG_QWORD;
                const size_t width = qword ? sizeof(uint64_t) : sizeof(DWORD);
                const uint64_t value = value_format::ReadUnsigned(data, width, type == REG_DWORD_BIG_ENDIAN);
                text = FormatNumberValue(value, qword ? state->qword_base : state->dword_base);
            }
            SetDlgItemTextW(dlg, TraceEditorId(type), text.c_str());
            break;
        }
    case REG_NONE:
        SetDlgItemTextW(dlg, IDC_REG_NONE_EDIT, win32ui::HexByteLines(data).c_str());
        state->none.UpdatePreview(dlg);
        break;
    default:
        SetDlgItemTextW(dlg, IDC_REG_BINARY_EDIT, win32ui::HexByteLines(data).c_str());
        state->binary.UpdatePreview(dlg);
        break;
    }
    state->shown_text = win32ui::DialogItemText(dlg, TraceEditorId(type));
}

bool TraceEditorUntouched(std::wstring_view text, const TraceValueDialogState& state)
{
    return (state.preserve_empty || !state.data.empty()) && text == state.shown_text;
}

int TraceEditorId(DWORD type)
{
    switch (type)
    {
    case REG_EXPAND_SZ:
        return IDC_REG_EXPAND_EDIT;
    case REG_MULTI_SZ:
        return IDC_REG_MULTI_EDIT;
    case REG_DWORD:
    case REG_DWORD_BIG_ENDIAN:
        return IDC_REG_DWORD_EDIT;
    case REG_QWORD:
        return IDC_REG_QWORD_EDIT;
    case REG_SZ:
    case REG_LINK:
        return IDC_REG_SZ_EDIT;
    case REG_NONE:
        return IDC_REG_NONE_EDIT;
    default:
        return IDC_REG_BINARY_EDIT;
    }
}

bool SerializeTraceEditor(std::wstring_view text, const TraceValueDialogState& state, DWORD type, std::vector<BYTE>* out)
{
    std::vector<BYTE> data;
    switch (type)
    {
    case REG_SZ:
    case REG_EXPAND_SZ:
    case REG_LINK:
        data = TextData(type, text);
        break;
    case REG_MULTI_SZ:
        data = value_format::MultiStringData(text);
        break;
    case REG_DWORD:
    case REG_DWORD_BIG_ENDIAN:
    case REG_QWORD:
        {
            const bool qword = type == REG_QWORD;
            const int base = qword ? state.qword_base : state.dword_base;
            const auto value = win32ui::ParseUnsigned(text, base, true);
            if (!value)
            {
                return false;
            }
            if (!qword && *value > std::numeric_limits<DWORD>::max())
            {
                return false;
            }
            const size_t width = qword ? sizeof(uint64_t) : sizeof(DWORD);
            data = value_format::UnsignedBytes(*value, width, type == REG_DWORD_BIG_ENDIAN);
            break;
        }
    default:
        if (!win32ui::ParseHexBytes(text, &data))
        {
            return false;
        }
        break;
    }
    *out = std::move(data);
    return true;
}

INT_PTR CALLBACK CustomValueDialogProc(HWND dlg, UINT msg, WPARAM wparam, LPARAM lparam)
{
    auto* state = reinterpret_cast<TraceValueDialogState*>(GetWindowLongPtrW(dlg, DWLP_USER));
    switch (msg)
    {
    case WM_INITDIALOG:
        {
            state = reinterpret_cast<TraceValueDialogState*>(lparam);
            SetWindowLongPtrW(dlg, DWLP_USER, reinterpret_cast<LONG_PTR>(state));
            PopulateTraceTypeCombo(dlg);
            ConfigureReadOnlyNameField(dlg, state->value_name);
            SelectTraceType(dlg, state, state->type);
            PopulateTraceValueEditors(dlg, state);

            CheckDlgButton(dlg, IDC_REG_DWORD_HEX, BST_CHECKED);
            CheckDlgButton(dlg, IDC_REG_DWORD_DEC, BST_UNCHECKED);
            CheckDlgButton(dlg, IDC_REG_DWORD_BIN, BST_UNCHECKED);
            CheckDlgButton(dlg, IDC_REG_QWORD_HEX, BST_CHECKED);
            CheckDlgButton(dlg, IDC_REG_QWORD_DEC, BST_UNCHECKED);
            CheckDlgButton(dlg, IDC_REG_QWORD_BIN, BST_UNCHECKED);
            state->binary.CheckDefaults(dlg);
            state->none.CheckDefaults(dlg);

            if (state->read_only)
            {
                ConfigureReadOnlyControls(dlg, {IDC_REG_SZ_EDIT, IDC_REG_EXPAND_EDIT, IDC_REG_MULTI_EDIT, IDC_REG_DWORD_EDIT, IDC_REG_QWORD_EDIT, IDC_REG_BINARY_EDIT, IDC_REG_NONE_EDIT}, {IDC_TYPE_COMBO, IDC_REG_DWORD_HEX, IDC_REG_DWORD_DEC, IDC_REG_DWORD_BIN, IDC_REG_QWORD_HEX, IDC_REG_QWORD_DEC, IDC_REG_QWORD_BIN, IDC_REG_BINARY_FORMAT_BYTE, IDC_REG_BINARY_FORMAT_WORD, IDC_REG_BINARY_FORMAT_DWORD, IDC_REG_BINARY_FORMAT_QWORD, IDC_REG_BINARY_TEXT_ANSI, IDC_REG_BINARY_TEXT_UNICODE, IDC_REG_NONE_FORMAT_BYTE, IDC_REG_NONE_FORMAT_WORD, IDC_REG_NONE_FORMAT_DWORD, IDC_REG_NONE_FORMAT_QWORD, IDC_REG_NONE_TEXT_ANSI, IDC_REG_NONE_TEXT_UNICODE});
            }
            win32ui::AllowLineBreaks(GetDlgItem(dlg, IDC_REG_MULTI_EDIT));
            win32ui::AnchorDialogControls(dlg, {
                                                   {IDC_VALUE_NAME, win32ui::kAnchorLeft | win32ui::kAnchorTop | win32ui::kAnchorRight},
                                                   {IDC_GROUP_REG_SZ, win32ui::kAnchorLeft | win32ui::kAnchorTop | win32ui::kAnchorRight | win32ui::kAnchorBottom},
                                                   {IDC_REG_SZ_EDIT, win32ui::kAnchorLeft | win32ui::kAnchorTop | win32ui::kAnchorRight},
                                                   {IDC_GROUP_REG_EXPAND, win32ui::kAnchorLeft | win32ui::kAnchorTop | win32ui::kAnchorRight | win32ui::kAnchorBottom},
                                                   {IDC_REG_EXPAND_EDIT, win32ui::kAnchorLeft | win32ui::kAnchorTop | win32ui::kAnchorRight},
                                                   {IDC_GROUP_REG_MULTI, win32ui::kAnchorLeft | win32ui::kAnchorTop | win32ui::kAnchorRight | win32ui::kAnchorBottom},
                                                   {IDC_REG_MULTI_EDIT, win32ui::kAnchorLeft | win32ui::kAnchorTop | win32ui::kAnchorRight | win32ui::kAnchorBottom},
                                                   {IDC_GROUP_REG_DWORD, win32ui::kAnchorLeft | win32ui::kAnchorTop | win32ui::kAnchorRight | win32ui::kAnchorBottom},
                                                   {IDC_GROUP_REG_QWORD, win32ui::kAnchorLeft | win32ui::kAnchorTop | win32ui::kAnchorRight | win32ui::kAnchorBottom},
                                                   {IDC_GROUP_REG_BINARY, win32ui::kAnchorLeft | win32ui::kAnchorTop | win32ui::kAnchorRight | win32ui::kAnchorBottom},
                                                   {IDC_REG_BINARY_LABEL_HEX, win32ui::kAnchorLeft | win32ui::kAnchorTop},
                                                   {IDC_REG_BINARY_EDIT, win32ui::kAnchorLeft | win32ui::kAnchorTop | win32ui::kAnchorRight | win32ui::kAnchorBottom},
                                                   {IDC_REG_BINARY_LABEL_PREVIEW, win32ui::kAnchorLeft | win32ui::kAnchorBottom},
                                                   {IDC_REG_BINARY_PREVIEW, win32ui::kAnchorLeft | win32ui::kAnchorRight | win32ui::kAnchorBottom},
                                                   {IDC_REG_BINARY_FORMAT_GROUP, win32ui::kAnchorLeft | win32ui::kAnchorBottom},
                                                   {IDC_REG_BINARY_FORMAT_BYTE, win32ui::kAnchorLeft | win32ui::kAnchorBottom},
                                                   {IDC_REG_BINARY_FORMAT_WORD, win32ui::kAnchorLeft | win32ui::kAnchorBottom},
                                                   {IDC_REG_BINARY_FORMAT_DWORD, win32ui::kAnchorLeft | win32ui::kAnchorBottom},
                                                   {IDC_REG_BINARY_FORMAT_QWORD, win32ui::kAnchorLeft | win32ui::kAnchorBottom},
                                                   {IDC_REG_BINARY_TEXT_GROUP, win32ui::kAnchorRight | win32ui::kAnchorBottom},
                                                   {IDC_REG_BINARY_TEXT_ANSI, win32ui::kAnchorRight | win32ui::kAnchorBottom},
                                                   {IDC_REG_BINARY_TEXT_UNICODE, win32ui::kAnchorRight | win32ui::kAnchorBottom},
                                                   {IDC_GROUP_REG_NONE, win32ui::kAnchorLeft | win32ui::kAnchorTop | win32ui::kAnchorRight | win32ui::kAnchorBottom},
                                                   {IDC_REG_NONE_LABEL_HEX, win32ui::kAnchorLeft | win32ui::kAnchorTop},
                                                   {IDC_REG_NONE_EDIT, win32ui::kAnchorLeft | win32ui::kAnchorTop | win32ui::kAnchorRight | win32ui::kAnchorBottom},
                                                   {IDC_REG_NONE_LABEL_PREVIEW, win32ui::kAnchorLeft | win32ui::kAnchorBottom},
                                                   {IDC_REG_NONE_PREVIEW, win32ui::kAnchorLeft | win32ui::kAnchorRight | win32ui::kAnchorBottom},
                                                   {IDC_REG_NONE_FORMAT_GROUP, win32ui::kAnchorLeft | win32ui::kAnchorBottom},
                                                   {IDC_REG_NONE_FORMAT_BYTE, win32ui::kAnchorLeft | win32ui::kAnchorBottom},
                                                   {IDC_REG_NONE_FORMAT_WORD, win32ui::kAnchorLeft | win32ui::kAnchorBottom},
                                                   {IDC_REG_NONE_FORMAT_DWORD, win32ui::kAnchorLeft | win32ui::kAnchorBottom},
                                                   {IDC_REG_NONE_FORMAT_QWORD, win32ui::kAnchorLeft | win32ui::kAnchorBottom},
                                                   {IDC_REG_NONE_TEXT_GROUP, win32ui::kAnchorRight | win32ui::kAnchorBottom},
                                                   {IDC_REG_NONE_TEXT_ANSI, win32ui::kAnchorRight | win32ui::kAnchorBottom},
                                                   {IDC_REG_NONE_TEXT_UNICODE, win32ui::kAnchorRight | win32ui::kAnchorBottom},
                                                   {IDOK, win32ui::kAnchorRight | win32ui::kAnchorBottom},
                                                   {IDCANCEL, win32ui::kAnchorRight | win32ui::kAnchorBottom},
                                               });
            win32ui::SetMonoFont(dlg, {IDC_REG_BINARY_EDIT, IDC_REG_BINARY_PREVIEW, IDC_REG_NONE_EDIT, IDC_REG_NONE_PREVIEW}, nullptr, &state->mono_font);
            return TRUE;
        }
    case WM_TIMER:
        if (state && (wparam == IDC_REG_BINARY_EDIT || wparam == IDC_REG_NONE_EDIT))
        {
            (wparam == IDC_REG_BINARY_EDIT ? state->binary : state->none).UpdatePreview(dlg);
            return TRUE;
        }
        return FALSE;
    case WM_SETFONT:
        if (state)
        {
            if (state->mono_font)
            {
                win32ui::SetMonoFont(dlg, {IDC_REG_BINARY_EDIT, IDC_REG_BINARY_PREVIEW, IDC_REG_NONE_EDIT, IDC_REG_NONE_PREVIEW}, reinterpret_cast<HFONT>(wparam), &state->mono_font);
            }
        }
        return FALSE;
    case WM_COMMAND:
        {
            if (!state)
            {
                return TRUE;
            }
            int id = LOWORD(wparam);
            int code = HIWORD(wparam);
            if (code == CBN_SELCHANGE && id == IDC_TYPE_COMBO)
            {
                const DWORD previous = state->type;
                const DWORD type = ReadTraceType(dlg, *state);
                if (type == previous)
                {
                    return TRUE;
                }
                const DWORD editor = EditorType(previous, state->data);
                const auto text = win32ui::DialogItemText(dlg, TraceEditorId(editor));
                const bool untouched = TraceEditorUntouched(text, *state);
                std::vector<BYTE> edited;
                if (!untouched && !text.empty() && !SerializeTraceEditor(text, *state, editor, &edited))
                {
                    ui::ShowError(dlg, util::Tr(L"The current data isn't valid, so the type can't be changed."));
                    SelectTraceType(dlg, state, previous);
                    return TRUE;
                }
                const auto& current = untouched ? state->data : edited;
                std::vector<BYTE> carried;
                if (!current.empty() && !ConvertValueData(previous, current, type, &carried))
                {
                    const int choice =
                        ui::PromptKeyChoice(dlg, util::Tr(L"The current data can't be represented in this type. Continue and start with an empty value?"), value_format::TypeName(type), util::Tr(L"Change Data Type"), util::Tr(L"Continue"), util::Tr(L"Cancel"), L"", {85, 70, 70});
                    if (choice != IDYES)
                    {
                        SelectTraceType(dlg, state, previous);
                        return TRUE;
                    }
                }
                state->data = std::move(carried);
                state->preserve_empty = false;
                SelectTraceType(dlg, state, type);
                PopulateTraceValueEditors(dlg, state);
                return TRUE;
            }

            if (code == BN_CLICKED)
            {
                switch (id)
                {
                case IDC_REG_DWORD_BITS:
                    RunBitfieldEditor(dlg, state->value_name, state->key_path, IDC_REG_DWORD_EDIT, state->dword_base, 32u, state->read_only);
                    return TRUE;
                case IDC_REG_QWORD_BITS:
                    RunBitfieldEditor(dlg, state->value_name, state->key_path, IDC_REG_QWORD_EDIT, state->qword_base, 64u, state->read_only);
                    return TRUE;
                case IDC_REG_DWORD_HEX:
                case IDC_REG_DWORD_DEC:
                case IDC_REG_DWORD_BIN:
                    ChangeNumberBase(dlg, IDC_REG_DWORD_EDIT, id, IDC_REG_DWORD_HEX, IDC_REG_DWORD_DEC, IDC_REG_DWORD_BIN, &state->dword_base, &state->shown_text);
                    return TRUE;
                case IDC_REG_QWORD_HEX:
                case IDC_REG_QWORD_DEC:
                case IDC_REG_QWORD_BIN:
                    ChangeNumberBase(dlg, IDC_REG_QWORD_EDIT, id, IDC_REG_QWORD_HEX, IDC_REG_QWORD_DEC, IDC_REG_QWORD_BIN, &state->qword_base, &state->shown_text);
                    return TRUE;
                case IDC_REG_BINARY_FORMAT_BYTE:
                case IDC_REG_BINARY_FORMAT_WORD:
                case IDC_REG_BINARY_FORMAT_DWORD:
                case IDC_REG_BINARY_FORMAT_QWORD:
                case IDC_REG_BINARY_TEXT_ANSI:
                case IDC_REG_BINARY_TEXT_UNICODE:
                    state->binary.SelectMode(dlg, id);
                    return TRUE;
                case IDC_REG_NONE_FORMAT_BYTE:
                case IDC_REG_NONE_FORMAT_WORD:
                case IDC_REG_NONE_FORMAT_DWORD:
                case IDC_REG_NONE_FORMAT_QWORD:
                case IDC_REG_NONE_TEXT_ANSI:
                case IDC_REG_NONE_TEXT_UNICODE:
                    state->none.SelectMode(dlg, id);
                    return TRUE;
                default:
                    break;
                }
            }

            if (code == EN_CHANGE && (id == IDC_REG_BINARY_EDIT || id == IDC_REG_NONE_EDIT))
            {
                (id == IDC_REG_BINARY_EDIT ? state->binary : state->none).UpdatePreview(dlg, true);
                return TRUE;
            }

            if (id == IDOK)
            {
                const DWORD type = ReadTraceType(dlg, *state);
                const DWORD editor = EditorType(type, state->data);
                const auto text = win32ui::DialogItemText(dlg, TraceEditorId(editor));
                const bool untouched = type == state->type && TraceEditorUntouched(text, *state);
                if (!untouched && !SerializeTraceEditor(text, *state, editor, &state->data))
                {
                    ui::ShowError(dlg, util::Tr(L"Invalid value data."));
                    return TRUE;
                }
                state->type = type;
                win32ui::EndDialogWindow(dlg, IDOK);
                return TRUE;
            }
            if (id == IDCANCEL)
            {
                win32ui::EndDialogWindow(dlg, IDCANCEL);
                return TRUE;
            }
            break;
        }
    default:
        break;
    }
    return FALSE;
}

INT_PTR CALLBACK ExtendedValueDialogProc(HWND dlg, UINT msg, WPARAM wparam, LPARAM lparam)
{
    auto* state = reinterpret_cast<ExtendedValueDialogState*>(GetWindowLongPtrW(dlg, DWLP_USER));
    switch (msg)
    {
    case WM_INITDIALOG:
        {
            state = reinterpret_cast<ExtendedValueDialogState*>(lparam);
            SetWindowLongPtrW(dlg, DWLP_USER, reinterpret_cast<LONG_PTR>(state));
            SetDlgItemTextW(dlg, IDC_EDIT, state->initial_text.c_str());
            state->initial_text = win32ui::DialogItemText(dlg, IDC_EDIT);
            ConfigureReadOnlyNameField(dlg, state->value_name);

            if (state->base_type == REG_DWORD || state->base_type == REG_DWORD_BIG_ENDIAN || state->base_type == REG_QWORD)
            {
                CheckDlgButton(dlg, IDC_HEX, state->number_base == 16 ? BST_CHECKED : BST_UNCHECKED);
                CheckDlgButton(dlg, IDC_DEC, state->number_base == 10 ? BST_CHECKED : BST_UNCHECKED);
                CheckDlgButton(dlg, IDC_BIN, state->number_base == 2 ? BST_CHECKED : BST_UNCHECKED);
            }
            if (state->read_only)
            {
                ConfigureReadOnlyControls(dlg, {IDC_EDIT}, {IDC_HEX, IDC_DEC, IDC_BIN});
            }
            if (state->base_type == REG_MULTI_SZ)
            {
                win32ui::AllowLineBreaks(GetDlgItem(dlg, IDC_EDIT));
            }
            if (IsMultilineEdit(dlg, IDC_EDIT))
            {
                if (state->base_type != REG_LINK)
                {
                    ShowWindow(GetDlgItem(dlg, IDC_VALUE_PREVIEW), SW_SHOW);
                    EnableWindow(GetDlgItem(dlg, IDC_VALUE_PREVIEW), state->local_view != 0);
                    if (!state->local_view)
                    {
                        SetDlgItemTextW(dlg, IDC_PREVIEW_REASON, util::Tr(L"Icon previews are available for local registry values only."));
                        ShowWindow(GetDlgItem(dlg, IDC_PREVIEW_REASON), SW_SHOW);
                    }
                }
                win32ui::AnchorDialogControls(dlg, {
                                                       {IDC_VALUE_NAME, win32ui::kAnchorLeft | win32ui::kAnchorTop | win32ui::kAnchorRight},
                                                       {IDC_LABEL, win32ui::kAnchorLeft | win32ui::kAnchorTop | win32ui::kAnchorRight},
                                                       {IDC_EDIT, win32ui::kAnchorLeft | win32ui::kAnchorTop | win32ui::kAnchorRight | win32ui::kAnchorBottom},
                                                       {IDC_VALUE_PREVIEW, win32ui::kAnchorRight | win32ui::kAnchorTop},
                                                       {IDC_PREVIEW_REASON, win32ui::kAnchorLeft | win32ui::kAnchorRight | win32ui::kAnchorBottom},
                                                       {IDOK, win32ui::kAnchorRight | win32ui::kAnchorBottom},
                                                       {IDCANCEL, win32ui::kAnchorRight | win32ui::kAnchorBottom},
                                                   });
            }
            return TRUE;
        }
    case WM_COMMAND:
        {
            if (!state)
            {
                return TRUE;
            }
            int id = LOWORD(wparam);
            int code = HIWORD(wparam);

            if (code == BN_CLICKED)
            {
                switch (id)
                {
                case IDC_VALUE_PREVIEW:
                    {
                        if (state->local_view)
                        {
                            const auto text = win32ui::DialogItemText(dlg, IDC_EDIT);
                            auto data = state->base_type == REG_MULTI_SZ ? value_format::MultiStringData(text) : value_format::StringData(text);
                            ShowValueDecoder(dlg, {state->value_name, state->key_path, state->base_type, std::move(data), state->local_view, true});
                        }
                        return TRUE;
                    }
                case IDC_BITS:
                    RunBitfieldEditor(dlg, state->value_name, state->key_path, IDC_EDIT, state->number_base, state->base_type == REG_QWORD ? 64u : 32u, state->read_only);
                    return TRUE;
                case IDC_HEX:
                case IDC_DEC:
                case IDC_BIN:
                    ChangeNumberBase(dlg, IDC_EDIT, id, IDC_HEX, IDC_DEC, IDC_BIN, &state->number_base, &state->initial_text);
                    return TRUE;
                default:
                    break;
                }
            }

            if (id == IDOK)
            {
                std::wstring base_text = win32ui::DialogItemText(dlg, IDC_EDIT);
                if (base_text != state->initial_text)
                {
                    std::vector<BYTE> base_data;
                    switch (state->base_type)
                    {
                    case REG_SZ:
                    case REG_EXPAND_SZ:
                    case REG_LINK:
                        base_data = TextData(state->base_type, base_text);
                        break;
                    case REG_MULTI_SZ:
                        base_data = value_format::MultiStringData(base_text);
                        break;
                    case REG_DWORD:
                    case REG_DWORD_BIG_ENDIAN:
                    case REG_QWORD:
                        {
                            const std::optional<uint64_t> parsed = win32ui::ParseUnsigned(base_text, state->number_base, true);
                            if (!parsed)
                            {
                                ui::ShowError(dlg, util::Tr(L"Invalid number."));
                                return TRUE;
                            }
                            const bool qword = state->base_type == REG_QWORD;
                            if (!qword && *parsed > std::numeric_limits<DWORD>::max())
                            {
                                ui::ShowError(dlg, util::Tr(L"Number is out of range."));
                                return TRUE;
                            }
                            const size_t width = qword ? sizeof(uint64_t) : sizeof(DWORD);
                            base_data = value_format::UnsignedBytes(*parsed, width, state->base_type == REG_DWORD_BIG_ENDIAN);
                            break;
                        }
                    default:
                        ui::ShowError(dlg, util::Tr(L"Invalid value data."));
                        return TRUE;
                    }
                    state->data = std::move(base_data);
                }
                win32ui::EndDialogWindow(dlg, IDOK);
                return TRUE;
            }
            if (id == IDCANCEL)
            {
                win32ui::EndDialogWindow(dlg, IDCANCEL);
                return TRUE;
            }
            break;
        }
    default:
        break;
    }
    return FALSE;
}

}

bool EditValueBits(HWND owner, const BitsRequest& request, std::vector<BYTE>* data)
{
    if (!data)
    {
        return false;
    }
    BitfieldRequest bits;
    bits.value_name = request.value_name;
    bits.key_path = request.key_path;
    bits.read_only = request.read_only;
    const std::span<const BYTE> source = request.data;
    const bool big_endian = request.base_type == REG_DWORD_BIG_ENDIAN;

    if ((request.base_type == REG_DWORD || big_endian) && source.size() == sizeof(DWORD))
    {
        bits.bit_count = 32;
        bits.value = value_format::ReadUnsigned(source, sizeof(DWORD), big_endian);
    }
    else if (request.base_type == REG_QWORD && source.size() == sizeof(uint64_t))
    {
        bits.bit_count = 64;
        bits.value = value_format::ReadUnsigned(source, sizeof(uint64_t));
    }
    else
    {
        if (source.empty())
        {
            ui::ShowError(owner, util::Tr(L"This value has no data to edit as bits."));
            return false;
        }
        bits.data = source;
    }

    BitfieldResult result;
    if (!EditBitfield(owner, bits, &result))
    {
        return false;
    }
    if (!bits.data.empty())
    {
        *data = std::move(result.data);
        return true;
    }
    *data = value_format::UnsignedBytes(result.value, bits.bit_count / 8, big_endian);
    return true;
}

bool EditCustomValue(HWND owner, const CustomValueRequest& request, CustomValueResult* result)
{
    if (!result)
    {
        return false;
    }
    TraceValueDialogState state;
    state.value_name = request.value_name;
    state.key_path = request.key_path;
    state.type = request.type;
    state.data = request.data;
    state.read_only = request.read_only;
    const INT_PTR dialog_result = win32ui::RunProcDialog(owner, MAKEINTRESOURCEW(IDD_CUSTOM_VALUE), CustomValueDialogProc, reinterpret_cast<LPARAM>(&state));
    if (dialog_result != IDOK)
    {
        return false;
    }
    result->type = state.type;
    result->data = std::move(state.data);
    return true;
}

bool EditFlaggedValue(HWND owner, const FlaggedValueRequest& request, std::vector<BYTE>* result)
{
    if (!result)
    {
        return false;
    }
    if (EditorType(request.base_type, request.data) == REG_BINARY)
    {
        return EditBinary(owner, {request.value_name, request.key_path, request.data, request.read_only}, result);
    }
    ExtendedValueDialogState state;
    state.base_type = request.base_type;
    state.value_name = request.value_name;
    state.key_path = request.key_path;
    state.data.assign(request.data.begin(), request.data.end());
    state.read_only = request.read_only;

    if (request.base_type == REG_SZ || request.base_type == REG_EXPAND_SZ || request.base_type == REG_MULTI_SZ)
    {
        state.local_view = static_cast<REGSAM>(SendMessageW(owner, kQueryPreviewView, 0, 0));
    }
    int dialog_id = IDD_INPUT_BINARY;
    switch (request.base_type)
    {
    case REG_MULTI_SZ:
        dialog_id = IDD_MULTI_BINARY;
        state.initial_text = value_format::MultiStringText(state.data);
        break;
    case REG_DWORD:
    case REG_DWORD_BIG_ENDIAN:
    case REG_QWORD:
        {
            dialog_id = IDD_NUMBER_BINARY;
            const size_t width = state.base_type == REG_QWORD ? sizeof(uint64_t) : sizeof(DWORD);
            const uint64_t value = value_format::ReadUnsigned(state.data, width, state.base_type == REG_DWORD_BIG_ENDIAN);
            state.initial_text = FormatNumberValue(value, state.number_base);
            break;
        }
    default:
        state.initial_text = value_format::StringText(state.data);
        break;
    }

    const INT_PTR dialog_result = win32ui::RunProcDialog(owner, MAKEINTRESOURCEW(dialog_id), ExtendedValueDialogProc, reinterpret_cast<LPARAM>(&state));
    if (dialog_result != IDOK)
    {
        return false;
    }
    *result = std::move(state.data);
    return true;
}

}
