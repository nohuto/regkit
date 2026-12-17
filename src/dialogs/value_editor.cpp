// Copyright (C) 2026 nohuto
// SPDX-License-Identifier: AGPL-3.0-or-later

#include "dialogs/value_editor.h"

#include "dialogs/binary_editor.h"
#include "dialogs/bitfield_editor.h"
#include "registry/registry_path.h"
#include "registry/value_format.h"
#include "resource.h"
#include "ui/dialog_layout.h"
#include "ui/feedback.h"
#include "win32/text_transform.h"
#include "win32/translation.h"

#include <win32ui/dialog/dialog_window.h>
#include <win32ui/dialog/edit.h>
#include <win32ui/gdi/fonts.h>

#include <commctrl.h>
#include <cwchar>
#include <cwctype>

#include <algorithm>
#include <charconv>
#include <initializer_list>
#include <limits>
#include <span>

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
    int shown_dword_base = 16;
    int shown_qword_base = 16;
    bool accepted = false;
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
    std::wstring value_name;
    std::wstring key_path;
    std::wstring initial_text;
    std::vector<BYTE> initial_data;
    std::vector<BYTE> data;
    bool accepted = false;
    bool read_only = false;
    int number_base = 16;
    int initial_number_base = 16;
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
    const auto found = std::find_if(types.begin(), types.end(), [&](const value_format::TypeLabel& label) { return label.type == type; });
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
        int idx = static_cast<int>(SendMessageW(combo, CB_ADDSTRING, 0, reinterpret_cast<LPARAM>(entry.name)));
        SendMessageW(combo, CB_SETITEMDATA, idx, static_cast<LPARAM>(entry.type));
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

const wchar_t* TraceTypeLabel(DWORD type)
{
    for (const auto& entry : value_format::TypeLabels())
    {
        if (entry.type == type)
        {
            return entry.name;
        }
    }
    return L"REG_BINARY";
}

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

void UpdateTraceGroupLabels(HWND dlg, DWORD type)
{
    if (!dlg)
    {
        return;
    }
    const wchar_t* sz_label = (type == REG_LINK) ? L"REG_LINK" : L"REG_SZ";
    const wchar_t* dword_label = (type == REG_DWORD_BIG_ENDIAN) ? L"REG_DWORD_BIG_ENDIAN" : L"REG_DWORD";
    const wchar_t* raw_label = IsBinaryGroupType(type) ? TraceTypeLabel(type) : L"REG_BINARY";
    SetDlgItemTextW(dlg, IDC_GROUP_REG_SZ, sz_label);
    SetDlgItemTextW(dlg, IDC_GROUP_REG_DWORD, dword_label);
    SetDlgItemTextW(dlg, IDC_GROUP_REG_BINARY, raw_label);
}

void SelectTraceType(HWND dlg, TraceValueDialogState* state, DWORD type)
{
    if (!dlg || !state)
    {
        return;
    }
    state->type = type;
    HWND combo = GetDlgItem(dlg, IDC_TYPE_COMBO);
    if (combo)
    {
        int index = TypeToComboIndex(type);
        SendMessageW(combo, CB_SETCURSEL, index, 0);
    }
    ShowTraceTypeGroup(dlg, type);
    UpdateTraceGroupLabels(dlg, type);
}

DWORD ReadTraceType(HWND dlg, TraceValueDialogState* state)
{
    if (!dlg)
    {
        return state ? state->type : REG_SZ;
    }
    HWND combo = GetDlgItem(dlg, IDC_TYPE_COMBO);
    if (!combo)
    {
        return state ? state->type : REG_SZ;
    }
    int index = static_cast<int>(SendMessageW(combo, CB_GETCURSEL, 0, 0));
    if (index == CB_ERR)
    {
        return state ? state->type : REG_SZ;
    }
    return ComboIndexToType(index);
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

void ChangeNumberBase(HWND dlg, int edit_id, int selected, int hex_id, int dec_id, int bin_id, uint64_t fallback, int* base)
{
    // keep base switching usable when current text is incomplete
    const uint64_t value = win32ui::ParseUnsigned(util::DialogItemText(dlg, edit_id), *base, true).value_or(fallback);
    if (selected == hex_id)
    {
        *base = 16;
    }
    else
    {
        *base = selected == bin_id ? 2 : 10;
    }
    for (const int id : {hex_id, dec_id, bin_id})
    {
        CheckDlgButton(dlg, id, id == selected ? BST_CHECKED : BST_UNCHECKED);
    }
    SetDlgItemTextW(dlg, edit_id, FormatNumberValue(value, *base).c_str());
    SendDlgItemMessageW(dlg, edit_id, EM_SETSEL, 0, -1);
}

void RunBitfieldEditor(HWND dlg, const std::wstring& value_name, const std::wstring& key_path, int edit_id, int base, unsigned bit_count, bool read_only)
{
    const std::optional<uint64_t> value = win32ui::ParseUnsigned(util::DialogItemText(dlg, edit_id), base, true);
    if (!value)
    {
        ui::ShowError(dlg, util::Tr(L"Enter a valid number before editing its bits."));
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

bool ConvertValueData(DWORD from, const std::vector<BYTE>& data, DWORD to, std::vector<BYTE>* out)
{
    if (!out || from == to)
    {
        return false;
    }
    // type codes with flag bits convert as raw bytes
    const auto exact = [](DWORD type) { return value_format::NormalizeType(type) == type ? type : REG_BINARY; };
    const DWORD src = exact(from);
    const DWORD dst = exact(to);
    auto is_text = [](DWORD type) { return type == REG_SZ || type == REG_EXPAND_SZ || type == REG_LINK; };
    auto is_number = [](DWORD type) { return type == REG_DWORD || type == REG_DWORD_BIG_ENDIAN || type == REG_QWORD; };
    auto is_raw = [](DWORD type) { return type == REG_BINARY || type == REG_NONE; };
    auto is_readable = [](const std::wstring& text) {
        return !text.empty() && std::none_of(text.begin(), text.end(), [](wchar_t ch) {
            return iswcntrl(ch) && ch != L'\t' && ch != L'\r' && ch != L'\n';
        });
    };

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
        // malformed sizes have no number to keep
        if (data.size() != src_size)
        {
            return false;
        }
        const uint64_t value = value_format::ReadUnsigned(data, src_size, src == REG_DWORD_BIG_ENDIAN);
        // reject narrowing conversions that would truncate the value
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
        // raw bytes must already match the target integer width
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
    const DWORD type = value_format::NormalizeType(state->type);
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
    state->shown_text = util::DialogItemText(dlg, TraceEditorId(state->type));
    state->shown_dword_base = state->dword_base;
    state->shown_qword_base = state->qword_base;
}

bool TraceEditorUntouched(HWND dlg, const TraceValueDialogState& state, DWORD type)
{
    return type == state.type && state.dword_base == state.shown_dword_base && state.qword_base == state.shown_qword_base &&
           util::DialogItemText(dlg, TraceEditorId(type)) == state.shown_text;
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
    case REG_BINARY:
    case REG_RESOURCE_LIST:
    case REG_FULL_RESOURCE_DESCRIPTOR:
    case REG_RESOURCE_REQUIREMENTS_LIST:
        return IDC_REG_BINARY_EDIT;
    case REG_NONE:
        return IDC_REG_NONE_EDIT;
    default:
        return IDC_REG_SZ_EDIT;
    }
}

bool SerializeTraceEditor(HWND dlg, TraceValueDialogState* state, DWORD type, std::vector<BYTE>* out)
{
    if (!state || !out)
    {
        return false;
    }
    std::vector<BYTE> data;
    bool ok = true;
    switch (type)
    {
    case REG_SZ:
    case REG_EXPAND_SZ:
    case REG_LINK:
        data = TextData(type, util::DialogItemText(dlg, TraceEditorId(type)));
        break;
    case REG_MULTI_SZ:
        {
            std::wstring text = util::DialogItemText(dlg, IDC_REG_MULTI_EDIT);
            data = value_format::MultiStringData(text);
            break;
        }
    case REG_DWORD:
    case REG_DWORD_BIG_ENDIAN:
    case REG_QWORD:
        {
            const bool qword = type == REG_QWORD;
            const int base = qword ? state->qword_base : state->dword_base;
            const auto value = win32ui::ParseUnsigned(util::DialogItemText(dlg, TraceEditorId(type)), base, true);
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
    case REG_BINARY:
        {
            std::wstring text = util::DialogItemText(dlg, IDC_REG_BINARY_EDIT);
            ok = win32ui::ParseHexBytes(text, &data);
            break;
        }
    case REG_RESOURCE_LIST:
    case REG_FULL_RESOURCE_DESCRIPTOR:
    case REG_RESOURCE_REQUIREMENTS_LIST:
        {
            std::wstring text = util::DialogItemText(dlg, IDC_REG_BINARY_EDIT);
            ok = win32ui::ParseHexBytes(text, &data);
            break;
        }
    case REG_NONE:
        {
            std::wstring text = util::DialogItemText(dlg, IDC_REG_NONE_EDIT);
            ok = win32ui::ParseHexBytes(text, &data);
            break;
        }
    default:
        ok = false;
        break;
    }
    if (!ok)
    {
        return false;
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
            state->binary.UpdatePreview(dlg);
            state->none.UpdatePreview(dlg);
            return TRUE;
        }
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
                const DWORD type = ReadTraceType(dlg, state);
                if (type == previous)
                {
                    return TRUE;
                }
                const bool untouched = TraceEditorUntouched(dlg, *state, previous);
                const bool empty_editor = !untouched && util::DialogItemText(dlg, TraceEditorId(previous)).empty();
                std::vector<BYTE> edited;
                if (!untouched && !empty_editor && !SerializeTraceEditor(dlg, state, previous, &edited))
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
                    {
                        const uint64_t fallback = value_format::ReadUnsigned(state->data, sizeof(DWORD), state->type == REG_DWORD_BIG_ENDIAN);
                        ChangeNumberBase(dlg, IDC_REG_DWORD_EDIT, id, IDC_REG_DWORD_HEX, IDC_REG_DWORD_DEC, IDC_REG_DWORD_BIN, fallback, &state->dword_base);
                        return TRUE;
                    }
                case IDC_REG_QWORD_HEX:
                case IDC_REG_QWORD_DEC:
                case IDC_REG_QWORD_BIN:
                    {
                        const uint64_t fallback = value_format::ReadUnsigned(state->data, sizeof(uint64_t));
                        ChangeNumberBase(dlg, IDC_REG_QWORD_EDIT, id, IDC_REG_QWORD_HEX, IDC_REG_QWORD_DEC, IDC_REG_QWORD_BIN, fallback, &state->qword_base);
                        return TRUE;
                    }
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

            if (code == EN_CHANGE)
            {
                if (id == IDC_REG_BINARY_EDIT)
                {
                    state->binary.UpdatePreview(dlg);
                    return TRUE;
                }
                if (id == IDC_REG_NONE_EDIT)
                {
                    state->none.UpdatePreview(dlg);
                    return TRUE;
                }
            }

            if (id == IDOK)
            {
                DWORD type = ReadTraceType(dlg, state);
                if (!TraceEditorUntouched(dlg, *state, type) && !SerializeTraceEditor(dlg, state, type, &state->data))
                {
                    ui::ShowError(dlg, util::Tr(L"Invalid value data."));
                    return TRUE;
                }
                state->type = type;
                state->accepted = true;
                win32ui::EndDialogWindow(dlg, IDOK);
                return TRUE;
            }
            if (id == IDCANCEL)
            {
                state->accepted = false;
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
            state->initial_text = util::DialogItemText(dlg, IDC_EDIT);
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
                win32ui::AnchorDialogControls(dlg, {
                                                       {IDC_VALUE_NAME, win32ui::kAnchorLeft | win32ui::kAnchorTop | win32ui::kAnchorRight},
                                                       {IDC_LABEL, win32ui::kAnchorLeft | win32ui::kAnchorTop | win32ui::kAnchorRight},
                                                       {IDC_EDIT, win32ui::kAnchorLeft | win32ui::kAnchorTop | win32ui::kAnchorRight | win32ui::kAnchorBottom},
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
                case IDC_BITS:
                    RunBitfieldEditor(dlg, state->value_name, state->key_path, IDC_EDIT, state->number_base, state->base_type == REG_QWORD ? 64u : 32u, state->read_only);
                    return TRUE;
                case IDC_HEX:
                case IDC_DEC:
                case IDC_BIN:
                    {
                        size_t width = 0;
                        if (state->base_type == REG_DWORD || state->base_type == REG_DWORD_BIG_ENDIAN)
                        {
                            width = sizeof(DWORD);
                        }
                        else if (state->base_type == REG_QWORD)
                        {
                            width = sizeof(uint64_t);
                        }
                        const uint64_t fallback = value_format::ReadUnsigned(state->initial_data, width, state->base_type == REG_DWORD_BIG_ENDIAN);
                        ChangeNumberBase(dlg, IDC_EDIT, id, IDC_HEX, IDC_DEC, IDC_BIN, fallback, &state->number_base);
                        return TRUE;
                    }
                default:
                    break;
                }
            }

            if (id == IDOK)
            {
                std::wstring base_text = util::DialogItemText(dlg, IDC_EDIT);
                const bool is_number = state->base_type == REG_DWORD || state->base_type == REG_DWORD_BIG_ENDIAN ||
                                       state->base_type == REG_QWORD;
                const bool unchanged =
                    base_text == state->initial_text && (!is_number || state->number_base == state->initial_number_base);
                if (unchanged)
                {
                    state->data = state->initial_data;
                }
                else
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
                state->accepted = true;
                win32ui::EndDialogWindow(dlg, IDOK);
                return TRUE;
            }
            if (id == IDCANCEL)
            {
                state->accepted = false;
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
    if (dialog_result != IDOK || !state.accepted)
    {
        return false;
    }
    result->type = state.type;
    result->data = std::move(state.data);
    return true;
}

bool EditFlaggedValue(HWND owner, const FlaggedValueRequest& request, FlaggedValueResult* result)
{
    if (!result)
    {
        return false;
    }
    ExtendedValueDialogState state;
    state.base_type = request.base_type;
    state.value_name = request.value_name;
    state.key_path = request.key_path;
    state.initial_data.assign(request.data.begin(), request.data.end());
    state.read_only = request.read_only;

    switch (request.base_type)
    {
    case REG_MULTI_SZ:
        state.initial_text = value_format::MultiStringText(state.initial_data);
        break;
    case REG_DWORD:
    case REG_DWORD_BIG_ENDIAN:
    case REG_QWORD:
        {
            const size_t width = state.base_type == REG_QWORD ? sizeof(uint64_t) : sizeof(DWORD);
            const uint64_t value = value_format::ReadUnsigned(state.initial_data, width, state.base_type == REG_DWORD_BIG_ENDIAN);
            state.initial_text = FormatNumberValue(value, state.number_base);
            break;
        }
    default:
        state.initial_text = value_format::StringText(state.initial_data);
        break;
    }

    int dialog_id = IDD_INPUT_BINARY;
    if (request.base_type == REG_MULTI_SZ)
    {
        dialog_id = IDD_MULTI_BINARY;
    }
    else if (request.base_type == REG_DWORD || request.base_type == REG_DWORD_BIG_ENDIAN ||
             request.base_type == REG_QWORD)
    {
        dialog_id = IDD_NUMBER_BINARY;
    }

    const INT_PTR dialog_result = win32ui::RunProcDialog(owner, MAKEINTRESOURCEW(dialog_id), ExtendedValueDialogProc, reinterpret_cast<LPARAM>(&state));
    if (dialog_result != IDOK || !state.accepted)
    {
        return false;
    }
    result->data = std::move(state.data);
    return true;
}

}
