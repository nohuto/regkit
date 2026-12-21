// Copyright (C) 2026 nohuto
// SPDX-License-Identifier: AGPL-3.0-or-later

#include "dialogs/bitfield_definition_editor.h"

#include "dialogs/bitfield_definition.h"
#include "resource.h"
#include "ui/feedback.h"
#include "win32/file_dialog.h"
#include "win32/translation.h"

#include <win32ui/dialog/combo_box.h>
#include <win32ui/dialog/dialog_window.h>
#include <win32ui/dialog/edit.h>
#include <win32ui/dialog/file_dialog.h>
#include <win32ui/list_view/list_view.h>
#include <win32ui/list_view/sort.h>
#include <win32ui/menu/popup_menu.h>
#include <win32ui/system/strings.h>
#include <win32ui/theme/theme.h>
#include <win32ui/window.h>

#include <commctrl.h>

#include <algorithm>
#include <compare>
#include <optional>
#include <utility>

namespace regkit::editors
{

namespace
{

using bitfield::Definition;
using bitfield::DefinitionFile;
using bitfield::Field;
using bitfield::State;

constexpr unsigned kWidths[] = {8, 16, 32, 64};

std::wstring DefinitionText(std::wstring_view text, const std::wstring* multiline = nullptr)
{
    if (multiline && text == ui::EditorText(*multiline, true))
    {
        return *multiline;
    }
    std::wstring result;
    for (size_t i = 0; i < text.size(); ++i)
    {
        wchar_t ch = text[i];
        if (ch == L'\u241b' && i + 1 < text.size())
        {
            ch = text[++i];
        }
        else if (ch == L'\u2400' || ch == L'\u240a' || ch == L'\u240d')
        {
            ch -= 0x2400;
        }
        result += ch;
    }
    return multiline ? win32ui::PlainLineBreaks(result) : result;
}

int SelectedItemIndex(HWND list)
{
    LPARAM data = -1;
    return ListView_GetSelectedCount(list) == 1 && win32ui::SelectedListViewData(list, &data) ? static_cast<int>(data) : -1;
}

struct FieldEditor
{
    Field field;
    const Definition* parent = nullptr;
    int editing = -1;
    int sort_column = 0;
    bool sort_ascending = true;
    win32ui::SortKeys sort_earlier;
};

struct StateEditor
{
    State state;
    const std::vector<State>* states = nullptr;
    int editing = -1;
    unsigned bit_count = 0;
};

struct Editor
{
    DefinitionFile file;
    std::vector<std::wstring> labels;
    int selected = 0;
    bool single = false;
    bool lock_width = false;
    bool dirty = false;
    bool saved = false;
    bool loading = false;
    bool filtering = false;
    bool updating_combo = false;
    int field_sort_column = 0;
    bool field_sort_ascending = true;
    win32ui::SortKeys field_sort_earlier;

    Definition& definition()
    {
        return file.definitions[static_cast<size_t>(selected)];
    }
};

std::wstring StatesText(const Field& field);

int CALLBACK CompareFieldBits(LPARAM left_data, LPARAM right_data, int column, void* context)
{
    auto* state = static_cast<FieldEditor*>(context);
    const unsigned left = static_cast<unsigned>(left_data);
    const unsigned right = static_cast<unsigned>(right_data);
    int result = 0;
    if (column == 0 || column == 1)
    {
        result = left < right ? -1 : left > right ? 1
                                                  : 0;
    }
    else if (column == 2 && state && state->parent)
    {
        const int left_owner = state->parent->FieldIndexForBit(left);
        const int right_owner = state->parent->FieldIndexForBit(right);
        const std::wstring left_name =
            left_owner >= 0 ? state->parent->fields[static_cast<size_t>(left_owner)].name : std::wstring();
        const std::wstring right_name =
            right_owner >= 0 ? state->parent->fields[static_cast<size_t>(right_owner)].name : std::wstring();
        result = win32ui::CompareListText(left_name, right_name);
    }
    return result;
}

int CALLBACK CompareDefinitionFields(LPARAM left_data, LPARAM right_data, int column, void* context)
{
    auto* state = static_cast<Editor*>(context);
    if (!state || left_data < 0 || right_data < 0)
    {
        return 0;
    }
    const Definition& definition = state->definition();
    const size_t left_index = static_cast<size_t>(left_data);
    const size_t right_index = static_cast<size_t>(right_data);
    if (left_index >= definition.fields.size() || right_index >= definition.fields.size())
    {
        return 0;
    }
    const Field& left = definition.fields[left_index];
    const Field& right = definition.fields[right_index];
    int result = 0;
    switch (column)
    {
    case 0:
        result = win32ui::CompareListText(left.name, right.name);
        break;
    case 1:
        {
            const auto order = left.bits <=> right.bits;
            result = (order > 0) - (order < 0);
        }
        break;
    case 2:
        result = win32ui::CompareListText(StatesText(left), StatesText(right));
        break;
    case 3:
        result = win32ui::CompareListText(left.meaning, right.meaning);
        break;
    default:
        break;
    }
    return result;
}

std::wstring BitsText(const Field& field)
{
    std::wstring text;
    for (size_t i = 0; i < field.bits.size(); ++i)
    {
        if (i > 0)
        {
            text.append(L", ");
        }
        text.append(std::to_wstring(field.bits[i]));
    }
    return text;
}

std::wstring StatesText(const Field& field)
{
    std::wstring text;
    for (size_t i = 0; i < field.states.size(); ++i)
    {
        if (i > 0)
        {
            text.append(L", ");
        }
        text.append(std::to_wstring(field.states[i].value)).append(L"=").append(field.states[i].name);
    }
    return text;
}

struct RowCommand
{
    int id;
    const wchar_t* label;
    const wchar_t* shortcut = nullptr;
};

bool ShowEditListMenu(HWND list, POINT screen, std::initializer_list<RowCommand> commands)
{
    const HWND dialog = GetParent(list);
    HMENU menu = CreatePopupMenu();
    if (!menu)
    {
        return true;
    }
    for (const auto& [id, label, shortcut] : commands)
    {
        const UINT flags = IsWindowEnabled(GetDlgItem(dialog, id)) ? MF_STRING : MF_GRAYED;
        win32ui::AppendMenuItem(menu, flags, id, label, shortcut);
    }
    AppendMenuW(menu, MF_SEPARATOR, 0, nullptr);
    win32ui::AppendListRowCommands(menu, list);
    const int chosen = win32ui::TrackContextMenu(menu, screen, dialog);
    if (!win32ui::RunListRowCommand(list, static_cast<UINT>(chosen)) && chosen != 0)
    {
        SendMessageW(dialog, WM_COMMAND, MAKEWPARAM(chosen, BN_CLICKED), 0);
    }
    return true;
}

bool FieldRowMenu(void*, HWND list, int, POINT screen)
{
    return ShowEditListMenu(list, screen, {{IDC_DEF_ADD, util::Tr(L"Add &Field...")}, {IDC_DEF_EDIT, util::Tr(L"&Edit Field..."), L"Enter"}, {IDC_DEF_REMOVE, util::Tr(L"&Remove Field"), L"Del"}});
}

bool StateRowMenu(void*, HWND list, int, POINT screen)
{
    return ShowEditListMenu(list, screen, {{IDC_FIELD_STATE_ADD, util::Tr(L"Add &State...")}, {IDC_FIELD_STATE_EDIT, util::Tr(L"&Edit State..."), L"Enter"}, {IDC_FIELD_STATE_REMOVE, util::Tr(L"&Remove State"), L"Del"}});
}

void EnableRowButtons(HWND dialog, HWND list, int edit_id, int remove_id)
{
    const UINT count = ListView_GetSelectedCount(list);
    for (const int id : {edit_id, remove_id})
    {
        const bool enabled = id == edit_id ? count == 1 : count > 0;
        const HWND button = GetDlgItem(dialog, id);
        if (!enabled && GetFocus() == button)
        {
            SendMessageW(dialog, WM_NEXTDLGCTL, reinterpret_cast<WPARAM>(list), TRUE);
        }
        EnableWindow(button, enabled);
    }
}

INT_PTR HandleRowNotify(HWND dialog, NMHDR* header, int edit_id, int remove_id)
{
    if (header->code == LVN_ITEMCHANGED)
    {
        EnableRowButtons(dialog, header->hwndFrom, edit_id, remove_id);
    }
    else if (header->code == LVN_ITEMACTIVATE)
    {
        return SendMessageW(dialog, WM_COMMAND, edit_id, 0);
    }
    else if (header->code == LVN_KEYDOWN && GetFocus() == header->hwndFrom)
    {
        const WORD key = reinterpret_cast<NMLVKEYDOWN*>(header)->wVKey;
        if (key == VK_F2 || key == VK_DELETE)
        {
            return SendMessageW(dialog, WM_COMMAND, key == VK_DELETE ? remove_id : edit_id, 0);
        }
    }
    return FALSE;
}

void RemoveSelectedRows(HWND list, auto& items, const auto& refresh)
{
    std::vector<int> indices = win32ui::SelectedListItems(list);
    if (indices.empty())
    {
        return;
    }
    const int first = indices.front();
    for (int& row : indices)
    {
        LPARAM index = -1;
        if (!win32ui::ListViewItemData(list, row, &index) || index < 0 || static_cast<size_t>(index) >= items.size())
        {
            return;
        }
        row = static_cast<int>(index);
    }
    std::ranges::sort(indices, std::ranges::greater{});
    for (const int index : indices)
    {
        items.erase(items.begin() + index);
    }
    refresh();
    win32ui::SelectOnlyListRow(list, std::min(first, ListView_GetItemCount(list) - 1));
}

std::vector<unsigned> CheckedBits(HWND dialog)
{
    const HWND list = GetDlgItem(dialog, IDC_FIELD_BITS);
    std::vector<unsigned> bits;
    for (int row = 0, count = ListView_GetItemCount(list); row < count; ++row)
    {
        LPARAM bit = 0;
        if (ListView_GetCheckState(list, row) && win32ui::ListViewItemData(list, row, &bit))
        {
            bits.push_back(static_cast<unsigned>(bit));
        }
    }
    std::sort(bits.begin(), bits.end());
    return bits;
}

void FillStates(HWND dialog, const std::vector<State>& states, std::optional<uint64_t> select)
{
    const HWND list = GetDlgItem(dialog, IDC_FIELD_STATES);
    ListView_DeleteAllItems(list);
    for (size_t i = 0; i < states.size(); ++i)
    {
        const std::wstring value = std::to_wstring(states[i].value);
        const std::wstring meaning = win32ui::SingleLineText(states[i].meaning);
        LVITEMW item = {};
        item.mask = LVIF_TEXT | LVIF_PARAM;
        item.iItem = static_cast<int>(i);
        item.pszText = const_cast<wchar_t*>(value.c_str());
        item.lParam = static_cast<LPARAM>(i);
        const int row = ListView_InsertItem(list, &item);
        ListView_SetItemText(list, row, 1, const_cast<wchar_t*>(states[i].name.c_str()));
        ListView_SetItemText(list, row, 2, const_cast<wchar_t*>(meaning.c_str()));
        if (select == states[i].value)
        {
            win32ui::SelectOnlyListRow(list, row);
        }
    }
    EnableRowButtons(dialog, list, IDC_FIELD_STATE_EDIT, IDC_FIELD_STATE_REMOVE);
}

INT_PTR CALLBACK StateDialogProc(HWND dialog, UINT message, WPARAM wparam, LPARAM lparam)
{
    auto* state = reinterpret_cast<StateEditor*>(GetWindowLongPtrW(dialog, DWLP_USER));
    if (message == WM_INITDIALOG)
    {
        state = reinterpret_cast<StateEditor*>(lparam);
        SetWindowLongPtrW(dialog, DWLP_USER, reinterpret_cast<LONG_PTR>(state));
        SetWindowTextW(dialog, state->editing < 0 ? util::Tr(L"Add State") : util::Tr(L"Edit State"));
        if (state->editing >= 0)
        {
            SetDlgItemTextW(dialog, IDC_STATE_VALUE, std::to_wstring(state->state.value).c_str());
        }
        SetDlgItemTextW(dialog, IDC_STATE_NAME, ui::EditorText(state->state.name).c_str());
        SetDlgItemTextW(dialog, IDC_STATE_MEANING, ui::EditorText(state->state.meaning, true).c_str());
        win32ui::AllowLineBreaks(GetDlgItem(dialog, IDC_STATE_MEANING));
        win32ui::AnchorDialogControls(dialog, {
                                                  {IDC_STATE_VALUE, win32ui::kAnchorLeft | win32ui::kAnchorTop | win32ui::kAnchorRight},
                                                  {IDC_STATE_NAME, win32ui::kAnchorLeft | win32ui::kAnchorTop | win32ui::kAnchorRight},
                                                  {IDC_STATE_MEANING, win32ui::kAnchorLeft | win32ui::kAnchorTop | win32ui::kAnchorRight | win32ui::kAnchorBottom},
                                                  {IDOK, win32ui::kAnchorRight | win32ui::kAnchorBottom},
                                                  {IDCANCEL, win32ui::kAnchorRight | win32ui::kAnchorBottom},
                                              });
        return TRUE;
    }
    if (message != WM_COMMAND || !state)
    {
        return FALSE;
    }
    if (LOWORD(wparam) == IDCANCEL)
    {
        win32ui::EndDialogWindow(dialog, IDCANCEL);
        return TRUE;
    }
    if (LOWORD(wparam) != IDOK)
    {
        return FALSE;
    }
    State result;
    const std::optional<uint64_t> parsed = win32ui::ParseUnsigned(win32ui::DialogItemText(dialog, IDC_STATE_VALUE), 10, true);
    const unsigned long long value = parsed.value_or(0);
    result.name = DefinitionText(win32ui::DialogItemText(dialog, IDC_STATE_NAME));
    result.meaning = DefinitionText(win32ui::DialogItemText(dialog, IDC_STATE_MEANING), &state->state.meaning);
    const wchar_t* error = nullptr;
    if (!parsed)
    {
        error = util::Tr(L"Invalid number.");
    }
    else if (value > bitfield::WidthMask(state->bit_count))
    {
        error = util::Tr(L"A state value doesn't fit the bits of its field.");
    }
    else if (std::any_of(state->states->begin(), state->states->end(), [&](const State& other) {
                 return other.value == value && &other - state->states->data() != state->editing;
             }))
    {
        error = util::Tr(L"Two states of one field share the same value.");
    }
    else if (result.name.empty() || result.name.size() > bitfield::kMaxNameLength)
    {
        error = util::Tr(L"Every state needs a name of at most 256 characters.");
    }
    else if (result.meaning.size() > bitfield::kMaxMeaningLength)
    {
        error = util::Tr(L"A state meaning is longer than the format allows.");
    }
    if (error)
    {
        ui::ShowError(dialog, error);
        return TRUE;
    }
    result.value = value;
    state->state = std::move(result);
    win32ui::EndDialogWindow(dialog, IDOK);
    return TRUE;
}

void EditState(HWND dialog, FieldEditor* state, bool create)
{
    std::vector<State>& states = state->field.states;
    const int selected = create ? -1 : SelectedItemIndex(GetDlgItem(dialog, IDC_FIELD_STATES));
    if (!create && (selected < 0 || static_cast<size_t>(selected) >= states.size()))
    {
        return;
    }
    if (create && states.size() >= bitfield::kMaxStates)
    {
        ui::ShowError(dialog, util::Tr(L"A field lists more than 256 states."));
        return;
    }
    StateEditor editor;
    editor.states = &states;
    editor.editing = selected;
    editor.bit_count = static_cast<unsigned>(CheckedBits(dialog).size());
    if (editor.bit_count == 0)
    {
        ui::ShowError(dialog, util::Tr(L"Select at least one bit."));
        return;
    }
    if (!create)
    {
        editor.state = states[static_cast<size_t>(selected)];
    }
    if (win32ui::RunProcDialog(dialog, MAKEINTRESOURCEW(IDD_BITFIELD_STATE), StateDialogProc, reinterpret_cast<LPARAM>(&editor)) != IDOK)
    {
        return;
    }
    if (create)
    {
        states.push_back(editor.state);
    }
    else
    {
        states[static_cast<size_t>(selected)] = editor.state;
    }
    std::stable_sort(states.begin(), states.end(), [](const State& left, const State& right) { return left.value < right.value; });
    FillStates(dialog, states, editor.state.value);
}

constexpr int kBitsMenuCheckAll = 1;
constexpr int kBitsMenuUncheckAll = 2;
constexpr int kBitsMenuCopyMask = 3;

bool BitsRowMenu(void*, HWND list, int, POINT screen)
{
    const HWND dialog = GetParent(list);
    const auto* state = reinterpret_cast<const FieldEditor*>(GetWindowLongPtrW(dialog, DWLP_USER));
    LPARAM bit = 0;
    const bool has_bit = state && ListView_GetSelectedCount(list) == 1 && win32ui::SelectedListViewData(list, &bit);
    HMENU menu = CreatePopupMenu();
    if (!menu)
    {
        return true;
    }
    AppendMenuW(menu, MF_STRING, kBitsMenuCheckAll, util::Tr(L"Check All &Bits"));
    AppendMenuW(menu, MF_STRING, kBitsMenuUncheckAll, util::Tr(L"&Uncheck All Bits"));
    AppendMenuW(menu, MF_SEPARATOR, 0, nullptr);
    AppendMenuW(menu, MF_STRING | (has_bit ? 0 : MF_GRAYED), kBitsMenuCopyMask, util::Tr(L"Copy &Mask"));
    win32ui::AppendListRowCommands(menu, list);
    const int chosen = win32ui::TrackContextMenu(menu, screen, dialog);
    if (win32ui::RunListRowCommand(list, static_cast<UINT>(chosen)))
    {
        return true;
    }
    if (chosen == kBitsMenuCheckAll || chosen == kBitsMenuUncheckAll)
    {
        for (int item = ListView_GetItemCount(list) - 1; item >= 0; --item)
        {
            ListView_SetCheckState(list, item, chosen == kBitsMenuCheckAll);
        }
    }
    else if (chosen == kBitsMenuCopyMask && has_bit)
    {
        ui::CopyText(dialog, win32ui::FormatHex(1ull << bit, static_cast<int>(state->parent->bit_width / 4)));
    }
    return true;
}

INT_PTR CALLBACK FieldDialogProc(HWND dialog, UINT message, WPARAM wparam, LPARAM lparam)
{
    auto* state = reinterpret_cast<FieldEditor*>(GetWindowLongPtrW(dialog, DWLP_USER));
    if (message == WM_INITDIALOG)
    {
        state = reinterpret_cast<FieldEditor*>(lparam);
        SetWindowLongPtrW(dialog, DWLP_USER, reinterpret_cast<LONG_PTR>(state));
        SetWindowTextW(dialog, state->editing < 0 ? util::Tr(L"Add Field") : util::Tr(L"Edit Field"));
        SetDlgItemTextW(dialog, IDC_FIELD_NAME, ui::EditorText(state->field.name).c_str());
        SetDlgItemTextW(dialog, IDC_FIELD_MEANING, ui::EditorText(state->field.meaning, true).c_str());
        win32ui::AllowLineBreaks(GetDlgItem(dialog, IDC_FIELD_MEANING));
        const HWND list = GetDlgItem(dialog, IDC_FIELD_BITS);
        static const win32ui::ListViewHooks bits_hooks = win32ui::DialogListHooks(BitsRowMenu);
        static const win32ui::ListViewHooks states_hooks = win32ui::DialogListHooks(StateRowMenu);
        if (!win32ui::SetupDialogList(list, &bits_hooks, LVS_EX_CHECKBOXES, {{util::Tr(L"Bit"), 60}, {util::Tr(L"Mask"), 150}, {util::Tr(L"Field"), 160}}))
        {
            win32ui::EndDialogWindow(dialog, -1);
            return TRUE;
        }
        for (unsigned bit = 0; bit < state->parent->bit_width; ++bit)
        {
            const int owner = state->parent->FieldIndexForBit(bit);
            if (owner >= 0 && owner != state->editing)
            {
                continue;
            }
            const std::wstring text = std::to_wstring(bit);
            LVITEMW item = {};
            item.mask = LVIF_TEXT | LVIF_PARAM;
            item.iItem = ListView_GetItemCount(list);
            item.pszText = const_cast<wchar_t*>(text.c_str());
            item.lParam = static_cast<LPARAM>(bit);
            ListView_InsertItem(list, &item);
            std::wstring mask = win32ui::FormatHex(1ull << bit, static_cast<int>(state->parent->bit_width / 4));
            ListView_SetItemText(list, item.iItem, 1, mask.data());
            if (owner == state->editing && state->editing >= 0)
            {
                ListView_SetItemText(list, item.iItem, 2, const_cast<wchar_t*>(state->field.name.c_str()));
            }
            const bool checked =
                std::find(state->field.bits.begin(), state->field.bits.end(), bit) != state->field.bits.end();
            ListView_SetCheckState(list, item.iItem, checked);
        }
        win32ui::SortListViewItems(list, state->sort_column, false, &state->sort_column, &state->sort_ascending, &state->sort_earlier, CompareFieldBits, state);
        if (!win32ui::SetupDialogList(GetDlgItem(dialog, IDC_FIELD_STATES), &states_hooks, 0, {{util::Tr(L"Value"), 60}, {util::Tr(L"Name"), 120}, {util::Tr(L"Meaning"), 200}}))
        {
            win32ui::EndDialogWindow(dialog, -1);
            return TRUE;
        }
        FillStates(dialog, state->field.states, std::nullopt);
        win32ui::AnchorDialogControls(dialog, {
                                                  {IDC_FIELD_NAME, win32ui::kAnchorLeft | win32ui::kAnchorTop | win32ui::kAnchorRight},
                                                  {IDC_FIELD_MEANING, win32ui::kAnchorLeft | win32ui::kAnchorTop | win32ui::kAnchorRight},
                                                  {IDC_FIELD_STATES, win32ui::kAnchorLeft | win32ui::kAnchorTop | win32ui::kAnchorRight},
                                                  {IDC_FIELD_STATE_ADD, win32ui::kAnchorLeft | win32ui::kAnchorTop},
                                                  {IDC_FIELD_STATE_EDIT, win32ui::kAnchorLeft | win32ui::kAnchorTop},
                                                  {IDC_FIELD_STATE_REMOVE, win32ui::kAnchorLeft | win32ui::kAnchorTop},
                                                  {IDC_FIELD_BITS, win32ui::kAnchorLeft | win32ui::kAnchorTop | win32ui::kAnchorRight | win32ui::kAnchorBottom},
                                                  {IDOK, win32ui::kAnchorRight | win32ui::kAnchorBottom},
                                                  {IDCANCEL, win32ui::kAnchorRight | win32ui::kAnchorBottom},
                                              });
        return TRUE;
    }
    if (message == WM_NOTIFY && state)
    {
        auto* header = reinterpret_cast<NMHDR*>(lparam);
        if (header->idFrom == IDC_FIELD_BITS && header->code == LVN_COLUMNCLICK)
        {
            auto* info = reinterpret_cast<NMLISTVIEW*>(lparam);
            win32ui::SortListViewItems(GetDlgItem(dialog, IDC_FIELD_BITS), info->iSubItem, true, &state->sort_column, &state->sort_ascending, &state->sort_earlier, CompareFieldBits, state);
            return TRUE;
        }
        if (header->idFrom == IDC_FIELD_STATES)
        {
            return HandleRowNotify(dialog, header, IDC_FIELD_STATE_EDIT, IDC_FIELD_STATE_REMOVE);
        }
    }
    if (message != WM_COMMAND || !state)
    {
        return FALSE;
    }
    switch (LOWORD(wparam))
    {
    case IDOK:
        {
            const HWND states = GetDlgItem(dialog, IDC_FIELD_STATES);
            if (lparam && GetFocus() == states && ListView_GetSelectedCount(states) > 0)
            {
                EditState(dialog, state, false);
                return TRUE;
            }
            Field result;
            result.name = DefinitionText(win32ui::DialogItemText(dialog, IDC_FIELD_NAME));
            result.meaning = DefinitionText(win32ui::DialogItemText(dialog, IDC_FIELD_MEANING), &state->field.meaning);
            if (result.name.empty() || result.name.size() > bitfield::kMaxNameLength)
            {
                ui::ShowError(dialog, util::Tr(L"Every field needs a name of at most 256 characters."));
                return TRUE;
            }
            if (result.meaning.size() > bitfield::kMaxMeaningLength)
            {
                ui::ShowError(dialog, util::Tr(L"A field meaning is longer than the format allows."));
                return TRUE;
            }
            for (size_t i = 0; i < state->parent->fields.size(); ++i)
            {
                if (static_cast<int>(i) != state->editing &&
                    win32ui::EqualsInsensitive(state->parent->fields[i].name, result.name))
                {
                    ui::ShowError(dialog, util::Tr(L"Another field already uses that name."));
                    return TRUE;
                }
            }
            result.bits = CheckedBits(dialog);
            if (result.bits.empty())
            {
                ui::ShowError(dialog, util::Tr(L"Select at least one bit."));
                return TRUE;
            }
            const uint64_t limit = bitfield::WidthMask(static_cast<unsigned>(result.bits.size()));
            if (std::any_of(state->field.states.begin(), state->field.states.end(), [limit](const State& entry) { return entry.value > limit; }))
            {
                ui::ShowError(dialog, util::Tr(L"A state value doesn't fit the bits of its field."));
                return TRUE;
            }
            result.states = std::move(state->field.states);
            state->field = std::move(result);
            win32ui::EndDialogWindow(dialog, IDOK);
            return TRUE;
        }
    case IDC_FIELD_STATE_ADD:
    case IDC_FIELD_STATE_EDIT:
        EditState(dialog, state, LOWORD(wparam) == IDC_FIELD_STATE_ADD);
        return TRUE;
    case IDC_FIELD_STATE_REMOVE:
        RemoveSelectedRows(GetDlgItem(dialog, IDC_FIELD_STATES), state->field.states, [&] { FillStates(dialog, state->field.states, std::nullopt); });
        return TRUE;
    case IDCANCEL:
        win32ui::EndDialogWindow(dialog, IDCANCEL);
        return TRUE;
    default:
        return FALSE;
    }
}

void RefreshFieldList(HWND dialog, Editor* state)
{
    const Definition& definition = state->definition();
    const HWND list = GetDlgItem(dialog, IDC_DEF_LIST);
    const win32ui::RedrawScope redraw(list, RDW_INVALIDATE | RDW_NOERASE | RDW_ALLCHILDREN);
    ListView_DeleteAllItems(list);
    for (size_t i = 0; i < definition.fields.size(); ++i)
    {
        const Field& field = definition.fields[i];
        LVITEMW item = {};
        item.mask = LVIF_TEXT | LVIF_PARAM;
        item.iItem = static_cast<int>(i);
        item.pszText = const_cast<wchar_t*>(field.name.c_str());
        item.lParam = static_cast<LPARAM>(i);
        ListView_InsertItem(list, &item);
        const std::wstring bits = BitsText(field);
        ListView_SetItemText(list, item.iItem, 1, const_cast<wchar_t*>(bits.c_str()));
        const std::wstring states = win32ui::SingleLineText(StatesText(field));
        ListView_SetItemText(list, item.iItem, 2, const_cast<wchar_t*>(states.c_str()));
        const std::wstring meaning = win32ui::SingleLineText(field.meaning);
        ListView_SetItemText(list, item.iItem, 3, const_cast<wchar_t*>(meaning.c_str()));
    }
    win32ui::SortListViewItems(list, state->field_sort_column, false, &state->field_sort_column, &state->field_sort_ascending, &state->field_sort_earlier, CompareDefinitionFields, state);
    EnableRowButtons(dialog, list, IDC_DEF_EDIT, IDC_DEF_REMOVE);
}

unsigned SelectedWidth(HWND dialog)
{
    const int index = static_cast<int>(SendDlgItemMessageW(dialog, IDC_DEF_WIDTH, CB_GETCURSEL, 0, 0));
    if (index < 0 || index >= static_cast<int>(_countof(kWidths)))
    {
        return 32;
    }
    return kWidths[index];
}

void SelectWidth(HWND dialog, unsigned width)
{
    for (int i = 0; i < static_cast<int>(_countof(kWidths)); ++i)
    {
        if (kWidths[i] == width)
        {
            SendDlgItemMessageW(dialog, IDC_DEF_WIDTH, CB_SETCURSEL, static_cast<WPARAM>(i), 0);
            return;
        }
    }
}

bool ReadOffset(HWND dialog, unsigned* offset)
{
    const std::wstring text = win32ui::DialogItemText(dialog, IDC_DEF_OFFSET);
    const std::optional<uint64_t> value = text.empty() ? std::optional<uint64_t>(0) : win32ui::ParseUnsigned(text);
    if (!value || *value > bitfield::kMaxByteOffset)
    {
        return false;
    }
    *offset = static_cast<unsigned>(*value);
    return true;
}

void ShowDefinition(HWND dialog, Editor* state)
{
    state->loading = true;
    const Definition& definition = state->definition();
    SetDlgItemTextW(dialog, IDC_DEF_VALUE_NAME, ui::EditorText(definition.value_name).c_str());
    std::vector<std::wstring> paths;
    for (const auto& path : definition.key_paths)
    {
        paths.push_back(ui::EditorText(path));
    }
    SetDlgItemTextW(dialog, IDC_DEF_KEY_PATHS, win32ui::JoinLines(paths).c_str());
    SetDlgItemTextW(dialog, IDC_DEF_COMMENT, ui::EditorText(definition.comment, true).c_str());
    SetDlgItemInt(dialog, IDC_DEF_OFFSET, definition.byte_offset, FALSE);
    SelectWidth(dialog, definition.bit_width);
    RefreshFieldList(dialog, state);
    state->loading = false;
}

void RefreshDefinitionCombo(HWND dialog, Editor* state)
{
    const HWND combo = GetDlgItem(dialog, IDC_DEF_SELECT);
    if (!state->filtering || state->labels.size() != state->file.definitions.size())
    {
        state->labels.clear();
        state->labels.reserve(state->file.definitions.size());
        for (const Definition& definition : state->file.definitions)
        {
            state->labels.push_back(ui::EditorText(bitfield::DisplayName(definition)));
        }
    }
    else if (SendMessageW(combo, CB_GETCOUNT, 0, 0) == static_cast<LRESULT>(state->labels.size()))
    {
        const std::wstring filter = win32ui::WindowText(combo);
        if (filter.empty() || std::ranges::all_of(state->labels, [&](const std::wstring& label) { return win32ui::ContainsInsensitive(label, filter); }))
        {
            if (SendMessageW(combo, CB_GETCURSEL, 0, 0) != CB_ERR)
            {
                state->updating_combo = true;
                const LRESULT selection = SendMessageW(combo, CB_GETEDITSEL, 0, 0);
                SendMessageW(combo, CB_SETCURSEL, static_cast<WPARAM>(-1), 0);
                SetWindowTextW(combo, filter.c_str());
                SendMessageW(combo, CB_SETEDITSEL, 0, selection);
                state->updating_combo = false;
            }
            return;
        }
    }
    state->updating_combo = true;
    win32ui::FilterComboItems(combo, state->labels, state->selected, state->filtering);
    EnableWindow(GetDlgItem(dialog, IDC_DEF_REMOVE_DEF), !state->single && state->file.definitions.size() > 1);
    state->updating_combo = false;
}

bool CommitDefinition(HWND dialog, Editor* state)
{
    Definition draft = state->definition();
    draft.value_name = DefinitionText(win32ui::DialogItemText(dialog, IDC_DEF_VALUE_NAME));
    const std::wstring paths = win32ui::DialogItemText(dialog, IDC_DEF_KEY_PATHS);
    draft.key_paths.clear();
    for (const auto path : win32ui::LineViews(paths))
    {
        if (!path.empty())
        {
            draft.key_paths.push_back(DefinitionText(path));
        }
    }
    draft.comment = DefinitionText(win32ui::DialogItemText(dialog, IDC_DEF_COMMENT), &draft.comment);
    draft.bit_width = SelectedWidth(dialog);
    if (!ReadOffset(dialog, &draft.byte_offset))
    {
        ui::ShowError(dialog, util::Tr(L"The byte offset is out of range."));
        return false;
    }
    std::wstring error;
    if (!bitfield::Validate(&draft, &error))
    {
        ui::ShowError(dialog, error);
        return false;
    }
    if (draft.name.empty() && draft.value_name != state->definition().value_name)
    {
        state->labels.clear();
    }
    state->definition() = std::move(draft);
    return true;
}

bool SaveToFile(HWND owner, const DefinitionFile& file)
{
    std::wstring path;
    const std::wstring suggested = file.definitions.size() == 1
                                       ? bitfield::SuggestedFileName(file.definitions.front().value_name)
                                       : bitfield::SuggestedFileName(file.name);
    if (!ui::ReportUnlessCancelled(owner, win32::ChooseFileToSave(owner, bitfield::FileFilter(), suggested, &path)))
    {
        return false;
    }
    std::wstring error;
    if (!bitfield::Save(path, file, &error))
    {
        ui::ShowError(owner, error);
        return false;
    }
    return true;
}

bool SaveDefinition(HWND dialog, Editor* state)
{
    if (!CommitDefinition(dialog, state))
    {
        return false;
    }
    if (!SaveToFile(dialog, state->file))
    {
        return false;
    }
    state->dirty = false;
    state->saved = true;
    return true;
}

bool DiscardChanges(HWND dialog, Editor* state)
{
    if (!state->dirty)
    {
        return true;
    }
    const int choice = ui::PromptChoice(dialog, util::Tr(L"This definition file has unsaved changes."), util::Tr(L"Bit Definitions"), util::Tr(L"Save"), util::Tr(L"Discard"), util::Tr(L"Cancel"), {70, 80, 70});
    if (choice == IDCANCEL)
    {
        return false;
    }
    if (choice == IDYES)
    {
        return SaveDefinition(dialog, state);
    }
    return true;
}

void LoadIntoEditor(HWND dialog, Editor* state)
{
    if (!DiscardChanges(dialog, state))
    {
        return;
    }
    std::wstring path;
    if (!ui::ReportUnlessCancelled(dialog, win32ui::ChooseFileToOpen(dialog, {.filters = bitfield::FileFilter()}, &path)))
    {
        return;
    }
    DefinitionFile loaded;
    std::wstring error;
    if (!bitfield::Load(path, &loaded, &error))
    {
        ui::ShowError(dialog, error);
        return;
    }
    if (state->lock_width && loaded.definitions.front().bit_width != state->definition().bit_width)
    {
        ui::ShowError(dialog, util::Tr(L"The definition was made for a different value width."));
        return;
    }
    if (state->single)
    {
        loaded.definitions.resize(1);
    }
    state->file = std::move(loaded);
    state->selected = 0;
    state->dirty = false;
    state->saved = true;
    RefreshDefinitionCombo(dialog, state);
    ShowDefinition(dialog, state);
}

void ChangeWidth(HWND dialog, Editor* state)
{
    const unsigned width = SelectedWidth(dialog);
    Definition& definition = state->definition();
    bool affected = false;
    for (const Field& field : definition.fields)
    {
        if (!field.bits.empty() && field.bits.back() >= width)
        {
            affected = true;
            break;
        }
    }
    if (affected)
    {
        const int choice = ui::PromptChoice(dialog, util::Tr(L"Some fields use bits outside the new width. Remove those bits and any states or fields that no longer fit?"), util::Tr(L"Bit Definitions"), util::Tr(L"Remove"), util::Tr(L"Cancel"), L"", {80, 70, 70});
        if (choice != IDYES)
        {
            SelectWidth(dialog, definition.bit_width);
            return;
        }
        for (Field& field : definition.fields)
        {
            std::erase_if(field.bits, [width](unsigned bit) { return bit >= width; });
            const uint64_t limit = bitfield::WidthMask(static_cast<unsigned>(field.bits.size()));
            std::erase_if(field.states, [limit](const bitfield::State& value) { return value.value > limit; });
        }
        std::erase_if(definition.fields, [](const Field& field) { return field.bits.empty(); });
        RefreshFieldList(dialog, state);
    }
    definition.bit_width = width;
    state->dirty = true;
}

void AddOrEditField(HWND dialog, Editor* state, bool create)
{
    const HWND list = GetDlgItem(dialog, IDC_DEF_LIST);
    int selected = create ? -1 : SelectedItemIndex(list);
    if (!create && selected < 0)
    {
        return;
    }
    Definition& definition = state->definition();
    Field field;
    if (!create)
    {
        field = definition.fields[static_cast<size_t>(selected)];
    }
    if (!EditBitfieldField(dialog, &definition, &selected, std::move(field)))
    {
        return;
    }
    state->dirty = true;
    RefreshFieldList(dialog, state);
    if (!create)
    {
        win32ui::SelectOnlyListRow(list, win32ui::FindListViewItemByData(list, selected));
    }
}

void AddDefinition(HWND dialog, Editor* state)
{
    if (!CommitDefinition(dialog, state))
    {
        return;
    }
    Definition fresh;
    fresh.bit_width = state->definition().bit_width;
    fresh.name = util::Tr(L"New definition");
    state->file.definitions.push_back(std::move(fresh));
    state->selected = static_cast<int>(state->file.definitions.size()) - 1;
    state->dirty = true;
    RefreshDefinitionCombo(dialog, state);
    ShowDefinition(dialog, state);
}

void RemoveDefinition(HWND dialog, Editor* state)
{
    if (state->file.definitions.size() <= 1)
    {
        return;
    }
    state->file.definitions.erase(state->file.definitions.begin() + state->selected);
    state->selected = std::min<int>(state->selected, static_cast<int>(state->file.definitions.size()) - 1);
    state->dirty = true;
    RefreshDefinitionCombo(dialog, state);
    ShowDefinition(dialog, state);
}

void RenameFromCombo(HWND dialog, Editor* state)
{
    std::wstring text = DefinitionText(win32ui::DialogItemText(dialog, IDC_DEF_SELECT));
    state->filtering = false;
    if (text.empty() || text == state->definition().name)
    {
        RefreshDefinitionCombo(dialog, state);
        return;
    }
    for (const Definition& other : state->file.definitions)
    {
        if (&other != &state->definition() && other.name == text)
        {
            RefreshDefinitionCombo(dialog, state);
            return;
        }
    }
    state->definition().name = std::move(text);
    state->dirty = true;
    RefreshDefinitionCombo(dialog, state);
}

void SelectDefinition(HWND dialog, Editor* state)
{
    const HWND combo = GetDlgItem(dialog, IDC_DEF_SELECT);
    const int entry = static_cast<int>(SendMessageW(combo, CB_GETCURSEL, 0, 0));
    state->filtering = false;
    if (entry < 0)
    {
        return;
    }
    const int index = static_cast<int>(SendMessageW(combo, CB_GETITEMDATA, static_cast<WPARAM>(entry), 0));
    if (index == state->selected || index < 0 || static_cast<size_t>(index) >= state->file.definitions.size())
    {
        return;
    }
    if (!CommitDefinition(dialog, state))
    {
        RefreshDefinitionCombo(dialog, state);
        return;
    }
    state->selected = index;
    ShowDefinition(dialog, state);
}

INT_PTR CALLBACK DefinitionDialogProc(HWND dialog, UINT message, WPARAM wparam, LPARAM lparam)
{
    auto* state = reinterpret_cast<Editor*>(GetWindowLongPtrW(dialog, DWLP_USER));
    if (message == WM_INITDIALOG)
    {
        state = reinterpret_cast<Editor*>(lparam);
        SetWindowLongPtrW(dialog, DWLP_USER, reinterpret_cast<LONG_PTR>(state));
        for (const unsigned width : kWidths)
        {
            SendDlgItemMessageW(dialog, IDC_DEF_WIDTH, CB_ADDSTRING, 0, reinterpret_cast<LPARAM>(std::to_wstring(width).c_str()));
        }
        EnableWindow(GetDlgItem(dialog, IDC_DEF_WIDTH), !state->lock_width);
        EnableWindow(GetDlgItem(dialog, IDC_DEF_ADD_DEF), !state->single);
        static const win32ui::ListViewHooks hooks = win32ui::DialogListHooks(FieldRowMenu);
        if (!win32ui::SetupDialogList(GetDlgItem(dialog, IDC_DEF_LIST), &hooks, 0, {{util::Tr(L"Field"), 150}, {util::Tr(L"Bits"), 100}, {util::Tr(L"States"), 180}, {util::Tr(L"Meaning"), 320}}))
        {
            win32ui::EndDialogWindow(dialog, -1);
            return TRUE;
        }
        RefreshDefinitionCombo(dialog, state);
        ShowDefinition(dialog, state);
        win32ui::AllowLineBreaks(GetDlgItem(dialog, IDC_DEF_KEY_PATHS));
        win32ui::AllowLineBreaks(GetDlgItem(dialog, IDC_DEF_COMMENT));
        win32ui::AnchorDialogControls(dialog, {
                                                  {IDC_DEF_SELECT, win32ui::kAnchorLeft | win32ui::kAnchorTop | win32ui::kAnchorRight},
                                                  {IDC_DEF_ADD_DEF, win32ui::kAnchorTop | win32ui::kAnchorRight},
                                                  {IDC_DEF_REMOVE_DEF, win32ui::kAnchorTop | win32ui::kAnchorRight},
                                                  {IDC_DEF_VALUE_NAME, win32ui::kAnchorLeft | win32ui::kAnchorTop | win32ui::kAnchorRight},
                                                  {IDC_DEF_KEY_PATHS, win32ui::kAnchorLeft | win32ui::kAnchorTop | win32ui::kAnchorRight},
                                                  {IDC_DEF_COMMENT, win32ui::kAnchorLeft | win32ui::kAnchorTop | win32ui::kAnchorRight},
                                                  {IDC_DEF_LIST, win32ui::kAnchorLeft | win32ui::kAnchorTop | win32ui::kAnchorRight | win32ui::kAnchorBottom},
                                                  {IDC_DEF_ADD, win32ui::kAnchorLeft | win32ui::kAnchorBottom},
                                                  {IDC_DEF_EDIT, win32ui::kAnchorLeft | win32ui::kAnchorBottom},
                                                  {IDC_DEF_REMOVE, win32ui::kAnchorLeft | win32ui::kAnchorBottom},
                                                  {IDC_DEF_OPEN, win32ui::kAnchorRight | win32ui::kAnchorBottom},
                                                  {IDC_DEF_SAVE_AS, win32ui::kAnchorRight | win32ui::kAnchorBottom},
                                                  {IDOK, win32ui::kAnchorRight | win32ui::kAnchorBottom},
                                                  {IDCANCEL, win32ui::kAnchorRight | win32ui::kAnchorBottom},
                                              });
        state->dirty = false;
        return TRUE;
    }
    if (message == WM_NOTIFY && state)
    {
        auto* header = reinterpret_cast<NMHDR*>(lparam);
        if (header->idFrom == IDC_DEF_LIST && header->code == LVN_COLUMNCLICK)
        {
            auto* info = reinterpret_cast<NMLISTVIEW*>(lparam);
            win32ui::SortListViewItems(GetDlgItem(dialog, IDC_DEF_LIST), info->iSubItem, true, &state->field_sort_column, &state->field_sort_ascending, &state->field_sort_earlier, CompareDefinitionFields, state);
            return TRUE;
        }
        if (header->idFrom == IDC_DEF_LIST)
        {
            return HandleRowNotify(dialog, header, IDC_DEF_EDIT, IDC_DEF_REMOVE);
        }
    }
    if (message != WM_COMMAND || !state)
    {
        return FALSE;
    }
    const int id = LOWORD(wparam) == IDOK && lparam && GetFocus() == GetDlgItem(dialog, IDC_DEF_LIST) && ListView_GetSelectedCount(GetFocus()) > 0 ? IDC_DEF_EDIT : LOWORD(wparam);
    const int code = HIWORD(wparam);
    if (id == IDC_DEF_SELECT)
    {
        if (code == CBN_EDITCHANGE)
        {
            if (state->updating_combo)
            {
                return TRUE;
            }
            state->filtering = true;
            RefreshDefinitionCombo(dialog, state);
            return TRUE;
        }
        if (code == CBN_SELCHANGE)
        {
            SelectDefinition(dialog, state);
            return TRUE;
        }
        if (code == CBN_KILLFOCUS && state->filtering)
        {
            RenameFromCombo(dialog, state);
            return TRUE;
        }
        return FALSE;
    }
    if (code == EN_CHANGE && !state->loading)
    {
        state->dirty = true;
        return TRUE;
    }
    if (code == CBN_SELCHANGE && id == IDC_DEF_WIDTH)
    {
        ChangeWidth(dialog, state);
        return TRUE;
    }
    if (state->filtering && (id == IDC_DEF_OPEN || id == IDC_DEF_SAVE_AS || id == IDOK || id == IDCANCEL))
    {
        RenameFromCombo(dialog, state);
    }
    switch (id)
    {
    case IDC_DEF_ADD:
    case IDC_DEF_EDIT:
        AddOrEditField(dialog, state, id == IDC_DEF_ADD);
        return TRUE;
    case IDC_DEF_REMOVE:
        RemoveSelectedRows(GetDlgItem(dialog, IDC_DEF_LIST), state->definition().fields, [&] {
            state->dirty = true;
            RefreshFieldList(dialog, state);
        });
        return TRUE;
    case IDC_DEF_ADD_DEF:
        AddDefinition(dialog, state);
        return TRUE;
    case IDC_DEF_REMOVE_DEF:
        RemoveDefinition(dialog, state);
        return TRUE;
    case IDC_DEF_OPEN:
        LoadIntoEditor(dialog, state);
        return TRUE;
    case IDC_DEF_SAVE_AS:
    case IDOK:
        {
            const bool save = id == IDC_DEF_SAVE_AS || (!state->single && (!state->saved || state->dirty));
            const bool accepted = save ? SaveDefinition(dialog, state) : CommitDefinition(dialog, state);
            if (accepted && id == IDOK)
            {
                win32ui::EndDialogWindow(dialog, IDOK);
            }
            return TRUE;
        }
    case IDCANCEL:
        if (DiscardChanges(dialog, state))
        {
            win32ui::EndDialogWindow(dialog, IDCANCEL);
        }
        return TRUE;
    default:
        return FALSE;
    }
}

INT_PTR RunDefinitionDialog(HWND owner, Editor* state)
{
    return win32ui::RunProcDialog(owner, MAKEINTRESOURCEW(IDD_BITFIELD_DEFINITION), DefinitionDialogProc, reinterpret_cast<LPARAM>(state));
}

} // namespace

bool EditBitfieldField(HWND owner, Definition* parent, int* editing, Field field)
{
    FieldEditor state;
    state.parent = parent;
    state.editing = *editing;
    state.field = std::move(field);
    const INT_PTR outcome = win32ui::RunProcDialog(owner, MAKEINTRESOURCEW(IDD_BITFIELD_FIELD), FieldDialogProc, reinterpret_cast<LPARAM>(&state));
    if (outcome != IDOK)
    {
        return false;
    }
    Definition draft = *parent;
    const unsigned bit = state.field.bits.front();
    if (*editing < 0)
    {
        draft.fields.push_back(std::move(state.field));
    }
    else
    {
        draft.fields[static_cast<size_t>(*editing)] = std::move(state.field);
    }
    std::wstring error;
    if (!bitfield::Validate(&draft, &error))
    {
        ui::ShowError(owner, error);
        return false;
    }
    *parent = std::move(draft);
    *editing = parent->FieldIndexForBit(bit);
    return true;
}

bool EditBitfieldDefinition(HWND owner, Definition* definition, bool lock_width)
{
    if (!definition)
    {
        return false;
    }
    Editor state;
    state.single = true;
    state.lock_width = lock_width;
    state.file.definitions.push_back(*definition);
    Definition& working = state.file.definitions.front();
    if (!bitfield::ValidWidth(working.bit_width))
    {
        working.bit_width = 32;
    }
    if (RunDefinitionDialog(owner, &state) != IDOK)
    {
        return false;
    }
    *definition = std::move(state.file.definitions.front());
    return true;
}

void ShowBitfieldDefinitionEditor(HWND owner, const std::wstring& path)
{
    Editor state;
    if (!path.empty())
    {
        std::wstring error;
        if (!bitfield::Load(path, &state.file, &error))
        {
            ui::ShowError(owner, error);
            return;
        }
        state.saved = true;
    }
    else
    {
        state.file.definitions.emplace_back();
    }
    RunDefinitionDialog(owner, &state);
}

} // namespace regkit::editors
