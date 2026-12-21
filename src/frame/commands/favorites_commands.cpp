// Copyright (C) 2026 nohuto
// SPDX-License-Identifier: AGPL-3.0-or-later

#include "frame/window_impl.h"

#include "frame/commands/command_detail.h"
#include "registry/registry_path.h"
#include "resource.h"
#include "ui/feedback.h"
#include "win32/file_dialog.h"
#include "win32/registry_native.h"
#include "win32/registry_view.h"
#include "win32/translation.h"

#include <win32ui/dialog/combo_box.h>
#include <win32ui/dialog/dialog_window.h>
#include <win32ui/dialog/text_prompt.h>
#include <win32ui/list_view/list_view.h>
#include <win32ui/menu/popup_menu.h>
#include <win32ui/system/error_text.h>
#include <win32ui/system/paths.h>
#include <win32ui/system/strings.h>
#include <win32ui/theme/theme.h>
#include <win32ui/window.h>

#include <strsafe.h>

#include <algorithm>
#include <numeric>
#include <ranges>
#include <string_view>
#include <utility>

namespace regkit
{
using namespace command_detail;

namespace
{

using workspace::Favorite;

struct State
{
    const workspace::Settings& settings;
    Favorite current;
    std::vector<Favorite> original;
    std::vector<Favorite> rows;
    std::vector<int> selection;
    int selected = -1;
};

const wchar_t* ViewName(REGSAM view)
{
    return view ? util::Tr(L"32-bit view") : util::Tr(L"Default view");
}

std::wstring_view FavoriteName(const Favorite& row)
{
    return row.label.empty() ? registry_path::LeafView(row.path) : row.label;
}

std::wstring MenuText(std::wstring_view text, size_t limit)
{
    auto label = win32ui::MenuName(std::wstring(text.substr(0, limit + 1)), limit);
    std::ranges::replace_if(label, [](wchar_t ch) { return ch < L' ' || (ch >= 0x7f && ch <= 0x9f); }, L' ');
    return label;
}

std::wstring CheckFavorite(const Favorite& favorite, const workspace::Settings& settings)
{
    if (const auto* reason = favorite.TargetError())
    {
        return reason;
    }
    if (favorite.view && !win32::HasAlternateView())
    {
        return util::Tr(L"The favorite is unavailable in this registry view.");
    }
    const auto split = favorite.path.find(L'\\');
    const HKEY key = registry_path::RootFromName(std::wstring_view(favorite.path).substr(0, split));
    if (!key && settings.simple_mode)
    {
        return util::Tr(L"Turn off Simple Mode in the View menu.");
    }
    if (key && !util::IsLocalRoot(key) && !settings.show_extra_hives)
    {
        const auto* detail = util::Tr(L"In a local tab, turn on Show Extra Root Keys in the View menu.");
        return settings.simple_mode ? util::TrDetail(L"Turn off Simple Mode in the View menu.", detail) : detail;
    }
    LONG result = ERROR_SUCCESS;
    if (!key)
    {
        util::OpenNativeRegistryKey(L"\\" + favorite.path, KEY_QUERY_VALUE, true, &result);
    }
    else
    {
        win32ui::UniqueHKey handle;
        const auto subkey = split == favorite.path.npos ? std::wstring() : favorite.path.substr(split + 1);
        const REGSAM view = favorite.view ? favorite.view : win32::kDefaultRegistryView;
        result = util::OpenRegistryPath(key, subkey, KEY_QUERY_VALUE | view, true, &handle);
    }
    if (result == ERROR_FILE_NOT_FOUND || result == ERROR_PATH_NOT_FOUND)
    {
        return util::Tr(L"Registry path not found.");
    }
    return result == ERROR_SUCCESS ? std::wstring() : win32ui::FormatWin32Error(result);
}

int PromptLabel(HWND owner, const std::vector<Favorite>& rows, Favorite* favorite)
{
    std::wstring error;
    if (!favorite->Validate(&error))
    {
        ui::ShowError(owner, util::TrDetail(L"Failed to save favorites.", error));
        return -1;
    }
    const auto found = std::ranges::find_if(rows, [&](const Favorite& row) { return row.SameTarget(*favorite); });
    std::wstring_view leaf;
    if (found != rows.end())
    {
        *favorite = *found;
    }
    else
    {
        leaf = FavoriteName(*favorite);
        favorite->label = leaf;
    }
    const DWORD result = win32ui::PromptText(owner, {.title = util::Tr(L"Add to Favorites"), .label = util::Tr(L"Label")}, &favorite->label);
    if (result == ERROR_CANCELLED)
    {
        return -1;
    }
    if (result != ERROR_SUCCESS)
    {
        ui::ShowError(owner, util::TrError(L"Failed to save favorites.", result));
        return -1;
    }
    if (leaf.find(L'\t') != leaf.npos && favorite->label == leaf)
    {
        favorite->label.clear();
    }
    return static_cast<int>(found - rows.begin());
}

INT_PTR CALLBACK FavoriteProc(HWND dialog, UINT message, WPARAM wparam, LPARAM lparam)
{
    auto* state = reinterpret_cast<State*>(GetWindowLongPtrW(dialog, DWLP_USER));
    if (message == WM_INITDIALOG)
    {
        state = reinterpret_cast<State*>(lparam);
        SetWindowLongPtrW(dialog, DWLP_USER, reinterpret_cast<LONG_PTR>(state));
        const auto& row = state->rows[state->selected];
        const HWND combo = GetDlgItem(dialog, IDC_FAVORITE_VIEW);
        win32ui::SetComboItems(combo, {ViewName(0), ViewName(win32::kAlternateRegistryView)});
        win32ui::SetComboIndex(combo, row.view ? 1 : 0);
        if (!SetDlgItemTextW(dialog, IDC_EDIT, row.label.c_str()) || !SetDlgItemTextW(dialog, IDC_FAVORITE_PATH, row.path.c_str()) ||
            SendMessageW(combo, CB_GETCOUNT, 0, 0) != 2 || SendMessageW(combo, CB_GETCURSEL, 0, 0) == CB_ERR)
        {
            win32ui::EndDialogWindow(dialog, -1);
            return TRUE;
        }
        return TRUE;
    }
    if (message != WM_COMMAND || !state)
    {
        return FALSE;
    }
    switch (LOWORD(wparam))
    {
    case IDOK:
        {
            const auto view = SendDlgItemMessageW(dialog, IDC_FAVORITE_VIEW, CB_GETCURSEL, 0, 0);
            Favorite row{win32ui::DialogItemText(dialog, IDC_FAVORITE_PATH), win32ui::DialogItemText(dialog, IDC_EDIT), view ? win32::kAlternateRegistryView : 0};
            std::wstring error;
            if (!row.Validate(&error))
            {
                ui::ShowError(dialog, error);
                return TRUE;
            }
            auto& target = state->rows[state->selected];
            if (!target.SameTarget(row) && std::ranges::any_of(state->rows, [&](const Favorite& other) { return other.SameTarget(row); }))
            {
                ui::ShowError(dialog, util::TrError(L"Failed to save favorites.", ERROR_ALREADY_EXISTS));
                return TRUE;
            }
            target = std::move(row);
            win32ui::EndDialogWindow(dialog, IDOK);
            return TRUE;
        }
    case IDCANCEL:
        win32ui::EndDialogWindow(dialog, IDCANCEL);
        return TRUE;
    default:
        return FALSE;
    }
}

void ReadSelection(HWND dialog, State* state)
{
    state->selection = win32ui::SelectedListItems(GetDlgItem(dialog, IDC_FAVORITES));
    state->selected = state->selection.size() == 1 ? state->selection.front() : -1;
}

bool CommandEnabled(const State* state, int id)
{
    const auto& selection = state->selection;
    switch (id)
    {
    case IDC_FAVORITE_ADD:
        return !state->current.path.empty();
    case IDC_FAVORITE_EDIT:
    case IDC_FAVORITE_GO:
        return state->selected >= 0;
    case IDC_FAVORITE_REMOVE:
        return !selection.empty();
    case IDC_FAVORITE_UP:
        return !selection.empty() && selection.front() > 0;
    case IDC_FAVORITE_DOWN:
        return !selection.empty() && selection.back() + 1 < static_cast<int>(state->rows.size());
    default:
        return true;
    }
}

bool FavoriteRowMenu(void*, HWND list, int, POINT screen)
{
    const HWND dialog = GetParent(list);
    auto* state = reinterpret_cast<State*>(GetWindowLongPtrW(dialog, DWLP_USER));
    if (!state)
    {
        return false;
    }
    ReadSelection(dialog, state);
    HMENU menu = CreatePopupMenu();
    if (!menu)
    {
        return true;
    }
    const auto flags = [state](int id) { return MF_STRING | (CommandEnabled(state, id) ? 0u : MF_GRAYED); };
    win32ui::AppendMenuItem(menu, flags(IDC_FAVORITE_EDIT), IDC_FAVORITE_EDIT, util::Tr(L"&Modify..."), L"Enter");
    win32ui::AppendMenuItem(menu, flags(IDC_FAVORITE_REMOVE), IDC_FAVORITE_REMOVE, util::Tr(L"&Delete"), L"Del");
    AppendMenuW(menu, MF_SEPARATOR, 0, nullptr);
    AppendMenuW(menu, flags(IDC_FAVORITE_UP), IDC_FAVORITE_UP, util::Tr(L"Move &Up"));
    AppendMenuW(menu, flags(IDC_FAVORITE_DOWN), IDC_FAVORITE_DOWN, util::Tr(L"Move Do&wn"));
    AppendMenuW(menu, MF_SEPARATOR, 0, nullptr);
    AppendMenuW(menu, flags(IDC_FAVORITE_GO), IDC_FAVORITE_GO, util::Tr(L"&Go to Key"));
    AppendMenuW(menu, MF_SEPARATOR, 0, nullptr);
    win32ui::AppendListRowCommands(menu, list);
    const int chosen = win32ui::TrackContextMenu(menu, screen, dialog);
    if (!win32ui::RunListRowCommand(list, static_cast<UINT>(chosen)) && chosen != 0)
    {
        SendMessageW(dialog, WM_COMMAND, chosen, 0);
    }
    return true;
}

void ShowRows(HWND dialog, State* state, const std::vector<int>& selection)
{
    const HWND list = GetDlgItem(dialog, IDC_FAVORITES);
    const int count = static_cast<int>(state->rows.size());
    ListView_SetItemCountEx(list, count, 0);
    win32ui::SelectOnlyListRow(list, std::min(selection.front(), count - 1));
    for (size_t i = 1; i < selection.size(); ++i)
    {
        ListView_SetItemState(list, selection[i], LVIS_SELECTED, LVIS_SELECTED);
    }
}

INT_PTR CALLBACK FavoritesProc(HWND dialog, UINT message, WPARAM wparam, LPARAM lparam)
{
    auto* state = reinterpret_cast<State*>(GetWindowLongPtrW(dialog, DWLP_USER));
    if (message == WM_INITDIALOG)
    {
        state = reinterpret_cast<State*>(lparam);
        SetWindowLongPtrW(dialog, DWLP_USER, reinterpret_cast<LONG_PTR>(state));
        static const win32ui::ListViewHooks hooks = win32ui::DialogListHooks(FavoriteRowMenu);
        if (!win32ui::SetupDialogList(GetDlgItem(dialog, IDC_FAVORITES), &hooks, 0, {{util::Tr(L"Label"), 140}, {util::Tr(L"Path"), 320}, {util::Tr(L"Registry view"), 120}}))
        {
            win32ui::EndDialogWindow(dialog, -1);
            return TRUE;
        }
        constexpr unsigned kBottomRight = win32ui::kAnchorRight | win32ui::kAnchorBottom;
        win32ui::AnchorDialogControls(dialog, {
                                                  {IDC_FAVORITES, win32ui::kAnchorLeft | win32ui::kAnchorTop | kBottomRight},
                                                  {IDC_FAVORITE_ADD, win32ui::kAnchorLeft | win32ui::kAnchorBottom},
                                                  {IDOK, kBottomRight},
                                                  {IDCANCEL, kBottomRight},
                                              });
        EnableWindow(GetDlgItem(dialog, IDC_FAVORITE_ADD), CommandEnabled(state, IDC_FAVORITE_ADD));
        ShowRows(dialog, state, {0});
        return TRUE;
    }
    if (!state)
    {
        return FALSE;
    }
    auto& rows = state->rows;
    if (message == WM_NOTIFY && reinterpret_cast<NMHDR*>(lparam)->idFrom == IDC_FAVORITES)
    {
        switch (reinterpret_cast<NMHDR*>(lparam)->code)
        {
        case LVN_GETDISPINFOW:
            {
                auto& item = reinterpret_cast<NMLVDISPINFOW*>(lparam)->item;
                if ((item.mask & LVIF_TEXT) && item.pszText && item.cchTextMax > 0 && static_cast<size_t>(item.iItem) < rows.size())
                {
                    const auto& row = rows[item.iItem];
                    const std::wstring_view text = item.iSubItem == 0   ? FavoriteName(row)
                                                   : item.iSubItem == 1 ? std::wstring_view(row.path)
                                                                        : ViewName(row.view);
                    const HRESULT result = StringCchCopyNW(item.pszText, item.cchTextMax, text.data(), text.size());
                    if (FAILED(result) && result != STRSAFE_E_INSUFFICIENT_BUFFER)
                    {
                        item.pszText[0] = L'\0';
                    }
                }
                return TRUE;
            }
        case LVN_ITEMACTIVATE:
            return SendMessageW(dialog, WM_COMMAND, IDC_FAVORITE_EDIT, 0);
        case LVN_KEYDOWN:
            {
                const auto key = reinterpret_cast<NMLVKEYDOWN*>(lparam)->wVKey;
                if (key == VK_DELETE || key == VK_F2)
                {
                    return SendMessageW(dialog, WM_COMMAND, key == VK_DELETE ? IDC_FAVORITE_REMOVE : IDC_FAVORITE_EDIT, 0);
                }
                break;
            }
        }
        return FALSE;
    }
    if (message != WM_COMMAND)
    {
        return FALSE;
    }
    ReadSelection(dialog, state);
    const int id = LOWORD(wparam) == IDOK && GetFocus() == GetDlgItem(dialog, IDC_FAVORITES) && !state->selection.empty() ? IDC_FAVORITE_EDIT : LOWORD(wparam);
    if (!CommandEnabled(state, id))
    {
        return TRUE;
    }
    std::vector<int> selection = state->selection;
    switch (id)
    {
    case IDCANCEL:
        win32ui::EndDialogWindow(dialog, IDCANCEL);
        return TRUE;
    case IDOK:
    case IDC_FAVORITE_GO:
        {
            std::wstring error;
            if (!FavoritesStore::Save(state->original, rows, &error))
            {
                ui::ShowError(dialog, util::TrDetail(L"Failed to save favorites.", error));
                return TRUE;
            }
            if (id == IDC_FAVORITE_GO)
            {
                state->current = rows[state->selected];
            }
            win32ui::EndDialogWindow(dialog, id);
            return TRUE;
        }
    case IDC_FAVORITE_ADD:
        {
            auto favorite = state->current;
            const int index = PromptLabel(dialog, rows, &favorite);
            if (index < 0)
            {
                return TRUE;
            }
            selection = {index};
            std::wstring error;
            if (!favorite.Validate(&error))
            {
                ui::ShowError(dialog, util::TrDetail(L"Failed to save favorites.", error));
                return TRUE;
            }
            if (index == static_cast<int>(rows.size()))
            {
                rows.push_back(std::move(favorite));
            }
            else
            {
                rows[index] = std::move(favorite);
            }
            break;
        }
    case IDC_FAVORITE_EDIT:
        {
            const auto result = win32ui::RunProcDialog(dialog, MAKEINTRESOURCEW(IDD_FAVORITE), FavoriteProc, reinterpret_cast<LPARAM>(state));
            if (result == -1)
            {
                ui::ShowError(dialog, util::Tr(L"The dialog couldn't be opened."));
            }
            if (result != IDOK)
            {
                return TRUE;
            }
            break;
        }
    case IDC_FAVORITE_REMOVE:
        for (auto row = selection.rbegin(); row != selection.rend(); ++row)
        {
            rows.erase(rows.begin() + *row);
        }
        selection.resize(1);
        break;
    case IDC_FAVORITE_UP:
    case IDC_FAVORITE_DOWN:
        {
            const HWND list = GetDlgItem(dialog, IDC_FAVORITES);
            auto moved = win32ui::CaptureListSelection(list);
            std::vector<int> order(rows.size());
            std::iota(order.begin(), order.end(), 0);
            const auto swap = [&](int row) {
                std::swap(rows[row], rows[row + 1]);
                std::swap(order[row], order[row + 1]);
            };
            if (id == IDC_FAVORITE_UP)
            {
                std::ranges::for_each(selection, [&](int row) { swap(row - 1); });
            }
            else
            {
                std::ranges::for_each(selection | std::views::reverse, swap);
            }
            // focus and the shift anchor follow their rows
            std::vector<int> position(order.size());
            for (size_t i = 0; i < order.size(); ++i)
            {
                position[order[i]] = static_cast<int>(i);
            }
            const auto place = [&](int row) { return row >= 0 && row < static_cast<int>(position.size()) ? position[row] : row; };
            std::ranges::transform(moved.rows, moved.rows.begin(), place);
            moved.focused = place(moved.focused);
            moved.mark = place(moved.mark);
            ListView_RedrawItems(list, 0, static_cast<int>(rows.size()) - 1);
            win32ui::ApplyListSelection(list, moved);
            ListView_EnsureVisible(list, moved.focused, FALSE);
            return TRUE;
        }
    default:
        return FALSE;
    }
    ShowRows(dialog, state, selection);
    return TRUE;
}

} // namespace

const RegistryNode* MainWindow::Impl::FavoriteNode(const RegistryNode* node) const
{
    return node && session_->mode == RegistryMode::kLocal && !node->simulated && !RegistryStore::IsVirtualRoot(node->root) ? node : nullptr;
}

void MainWindow::Impl::AddFavorite(const RegistryNode& node)
{
    std::vector<Favorite> rows;
    std::wstring error;
    if (!FavoritesStore::Load(&rows, &error))
    {
        ui::ShowError(hwnd_, util::TrDetail(L"Failed to save favorites.", error));
        return;
    }
    Favorite favorite{registry_path::JoinSubkey(node.root_name, node.subkey), {}, node.view};
    if (PromptLabel(hwnd_, rows, &favorite) >= 0 && !FavoritesStore::Add(std::move(favorite), &error))
    {
        ui::ShowError(hwnd_, util::TrDetail(L"Failed to save favorites.", error));
    }
}

std::vector<std::wstring> MainWindow::Impl::FavoriteMenuLabels() const
{
    std::vector<std::wstring> names;
    for (const auto& row : favorite_menu_rows_)
    {
        names.push_back(MenuText(FavoriteName(row), 96));
    }
    std::vector<std::wstring> labels;
    for (size_t i = 0; i < names.size(); ++i)
    {
        std::wstring label = names[i];
        const auto matches = [&label](std::wstring_view name) { return win32ui::EqualsInsensitive(win32ui::TrimView(name), win32ui::TrimView(label)); };
        if (win32ui::TrimView(label).empty() || std::ranges::count_if(names, matches) > 1)
        {
            const auto& row = favorite_menu_rows_[i];
            label += L" (" + MenuText(ViewName(row.view), 32) + L", ";
            constexpr size_t kContext = 48;
            std::wstring_view path = row.path;
            if (path.size() > kContext)
            {
                path.remove_prefix(path.size() - kContext + 3);
                if (IS_LOW_SURROGATE(path.front()))
                {
                    path.remove_prefix(1);
                }
                label += L"...";
            }
            label += MenuText(path, kContext) + L")";
        }
        const auto base = label;
        for (int n = 2; std::ranges::any_of(labels, matches); ++n)
        {
            label = base + L" (" + std::to_wstring(n) + L")";
        }
        labels.push_back(std::move(label));
    }
    return labels;
}

void MainWindow::Impl::GoToFavorite(workspace::Favorite favorite)
{
    const auto error = CheckFavorite(favorite, settings_);
    if (!error.empty())
    {
        ui::ShowError(hwnd_, error + L"\n" + favorite.path);
        return;
    }
    const int previous = TabCtrl_GetCurSel(tab_);
    const RegistryTree* created = nullptr;
    const bool available = ActivateLocalView(favorite.view, &created) && session_->mode == RegistryMode::kLocal && session_->view == favorite.view;
    if (available && SelectTreePath(favorite.path))
    {
        return;
    }
    ActivateTabIndex(previous);
    if (created)
    {
        const auto tab = std::ranges::find(tabs_, created, &TabEntry::tree);
        if (tab != tabs_.end())
        {
            CloseTab(static_cast<int>(tab - tabs_.begin()));
        }
    }
    ui::ShowError(hwnd_, available ? util::TrDetail(L"Registry path not found.", favorite.path) : util::TrDetail(L"The favorite is unavailable in this registry view.", favorite.path));
}

bool MainWindow::Impl::HandleFavoritesCommand(int command_id)
{
    static constexpr COMDLG_FILTERSPEC kFavoritesFilter[] = {{util::TrNoop(L"Favorites Files (*.txt)"), L"*.txt"}, {util::TrNoop(L"All Files (*.*)"), L"*.*"}};
    std::wstring error;
    switch (command_id)
    {
    case cmd::kFavoritesAdd:
        if (const RegistryNode* node = FavoriteNode(browse_.current_node()))
        {
            AddFavorite(*node);
        }
        return true;
    case cmd::kFavoritesRemove:
    case cmd::kFavoritesEdit:
        {
            State state{settings_};
            if (const RegistryNode* node = FavoriteNode(browse_.current_node()))
            {
                state.current = {registry_path::JoinSubkey(node->root_name, node->subkey), {}, node->view};
            }
            else if (command_id != cmd::kFavoritesEdit)
            {
                return true;
            }
            if (command_id == cmd::kFavoritesRemove)
            {
                if (!FavoritesStore::Remove(std::move(state.current), &error))
                {
                    ui::ShowError(hwnd_, util::TrDetail(L"Failed to save favorites.", error));
                }
                return true;
            }
            if (!FavoritesStore::Load(&state.original, &error))
            {
                ui::ShowError(hwnd_, util::TrDetail(L"Failed to load favorites.", error));
                return true;
            }
            state.rows = state.original;
            const auto result = win32ui::RunProcDialog(hwnd_, MAKEINTRESOURCEW(IDD_FAVORITES), FavoritesProc, reinterpret_cast<LPARAM>(&state));
            if (result == IDC_FAVORITE_GO)
            {
                GoToFavorite(std::move(state.current));
            }
            else if (result == -1)
            {
                ui::ShowError(hwnd_, util::Tr(L"The dialog couldn't be opened."));
            }
            return true;
        }
    case cmd::kFavoritesImport:
    case cmd::kFavoritesImportRegEdit:
        {
            workspace::FavoriteImport imported;
            if (command_id == cmd::kFavoritesImport)
            {
                std::wstring path;
                if (!ui::PromptOpenFile(hwnd_, kFavoritesFilter, &path))
                {
                    return true;
                }
                if (!FavoritesStore::ImportFromFile(path, &imported, &error))
                {
                    ui::ShowError(hwnd_, util::TrDetail(L"Failed to import favorites.", error));
                    return true;
                }
                AppendHistoryEntry(L"Import favorites " + win32ui::FileName(path), L"", path);
            }
            else
            {
                if (!FavoritesStore::ImportFromRegEdit(&imported, &error))
                {
                    ui::ShowError(hwnd_, error.empty() ? util::Tr(L"Failed to import RegEdit favorites.") : error);
                    return true;
                }
                AppendHistoryEntry(L"Import RegEdit favorites", L"", std::to_wstring(imported.added) + L" favorites");
            }
            std::wstring summary = util::TrLabel(L"New favorites imported", std::to_wstring(imported.added));
            summary += L"\n" + util::TrLabel(L"Duplicate favorites skipped", std::to_wstring(imported.duplicate));
            summary += L"\n" + util::TrLabel(L"Unsupported favorites skipped", std::to_wstring(imported.unsupported));
            ui::ShowInfo(hwnd_, summary);
            return true;
        }
    case cmd::kFavoritesExport:
        {
            std::wstring path;
            win32::OpenAfter open_after = win32::OpenAfter::kNone;
            if (!ui::PromptSaveFile(hwnd_, kFavoritesFilter, &path, &open_after))
            {
                return true;
            }
            if (!FavoritesStore::ExportToFile(path, &error))
            {
                ui::ShowError(hwnd_, util::TrDetail(L"Failed to export favorites.", error));
            }
            else
            {
                AppendHistoryEntry(L"Export favorites " + win32ui::FileName(path), L"", path);
                OpenSavedFile(path, open_after);
            }
            return true;
        }
    default:
        return false;
    }
}

} // namespace regkit
