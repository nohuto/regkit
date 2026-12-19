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
#include <win32ui/dialog/dialog_layout.h>
#include <win32ui/dialog/dialog_window.h>
#include <win32ui/dialog/text_prompt.h>
#include <win32ui/list_view/list_view.h>
#include <win32ui/system/error_text.h>
#include <win32ui/system/paths.h>
#include <win32ui/theme/theme.h>
#include <win32ui/window.h>

#include <algorithm>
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
    int selected = -1;
};

const wchar_t* ViewName(REGSAM view)
{
    return view ? util::Tr(L"32-bit view") : util::Tr(L"Default view");
}

std::wstring CheckFavorite(const Favorite& favorite, const workspace::Settings& settings)
{
    const auto split = favorite.path.find(L'\\');
    const auto root = std::wstring_view(favorite.path).substr(0, split);
    const HKEY key = registry_path::RootFromName(root);
    const bool native = root == L"REGISTRY";
    if ((!key && !native) || favorite.path.find(registry_path::kNullSymbol) != favorite.path.npos ||
        favorite.path.ends_with(L'\\') || favorite.path.find(L"\\\\") != favorite.path.npos)
    {
        return util::Tr(L"Unsupported favorite");
    }
    if ((favorite.view && !win32::HasAlternateView()) || (native && (settings.simple_mode || favorite.view)) ||
        (key && !util::IsLocalRoot(key) && !settings.show_extra_hives))
    {
        return util::Tr(L"The favorite is unavailable in this registry view.");
    }
    LONG result = ERROR_SUCCESS;
    if (native)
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
    if (found != rows.end())
    {
        *favorite = *found;
    }
    else
    {
        favorite->label = registry_path::Leaf(favorite->path);
    }
    const DWORD result = win32ui::PromptText(owner, {.title = util::Tr(L"Add Current Key..."), .label = util::Tr(L"Label")}, &favorite->label);
    if (result == ERROR_CANCELLED)
    {
        return -1;
    }
    if (result != ERROR_SUCCESS)
    {
        ui::ShowError(owner, util::TrError(L"Failed to save favorites.", result));
        return -1;
    }
    if (found == rows.end() && favorite->label.find(L'\t') != std::wstring::npos && favorite->label == registry_path::Leaf(favorite->path))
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
        win32ui::FitDialogText(dialog);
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

void UpdateSelection(HWND dialog, State* state)
{
    const int row = ListView_GetNextItem(GetDlgItem(dialog, IDC_FAVORITES), -1, LVNI_SELECTED);
    state->selected = row;
    SetDlgItemTextW(dialog, IDC_FAVORITE_STATUS, L"");
    for (int id : {IDC_FAVORITE_EDIT, IDC_FAVORITE_REMOVE, IDC_FAVORITE_CHECK, IDC_FAVORITE_GO, IDC_FAVORITE_COPY})
    {
        EnableWindow(GetDlgItem(dialog, id), row >= 0);
    }
    EnableWindow(GetDlgItem(dialog, IDC_FAVORITE_UP), row > 0);
    EnableWindow(GetDlgItem(dialog, IDC_FAVORITE_DOWN), row >= 0 && row + 1 < static_cast<int>(state->rows.size()));
}

void ShowRows(HWND dialog, State* state, int selected)
{
    const HWND list = GetDlgItem(dialog, IDC_FAVORITES);
    const int count = static_cast<int>(state->rows.size());
    ListView_SetItemCountEx(list, count, 0);
    win32ui::SelectOnlyListRow(list, std::min(selected, count - 1));
    UpdateSelection(dialog, state);
}

INT_PTR CALLBACK FavoritesProc(HWND dialog, UINT message, WPARAM wparam, LPARAM lparam)
{
    auto* state = reinterpret_cast<State*>(GetWindowLongPtrW(dialog, DWLP_USER));
    if (message == WM_INITDIALOG)
    {
        state = reinterpret_cast<State*>(lparam);
        SetWindowLongPtrW(dialog, DWLP_USER, reinterpret_cast<LONG_PTR>(state));
        win32ui::FitDialogText(dialog);
        if (!win32ui::SetupDialogList(GetDlgItem(dialog, IDC_FAVORITES), nullptr, 0, {{util::Tr(L"Label"), 140}, {util::Tr(L"Path"), 320}, {util::Tr(L"Registry view"), 120}}))
        {
            win32ui::EndDialogWindow(dialog, -1);
            return TRUE;
        }
        constexpr unsigned kRight = win32ui::kAnchorRight | win32ui::kAnchorTop;
        win32ui::AnchorDialogControls(dialog, {
                                                  {IDC_FAVORITES, win32ui::kAnchorLeft | kRight | win32ui::kAnchorBottom},
                                                  {IDC_FAVORITE_ADD, kRight},
                                                  {IDC_FAVORITE_EDIT, kRight},
                                                  {IDC_FAVORITE_REMOVE, kRight},
                                                  {IDC_FAVORITE_UP, kRight},
                                                  {IDC_FAVORITE_DOWN, kRight},
                                                  {IDC_FAVORITE_CHECK, kRight},
                                                  {IDC_FAVORITE_GO, kRight},
                                                  {IDC_FAVORITE_COPY, kRight},
                                                  {IDC_FAVORITE_STATUS, win32ui::kAnchorLeft | win32ui::kAnchorRight | win32ui::kAnchorBottom},
                                                  {IDOK, win32ui::kAnchorRight | win32ui::kAnchorBottom},
                                                  {IDCANCEL, win32ui::kAnchorRight | win32ui::kAnchorBottom},
                                              });
        EnableWindow(GetDlgItem(dialog, IDC_FAVORITE_ADD), !state->current.path.empty());
        ShowRows(dialog, state, 0);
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
                if ((item.mask & LVIF_TEXT) && static_cast<size_t>(item.iItem) < rows.size())
                {
                    auto& row = rows[item.iItem];
                    if (item.iSubItem == 0)
                    {
                        item.pszText = row.label.empty() ? row.path.data() + (row.path.rfind(L'\\') + 1) : row.label.data();
                    }
                    else
                    {
                        item.pszText = item.iSubItem == 1 ? row.path.data() : const_cast<wchar_t*>(ViewName(row.view));
                    }
                }
                return TRUE;
            }
        case LVN_ITEMCHANGED:
            if (const auto* change = reinterpret_cast<NMLISTVIEW*>(lparam); (change->uOldState ^ change->uNewState) & LVIS_SELECTED)
            {
                UpdateSelection(dialog, state);
            }
            return TRUE;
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
    const int id = LOWORD(wparam);
    if (!IsWindowEnabled(GetDlgItem(dialog, id)))
    {
        return FALSE;
    }
    int index = state->selected;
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
                state->current = rows[index];
            }
            win32ui::EndDialogWindow(dialog, id);
            return TRUE;
        }
    case IDC_FAVORITE_ADD:
        {
            auto favorite = state->current;
            index = PromptLabel(dialog, rows, &favorite);
            if (index < 0)
            {
                return TRUE;
            }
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
        if (win32ui::RunProcDialog(dialog, MAKEINTRESOURCEW(IDD_FAVORITE), FavoriteProc, reinterpret_cast<LPARAM>(state)) != IDOK)
        {
            return TRUE;
        }
        break;
    case IDC_FAVORITE_REMOVE:
        rows.erase(rows.begin() + index);
        break;
    case IDC_FAVORITE_UP:
    case IDC_FAVORITE_DOWN:
        {
            const int to = index + (id == IDC_FAVORITE_UP ? -1 : 1);
            std::swap(rows[index], rows[to]);
            index = to;
            break;
        }
    case IDC_FAVORITE_CHECK:
        {
            const auto error = CheckFavorite(rows[index], state->settings);
            SetDlgItemTextW(dialog, IDC_FAVORITE_STATUS, error.empty() ? util::Tr(L"Key found") : error.c_str());
            return TRUE;
        }
    case IDC_FAVORITE_COPY:
        ui::CopyText(dialog, rows[index].path);
        return TRUE;
    default:
        return FALSE;
    }
    ShowRows(dialog, state, index);
    return TRUE;
}

}

const RegistryNode* MainWindow::Impl::FavoriteNode() const
{
    const RegistryNode* node = browse_.current_node();
    return node && session_->mode == RegistryMode::kLocal && !node->simulated && !RegistryStore::IsVirtualRoot(node->root) ? node : nullptr;
}

void MainWindow::Impl::GoToFavorite(const workspace::Favorite& favorite)
{
    const auto error = CheckFavorite(favorite, settings_);
    if (!error.empty())
    {
        ui::ShowError(hwnd_, error + L"\n" + favorite.path);
        return;
    }
    if (!IsTabKind(TabCtrl_GetCurSel(tab_), TabEntry::Kind::kRegistry) || session_->mode != RegistryMode::kLocal || session_->view != favorite.view)
    {
        const auto found = std::ranges::find_if(tabs_, [&](const TabEntry& entry) {
            return entry.kind == TabEntry::Kind::kRegistry && entry.registry_mode == RegistryMode::kLocal && entry.registry_view == favorite.view;
        });
        if (found == tabs_.end())
        {
            if (!OpenLocalRegistryTab(favorite.view))
            {
                return;
            }
        }
        else
        {
            const int index = static_cast<int>(found - tabs_.begin());
            SelectTabIndex(index);
            ApplyTabSelection(index);
            if (TabCtrl_GetCurSel(tab_) != index)
            {
                return;
            }
        }
    }
    if (session_->mode != RegistryMode::kLocal || session_->view != favorite.view || !SelectTreePath(favorite.path))
    {
        ui::ShowError(hwnd_, util::TrDetail(L"Registry path not found.", favorite.path));
    }
}

bool MainWindow::Impl::HandleFavoritesCommand(int command_id)
{
    static constexpr COMDLG_FILTERSPEC kFavoritesFilter[] = {{util::TrNoop(L"Favorites Files (*.txt)"), L"*.txt"}, {util::TrNoop(L"All Files (*.*)"), L"*.*"}};
    std::wstring error;
    switch (command_id)
    {
    case cmd::kFavoritesAdd:
    case cmd::kFavoritesRemove:
    case cmd::kFavoritesEdit:
        {
            State state{settings_};
            if (const RegistryNode* node = FavoriteNode())
            {
                state.current = {registry_path::JoinSubkey(node->root_name, node->subkey), {}, node->view};
            }
            else if (command_id != cmd::kFavoritesEdit)
            {
                return true;
            }
            if (command_id != cmd::kFavoritesRemove && !FavoritesStore::Load(&state.original, &error))
            {
                ui::ShowError(hwnd_, command_id == cmd::kFavoritesEdit ? util::TrDetail(L"Failed to load favorites.", error) : util::TrDetail(L"Failed to save favorites.", error));
                return true;
            }
            if (command_id == cmd::kFavoritesEdit)
            {
                state.rows = state.original;
                const auto result = win32ui::RunProcDialog(hwnd_, MAKEINTRESOURCEW(IDD_FAVORITES), FavoritesProc, reinterpret_cast<LPARAM>(&state));
                if (result == IDOK || result == IDC_FAVORITE_GO)
                {
                    RefreshFavoritesCache();
                    if (result == IDC_FAVORITE_GO)
                    {
                        GoToFavorite(state.current);
                    }
                }
                return true;
            }
            if (command_id == cmd::kFavoritesAdd)
            {
                const int index = PromptLabel(hwnd_, state.original, &state.current);
                if (index < 0)
                {
                    return true;
                }
                const auto* original = index == static_cast<int>(state.original.size()) ? nullptr : &state.original[index];
                if (!FavoritesStore::Add(std::move(state.current), original, &error))
                {
                    ui::ShowError(hwnd_, util::TrDetail(L"Failed to save favorites.", error));
                    return true;
                }
            }
            else if (!FavoritesStore::Remove(std::move(state.current), &error))
            {
                ui::ShowError(hwnd_, util::TrDetail(L"Failed to save favorites.", error));
                return true;
            }
            RefreshFavoritesCache();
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
                RefreshFavoritesCache();
                AppendHistoryEntry(L"Import favorites " + win32ui::FileName(path), L"", path);
            }
            else
            {
                if (!FavoritesStore::ImportFromRegEdit(&imported, &error))
                {
                    ui::ShowError(hwnd_, error.empty() ? util::Tr(L"Failed to import RegEdit favorites.") : error);
                    return true;
                }
                if (imported.added)
                {
                    RefreshFavoritesCache();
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

}
