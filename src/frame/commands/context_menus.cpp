// Copyright (C) 2026 nohuto
// SPDX-License-Identifier: AGPL-3.0-or-later

#include "frame/window_impl.h"

#include "frame/commands/command_detail.h"
#include "registry/registry_path.h"
#include "registry/value_format.h"
#include "ui/feedback.h"
#include "win32/translation.h"

#include <win32ui/menu/popup_menu.h>
#include <win32ui/system/shell_open.h>
#include <win32ui/system/strings.h>

#include <algorithm>
#include <cwctype>
#include <utility>

namespace regkit
{
using namespace command_detail;

namespace
{

std::vector<std::wstring> FindLinks(std::wstring_view text)
{
    std::vector<std::wstring> links;
    for (size_t start = 0; start < text.size() && links.size() <= cmd::kOpenLinkMax - cmd::kOpenLinkBase; ++start)
    {
        const size_t scheme = win32ui::StartsWithInsensitive(text.substr(start), L"https://")  ? 8
                              : win32ui::StartsWithInsensitive(text.substr(start), L"http://") ? 7
                                                                                               : 0;
        if (!scheme || (start > 0 && iswalnum(text[start - 1])))
        {
            continue;
        }
        size_t end = start + scheme;
        while (end < text.size() && text[end] > L' ' && !wcschr(L"\"'<>`", text[end]))
        {
            ++end;
        }
        std::wstring link(text.substr(start, end - start));
        const ptrdiff_t open = std::count(link.begin(), link.end(), L'(');
        ptrdiff_t close = std::count(link.begin(), link.end(), L')');
        while (link.size() > scheme && wcschr(L".,;:!?)]}", link.back()) && (link.back() != L')' || open < close))
        {
            close -= link.back() == L')';
            link.pop_back();
        }
        if (link.size() > scheme && std::find(links.begin(), links.end(), link) == links.end())
        {
            links.push_back(std::move(link));
        }
        start = end - 1;
    }
    return links;
}

struct KeyMenu
{
    bool has_node = true;
    bool powershell_drive = false;
    bool simulated = false;
    bool can_modify = true;
    bool has_security = true;
    bool can_comment = true;
    bool can_rename = false;
    bool source_hive = false;
    bool hive_file = false;
    bool can_toggle = false;
    bool has_children = false;
    std::wstring expand_label;
};

void AppendKeyMenu(HMENU menu, const KeyMenu& key)
{
    const auto flags = [](bool enabled) { return MF_STRING | (enabled ? 0u : MF_GRAYED); };
    const bool writable = key.has_node && key.can_modify;
    frame::AppendCommand(menu, flags(key.has_node), cmd::kEditCopyKey, util::Tr(L"&Copy Key Name"));
    frame::AppendCommand(menu, flags(key.has_node), cmd::kEditCopyKeyPath, util::Tr(L"Copy Key &Path"));
    AppendSubmenu(menu, BuildCopyKeyPathMenu(key.powershell_drive), util::Tr(L"Copy Key Path &As"), key.has_node ? 0u : MF_GRAYED);
    frame::AppendCommand(menu, flags(key.can_comment), cmd::kEditModifyComment, util::Tr(L"Modif&y Comment..."));
    if (key.source_hive)
    {
        frame::AppendCommand(menu, MF_STRING, cmd::kEditOpenSourceHive, util::Tr(L"&Open in Source Hive"));
    }
    if (key.hive_file)
    {
        frame::AppendCommand(menu, MF_STRING, cmd::kOptionsHiveFileDir, util::Tr(L"On-Disk &Hive File"));
    }
    AppendMenuW(menu, MF_SEPARATOR, 0, nullptr);
    frame::AppendCommand(menu, flags(key.can_toggle), cmd::kTreeToggleExpand, key.expand_label.c_str());
    frame::AppendCommand(menu, flags(key.has_children), cmd::kTreeExpandAll, util::Tr(L"Expand All &Subkeys"));
    AppendMenuW(menu, MF_SEPARATOR, 0, nullptr);
    if (key.simulated)
    {
        frame::AppendCommand(menu, flags(writable), cmd::kCreateSimulatedKey, util::Tr(L"Crea&te Key"));
        AppendMenuW(menu, MF_SEPARATOR, 0, nullptr);
        frame::AppendCommand(menu, MF_STRING, cmd::kViewRefresh, util::Tr(L"&Refresh"));
        return;
    }
    AppendSubmenu(menu, BuildNewMenu(), util::Tr(L"Ne&w"), writable ? 0u : MF_GRAYED);
    AppendMenuW(menu, MF_SEPARATOR, 0, nullptr);
    frame::AppendCommand(menu, flags(key.has_node), cmd::kFileExport, util::Tr(L"&Export..."));
    AppendMenuW(menu, MF_SEPARATOR, 0, nullptr);
    frame::AppendCommand(menu, MF_STRING, cmd::kViewRefresh, util::Tr(L"&Refresh"));
    AppendMenuW(menu, MF_SEPARATOR, 0, nullptr);
    frame::AppendCommand(menu, flags(key.can_rename && key.can_modify), cmd::kEditRename, util::Tr(L"Re&name"));
    frame::AppendCommand(menu, flags(key.can_rename && key.can_modify), cmd::kEditDelete, util::Tr(L"&Delete"));
    AppendMenuW(menu, MF_SEPARATOR, 0, nullptr);
    frame::AppendCommand(menu, flags(writable && key.has_security), cmd::kEditPermissions, util::Tr(L"Perm&issions..."));
    frame::AppendCommand(menu, MF_STRING, cmd::kEditKeyInfo, util::Tr(L"&Key Information..."));
}

}

void MainWindow::Impl::RecordNavigation(const std::wstring& path)
{
    if (browse_.RecordNavigation(path))
    {
        UpdateToolbarStates();
    }
}

void MainWindow::Impl::NavigateBack()
{
    if (const auto target = browse_.Back())
    {
        // an already selected target records nothing, the suppression ends with this call
        browse_.UndoNavigation(SelectTreePath(*target) ? 0 : 1);
        UpdateToolbarStates();
    }
}

void MainWindow::Impl::NavigateForward()
{
    if (const auto target = browse_.Forward())
    {
        browse_.UndoNavigation(SelectTreePath(*target) ? 0 : -1);
        UpdateToolbarStates();
    }
}

void MainWindow::Impl::NavigateUp()
{
    if (const auto target = browse_.Up())
    {
        SelectTreePath(*target);
        browse_.UndoNavigation(0);
        UpdateToolbarStates();
    }
}

void MainWindow::Impl::ShowTreeContextMenu(HTREEITEM item, POINT screen_pt)
{
    if (!browse_.tree().hwnd())
    {
        return;
    }
    if (item)
    {
        TreeView_SelectItem(browse_.tree().hwnd(), item);
    }
    SetFocus(browse_.tree().hwnd());
    HTREEITEM target = item ? item : TreeView_GetSelection(browse_.tree().hwnd());
    RegistryNode* node = browse_.tree().NodeFromItem(target);

    KeyMenu key;
    key.has_node = node != nullptr;
    key.powershell_drive = key.has_node && registry_path::HasPowerShellDrive(registry_path::Build(*node));
    key.simulated = key.has_node && node->simulated;
    key.can_modify = !settings_.read_only;
    key.has_security = key.has_node && !RegistryStore::IsVirtualRoot(node->root);
    key.can_comment = key.has_node;
    key.can_rename = key.has_node && !node->subkey.empty();
    key.source_hive = key.has_node && !key.simulated && node->root == HKEY_CLASSES_ROOT && !node->subkey.empty();
    key.hive_file = key.has_node && !key.simulated && CanOpenHiveFile(*node);
    bool expanded = false;
    if (target)
    {
        TVITEMW tvi = {};
        tvi.hItem = target;
        tvi.mask = TVIF_STATE | TVIF_CHILDREN;
        tvi.stateMask = TVIS_EXPANDED;
        if (TreeView_GetItem(browse_.tree().hwnd(), &tvi))
        {
            expanded = (tvi.state & TVIS_EXPANDED) != 0;
            key.has_children = TreeView_GetChild(browse_.tree().hwnd(), target) != nullptr || tvi.cChildren != 0;
            key.can_toggle = expanded || key.has_children;
        }
    }
    key.expand_label = expanded ? util::Tr(L"Co&llapse Key") : util::Tr(L"E&xpand Key");
    HMENU menu = CreatePopupMenu();
    AppendKeyMenu(menu, key);
    ApplySimpleMode(menu);

    const int command = win32ui::TrackContextMenu(menu, screen_pt, hwnd_);

    if (command != 0)
    {
        HandleMenuCommand(command);
    }
}

bool MainWindow::Impl::CanOpenHiveFile(const RegistryNode& node)
{
    bool is_root = false;
    const bool is_current_user_root = node.subkey.empty() && (node.root == HKEY_CURRENT_USER || win32ui::EqualsInsensitive(node.root_name, L"HKEY_CURRENT_USER"));
    return !LookupHivePath(node, &is_root).empty() && is_root && !is_current_user_root;
}

void MainWindow::Impl::ShowValueContextMenu(int index, POINT screen_pt)
{
    if (!browse_.values().hwnd())
    {
        return;
    }
    const ListRow* row = nullptr;
    if (index >= 0)
    {
        row = browse_.values().RowAt(index);
    }
    SetFocus(browse_.values().hwnd());

    HMENU menu = CreatePopupMenu();
    std::vector<std::wstring> links;
    if (row && row->kind == rowkind::kKey)
    {
        KeyMenu key;
        key.powershell_drive = browse_.current_node() && registry_path::HasPowerShellDrive(registry_path::Build(*browse_.current_node()));
        key.simulated = row->simulated;
        key.can_modify = !settings_.read_only;
        key.has_security = browse_.current_node() && !RegistryStore::IsVirtualRoot(browse_.current_node()->root);
        key.can_comment = !row->extra.empty();
        key.can_rename = !row->extra.empty();
        key.expand_label = util::Tr(L"E&xpand Key");
        if (browse_.current_node() && !key.simulated)
        {
            key.source_hive = browse_.current_node()->root == HKEY_CLASSES_ROOT;
            key.hive_file = CanOpenHiveFile(row->extra.empty() ? *browse_.current_node() : ChildNode(*browse_.current_node(), row->extra));
        }
        AppendKeyMenu(menu, key);
    }
    else if (row && row->kind == rowkind::kValue)
    {
        const std::vector<const ListRow*> selected_rows = SelectedListRows(browse_.values());
        const bool all_values = !selected_rows.empty() &&
                                std::all_of(selected_rows.begin(), selected_rows.end(), [](const ListRow* selected) {
                                    return selected->kind == rowkind::kValue && !selected->simulated;
                                });
        const bool single_value = all_values && selected_rows.size() == 1;
        const bool has_data = std::any_of(selected_rows.begin(), selected_rows.end(), [](const ListRow* selected) {
            return !selected->missing;
        });
        bool can_rename = !settings_.read_only && single_value && has_data && !selected_rows.front()->extra.empty();
        bool can_delete = !settings_.read_only && all_values && has_data;
        bool can_comment = !CommentTargets().empty();
        bool can_export = !row->simulated && browse_.current_node() && !browse_.current_node()->simulated && has_data;
        UINT rename_flags = MF_STRING | (can_rename ? 0 : MF_GRAYED);
        UINT inspect_flags = MF_STRING | (single_value ? 0 : MF_GRAYED);
        UINT delete_flags = MF_STRING | (can_delete ? 0 : MF_GRAYED);
        UINT single_flags = MF_STRING | (single_value ? 0 : MF_GRAYED);
        UINT data_flags = MF_STRING | (single_value && has_data ? 0 : MF_GRAYED);
        UINT export_flags = MF_STRING | (can_export ? 0 : MF_GRAYED);
        UINT comment_flags = MF_STRING | (can_comment ? 0 : MF_GRAYED);
        win32ui::AppendMenuItem(menu, inspect_flags, cmd::kEditModify, util::Tr(L"&Modify..."), L"Enter");
        frame::AppendCommand(menu, inspect_flags, cmd::kEditModifyBinary, util::Tr(L"Modify &Binary Data..."));
        frame::AppendCommand(menu, data_flags, cmd::kEditChangeType, util::Tr(L"C&hange Data Type..."));
        frame::AppendCommand(menu, data_flags, cmd::kEditBits, util::Tr(L"Edit Bit&s..."));
        frame::AppendCommand(menu, data_flags, cmd::kEditDecodeValue, util::Tr(L"Decode &Value..."));
        frame::AppendCommand(menu, comment_flags, cmd::kEditModifyComment, util::Tr(L"Modif&y Comment..."));
        frame::AppendCommand(menu, MF_STRING, cmd::kEditResetDefault, util::Tr(L"Reset &to Default"));
        AppendMenuW(menu, MF_SEPARATOR, 0, nullptr);
        frame::AppendCommand(menu, single_flags, cmd::kEditCopyValueName, util::Tr(L"Co&py Value Name"));
        frame::AppendCommand(menu, data_flags, cmd::kEditCopyValueData, util::Tr(L"&Copy Value Data"));
        if (single_value && browse_.current_node())
        {
            std::wstring text = changes::ResolveComment(value_comments_, default_comments_, {CommentKeyPath(*browse_.current_node()), row->extra, row->value_type, row->value_data_size, false, CommentSource(CurrentTabSource())})
                                    .rule.text;
            RegistryValue entry;
            if ((row->value_type == REG_SZ || row->value_type == REG_EXPAND_SZ || row->value_type == REG_MULTI_SZ) &&
                GetValueEntry(*browse_.current_node(), row->extra, &entry))
            {
                text = value_format::DisplayData(entry.type, entry.data.data(), static_cast<DWORD>(entry.data.size())) +
                       L'\n' + text;
            }
            links = FindLinks(text);
        }
        if (links.size() == 1)
        {
            AppendMenuW(menu, MF_STRING, cmd::kOpenLinkBase, util::Tr(L"&Open Link"));
        }
        else if (!links.empty())
        {
            HMENU link_menu = CreatePopupMenu();
            for (size_t link = 0; link < links.size(); ++link)
            {
                AppendMenuW(link_menu, MF_STRING, cmd::kOpenLinkBase + link, win32ui::MenuName(links[link], 96).c_str());
            }
            AppendSubmenu(menu, link_menu, util::Tr(L"&Open Link"));
        }
        AppendMenuW(menu, MF_SEPARATOR, 0, nullptr);
        frame::AppendCommand(menu, export_flags, cmd::kFileExport, util::Tr(L"&Export..."));
        AppendMenuW(menu, MF_SEPARATOR, 0, nullptr);
        frame::AppendCommand(menu, rename_flags, cmd::kEditRename, util::Tr(L"Re&name"));
        frame::AppendCommand(menu, delete_flags, cmd::kEditDelete, util::Tr(L"&Delete"));
    }
    else
    {
        bool is_simulated = browse_.current_node() && browse_.current_node()->simulated;
        bool can_modify = !settings_.read_only;
        UINT edit_flags = MF_STRING | (browse_.current_node() ? 0 : MF_GRAYED);
        UINT modify_flags = MF_STRING | ((browse_.current_node() && can_modify) ? 0 : MF_GRAYED);
        frame::AppendCommand(menu, edit_flags, cmd::kEditCopyKey, util::Tr(L"&Copy Key Name"));
        frame::AppendCommand(menu, edit_flags, cmd::kEditCopyKeyPath, util::Tr(L"Copy Key &Path"));
        const bool powershell_drive = browse_.current_node() && registry_path::HasPowerShellDrive(registry_path::Build(*browse_.current_node()));
        AppendSubmenu(menu, BuildCopyKeyPathMenu(powershell_drive), util::Tr(L"Copy Key Path &As"), browse_.current_node() ? 0 : MF_GRAYED);
        AppendMenuW(menu, MF_SEPARATOR, 0, nullptr);
        if (is_simulated)
        {
            frame::AppendCommand(menu, modify_flags, cmd::kCreateSimulatedKey, util::Tr(L"Crea&te Key"));
        }
        else
        {
            AppendSubmenu(menu, BuildNewMenu(), util::Tr(L"Ne&w"), (browse_.current_node() && can_modify) ? 0 : MF_GRAYED);
        }
        AppendMenuW(menu, MF_SEPARATOR, 0, nullptr);
        if (!is_simulated)
        {
            frame::AppendCommand(menu, edit_flags, cmd::kFileExport, util::Tr(L"&Export..."));
            AppendMenuW(menu, MF_SEPARATOR, 0, nullptr);
        }
        frame::AppendCommand(menu, MF_STRING, cmd::kViewRefresh, util::Tr(L"&Refresh"));
        if (!is_simulated)
        {
            AppendMenuW(menu, MF_SEPARATOR, 0, nullptr);
            const bool has_security = browse_.current_node() && !RegistryStore::IsVirtualRoot(browse_.current_node()->root);
            frame::AppendCommand(menu, modify_flags | (has_security ? 0 : MF_GRAYED), cmd::kEditPermissions, util::Tr(L"Perm&issions..."));
            frame::AppendCommand(menu, MF_STRING, cmd::kEditKeyInfo, util::Tr(L"&Key Information..."));
        }
    }
    ApplySimpleMode(menu);

    const auto target = row && row->kind == rowkind::kValue ? MainValueTarget() : std::nullopt;
    const int command = win32ui::TrackContextMenu(menu, screen_pt, hwnd_);

    if (command >= cmd::kOpenLinkBase && command < cmd::kOpenLinkBase + static_cast<int>(links.size()))
    {
        ui::ReportUnlessCancelled(hwnd_, win32ui::ShellOpen(hwnd_, links[command - cmd::kOpenLinkBase].c_str()));
    }
    else if (command != 0)
    {
        if (target && command == cmd::kEditRename)
        {
            const auto* selected = SelectedValueRow(browse_.values());
            if (!selected || selected->kind != rowkind::kValue || target->values.size() != 1 || selected->extra != target->values.front().name)
            {
                return;
            }
        }
        HandleMenuCommand(command, target ? &*target : nullptr);
    }
}

void MainWindow::Impl::ShowHistoryContextMenu(int index, POINT screen_pt)
{
    if (!history_list_)
    {
        return;
    }
    // copy entries because the menu loop allows appends and sorting
    std::optional<HistoryEntry> entry;
    if (index >= 0 && static_cast<size_t>(index) < change_history_.entries().size())
    {
        entry = change_history_.entries()[static_cast<size_t>(index)];
    }

    const bool missing_rename = entry && win32ui::StartsWithInsensitive(entry->action, L"Rename value ") && entry->revert_value.name.empty();
    HMENU menu = CreatePopupMenu();
    if (entry)
    {
        HistoryEntry prepared_revert;
        AppendMenuW(menu, MF_STRING | (entry->key_path.empty() ? MF_GRAYED : 0), cmd::kHistoryOpenTarget, util::Tr(L"&Open Entry"));
        AppendMenuW(menu, MF_STRING | (missing_rename || PrepareHistoryRevert(*entry, &prepared_revert) ? 0 : MF_GRAYED), cmd::kHistoryRevert, util::Tr(L"R&evert"));
        AppendMenuW(menu, MF_SEPARATOR, 0, nullptr);
        AppendMenuW(menu, MF_STRING, cmd::kEditCopyKey, util::Tr(L"&Copy"));
        AppendMenuW(menu, MF_SEPARATOR, 0, nullptr);
        AppendMenuW(menu, MF_STRING, cmd::kHistoryRemove, util::Tr(L"Remove &from History"));
    }
    else
    {
        AppendMenuW(menu, MF_STRING, cmd::kViewRefresh, util::Tr(L"&Refresh"));
        AppendMenuW(menu, MF_SEPARATOR, 0, nullptr);
    }
    AppendMenuW(menu, MF_STRING | (change_history_.entries().empty() ? MF_GRAYED : 0), cmd::kEditDelete, util::Tr(L"Clear &History"));

    const int command = win32ui::TrackContextMenu(menu, screen_pt, hwnd_);

    if (missing_rename && (command == cmd::kHistoryOpenTarget || command == cmd::kHistoryRevert))
    {
        ui::ShowError(hwnd_, util::Tr(L"The key couldn't be found."));
    }
    else if (command == cmd::kHistoryOpenTarget && entry)
    {
        if (!OpenHistoryTarget(*entry))
        {
            ui::ShowError(hwnd_, util::Tr(L"Failed to open history target."));
        }
    }
    else if (command == cmd::kHistoryRevert && entry)
    {
        RevertHistoryEntry(*entry);
    }
    else if (command == cmd::kEditCopyKey && entry)
    {
        const std::wstring combined =
            entry->time_text + L" | " + entry->action + L" | " + entry->old_data + L" | " + entry->new_data;
        ui::CopyText(hwnd_, combined);
    }
    else if (command == cmd::kHistoryRemove)
    {
        RemoveSelectedHistoryItems();
    }
    else if (command == cmd::kViewRefresh)
    {
        RefreshHistory();
    }
    else if (command == cmd::kEditDelete)
    {
        ClearHistoryItems(true);
    }
}

void MainWindow::Impl::ShowSearchResultContextMenu(int index, POINT screen_pt)
{
    if (!search_results_list_ || index < 0)
    {
        return;
    }

    const int search_index = SearchIndexFromTab(TabCtrl_GetCurSel(tab_));
    if (static_cast<size_t>(index) >= SearchRowCount(search_index))
    {
        return;
    }

    SearchTab& search_tab = search_tabs_[static_cast<size_t>(search_index)];
    std::wstring key_path;
    std::wstring first_key_path;
    std::wstring second_key_path;
    std::wstring row_value_name;
    search::Source first_source;
    search::Source second_source;
    const bool compare_row = search_tab.is_compare;
    search::Source row_source;
    size_t source_index = SIZE_MAX;
    bool trace_row = false;
    bool is_key_row = true;
    bool value_on_second = false;
    if (compare_row)
    {
        if (!search_tab.sources.empty())
        {
            first_source = search_tab.sources.front();
        }
        if (search_tab.sources.size() > 1)
        {
            second_source = search_tab.sources[1];
        }
        const auto& row = search_tab.compare_rows[static_cast<size_t>(index)];
        key_path = row.key_path;
        first_key_path = row.first_key_path;
        second_key_path = row.second_key_path;
        is_key_row = row.is_key;
        if (!is_key_row)
        {
            row_value_name = row.value_name;
            value_on_second = row.first_missing;
        }
    }
    else
    {
        const auto& row = search_tab.results[static_cast<size_t>(index)];
        key_path = row.key_path;
        source_index = row.source;
        if (source_index < search_tab.sources.size())
        {
            row_source = search_tab.sources[source_index];
        }
        trace_row = row.kind == search::ResultKind::kTraceValue;
        is_key_row = search::IsKeyRow(row);
        if (!is_key_row)
        {
            row_value_name = row.value_name;
        }
    }
    if (key_path.empty())
    {
        return;
    }
    const bool find_value = !compare_row && !is_key_row && !trace_row;
    const auto target = find_value ? SearchValueTarget(search_tab, {&index, 1}) : std::nullopt;
    search::Source target_source = row_source;
    std::wstring target_path = key_path;
    RegistryNode node;
    if (compare_row)
    {
        const bool second_side = first_key_path.empty() || value_on_second;
        target_source = second_side ? second_source : first_source;
        target_path = second_side ? second_key_path : first_key_path;
        source_index = second_side ? 1 : 0;
    }
    const int slot = FindSourceTab(target_source);
    auto owner = target ? target->session.lock() : nullptr;
    bool node_ok = target.has_value();
    if (target)
    {
        node = target->node;
    }
    else if (!find_value)
    {
        if (slot >= 0)
        {
            owner = tabs_[static_cast<size_t>(slot)].session;
        }
        auto path = target_path;
        if (owner && target_source.kind == search::Source::Kind::kOffline)
        {
            path = OfflineSourcePath(*owner, std::move(path), target_source.name);
        }
        if (source_index >= search_tab.sources.size())
        {
            node_ok = ResolvePathInRoots(browse_.roots(), path, &node);
        }
        else if (target_source.kind == search::Source::Kind::kLocal)
        {
            node_ok = ResolvePathInRoots(LocalRoots(target_source.view), path, &node);
        }
        else if (owner)
        {
            node_ok = ResolvePathInRoots(owner->roots, path, &node);
        }
    }
    KeyInfo info = {};
    bool key_exists = target || (slot >= 0 && node_ok && RegistryStore::QueryKeyInfo(node, &info));
    bool can_modify = !settings_.read_only;
    bool can_rename = key_exists && can_modify && (is_key_row ? !node.subkey.empty() : !row_value_name.empty());
    bool can_delete = key_exists && can_modify && (!is_key_row || !node.subkey.empty());
    bool can_export = key_exists;
    bool can_permissions = key_exists && can_modify && target_source.kind != search::Source::Kind::kRegFile;
    bool can_open_hive = key_exists && CanOpenHiveFile(node);

    enum
    {
        kSearchOpenKey = 51000,
        kSearchOpenKeyNewTab = 51001,
        kSearchOpenSecondKey = 51019,
        kSearchOpenSecondKeyNewTab = 51020,
        kSearchModify = 51002,
        kSearchModifyBinary = 51003,
        kSearchModifyComment = 51004,
        kSearchDecodeValue = 51021,
        kSearchCopyKeyName = 51005,
        kSearchCopyKeyPath = 51006,
        kSearchPermissions = 51007,
        kSearchOpenHive = 51008,
        kSearchExport = 51009,
        kSearchRename = 51010,
        kSearchDelete = 51011,
    };

    HMENU menu = CreatePopupMenu();
    if (compare_row)
    {
        const UINT first_flags = MF_STRING | (first_key_path.empty() ? MF_GRAYED : 0);
        const UINT second_flags = MF_STRING | (second_key_path.empty() ? MF_GRAYED : 0);
        const UINT first_open_flags = first_flags | (FindSourceTab(first_source) < 0 ? MF_GRAYED : 0);
        const UINT second_open_flags = second_flags | (FindSourceTab(second_source) < 0 ? MF_GRAYED : 0);
        AppendMenuW(menu, first_open_flags, kSearchOpenKey, util::Tr(L"Open &First Entry"));
        AppendMenuW(menu, first_flags, kSearchOpenKeyNewTab, util::Tr(L"Open Fi&rst Entry in New Tab"));
        AppendMenuW(menu, second_open_flags, kSearchOpenSecondKey, util::Tr(L"&Open Second Entry"));
        AppendMenuW(menu, second_flags, kSearchOpenSecondKeyNewTab, util::Tr(L"Open &Second Entry in New Tab"));
    }
    else
    {
        const UINT open_flags = MF_STRING | (slot < 0 ? MF_GRAYED : 0);
        win32ui::AppendMenuItem(menu, open_flags, kSearchOpenKey, util::Tr(L"Open &Key"), SearchResultOpensInNewTab() ? nullptr : L"Enter");
        win32ui::AppendMenuItem(menu, MF_STRING, kSearchOpenKeyNewTab, util::Tr(L"Open Key in New &Tab"), L"Ctrl+Shift+G");
    }
    AppendMenuW(menu, MF_SEPARATOR, 0, nullptr);
    if (!is_key_row)
    {
        AppendMenuW(menu, MF_STRING, kSearchModify, util::Tr(L"&Modify..."));
        AppendMenuW(menu, MF_STRING, kSearchModifyBinary, util::Tr(L"Modify &Binary Data..."));
        AppendMenuW(menu, MF_STRING | (trace_row ? MF_GRAYED : 0), kSearchDecodeValue, util::Tr(L"Decode &Value..."));
        AppendMenuW(menu, MF_STRING, kSearchModifyComment, util::Tr(L"Modif&y Comment..."));
        AppendMenuW(menu, MF_SEPARATOR, 0, nullptr);
    }
    AppendMenuW(menu, MF_STRING, kSearchCopyKeyName, util::Tr(L"&Copy Key Name"));
    AppendMenuW(menu, MF_STRING, kSearchCopyKeyPath, util::Tr(L"Copy Key &Path"));
    AppendSubmenu(menu, BuildCopyKeyPathMenu(registry_path::HasPowerShellDrive(key_path)), util::Tr(L"Copy Key Path &As"));
    UINT open_hive_flags = MF_STRING | (can_open_hive ? 0 : MF_GRAYED);
    AppendMenuW(menu, open_hive_flags, kSearchOpenHive, util::Tr(L"On-Disk &Hive File"));
    AppendMenuW(menu, MF_SEPARATOR, 0, nullptr);
    UINT export_flags = MF_STRING | (can_export ? 0 : MF_GRAYED);
    AppendMenuW(menu, export_flags, kSearchExport, util::Tr(L"&Export..."));
    AppendMenuW(menu, MF_SEPARATOR, 0, nullptr);
    UINT rename_flags = MF_STRING | (can_rename ? 0 : MF_GRAYED);
    UINT delete_flags = MF_STRING | (can_delete ? 0 : MF_GRAYED);
    AppendMenuW(menu, rename_flags, kSearchRename, util::Tr(L"Re&name"));
    AppendMenuW(menu, delete_flags, kSearchDelete, util::Tr(L"&Delete"));
    AppendMenuW(menu, MF_SEPARATOR, 0, nullptr);
    UINT permissions_flags = MF_STRING | (can_permissions ? 0 : MF_GRAYED);
    AppendMenuW(menu, permissions_flags, kSearchPermissions, util::Tr(L"Perm&issions..."));

    const int command = win32ui::TrackContextMenu(menu, screen_pt, hwnd_);
    if (command == 0)
    {
        return;
    }

    auto open_key = [&](bool new_tab) {
        return OpenSourceEntry(target_source, target_path, row_value_name, new_tab, !is_key_row);
    };
    auto run_on_key = [&](int command) {
        if (!open_key(false))
        {
            return;
        }
        if (browse_.tree().hwnd())
        {
            SetFocus(browse_.tree().hwnd());
        }
        HandleMenuCommand(command);
    };
    auto run_on_value = [&](int command) {
        if (find_value)
        {
            if (!target)
            {
                ui::ShowError(hwnd_, util::Tr(L"Failed to read value."));
                return;
            }
            if (command != cmd::kEditRename)
            {
                HandleMenuCommand(command, &*target);
                return;
            }
            if (!EnsureSameTarget(*target) || !RegistryStore::QueryValue(node, row_value_name, nullptr))
            {
                return;
            }
            const auto source = std::ranges::find(tabs_, owner, &TabEntry::session);
            if (source == tabs_.end() || !ActivateTabIndex(static_cast<int>(source - tabs_.begin())) || session_ != owner ||
                !SelectTreePath(registry_path::Build(node)) || !browse_.current_node() || !SameNode(node, *browse_.current_node()))
            {
                return;
            }
            SelectValueWhenReady(row_value_name);
        }
        else
        {
            RegistryValue value;
            // a compared value gone since then would be created by Modify
            if (is_key_row || (compare_row && !RegistryStore::QueryValue(node, row_value_name, &value)) || !open_key(false))
            {
                return;
            }
        }
        if (browse_.SelectValue(row_value_name))
        {
            if (browse_.values().hwnd())
            {
                SetFocus(browse_.values().hwnd());
            }
            HandleMenuCommand(command);
            return;
        }
        if (pending_value_ && value_list_loading_)
        {
            pending_value_->command = command;
        }
    };
    auto run_on_target = [&](int command) {
        if (is_key_row)
        {
            run_on_key(command);
        }
        else
        {
            run_on_value(command);
        }
    };

    switch (command)
    {
    case kSearchOpenKey:
    case kSearchOpenKeyNewTab:
        {
            const bool new_tab = command == kSearchOpenKeyNewTab || SearchResultOpensInNewTab();
            if (compare_row)
            {
                OpenSourceEntry(first_source, first_key_path, row_value_name, new_tab, !is_key_row);
                return;
            }
            open_key(new_tab);
            return;
        }
    case kSearchOpenSecondKey:
    case kSearchOpenSecondKeyNewTab:
        OpenSourceEntry(second_source, second_key_path, row_value_name, command == kSearchOpenSecondKeyNewTab || SearchResultOpensInNewTab(), !is_key_row);
        return;
    case kSearchModify:
        run_on_value(cmd::kEditModify);
        return;
    case kSearchModifyBinary:
        run_on_value(cmd::kEditModifyBinary);
        return;
    case kSearchModifyComment:
        run_on_value(cmd::kEditModifyComment);
        return;
    case kSearchDecodeValue:
        run_on_value(cmd::kEditDecodeValue);
        return;
    case kSearchCopyKeyName:
        {
            std::wstring name;
            if (node_ok)
            {
                name = registry_path::DisplayName(LeafName(node));
            }
            else
            {
                size_t pos = key_path.find_last_of(L"\\/");
                name = (pos == std::wstring::npos) ? key_path : key_path.substr(pos + 1);
            }
            if (!name.empty())
            {
                ui::CopyText(hwnd_, name);
            }
            return;
        }
    case kSearchCopyKeyPath:
        ui::CopyText(hwnd_, key_path);
        return;
    case cmd::kEditCopyKeyPathAbbrev:
    case cmd::kEditCopyKeyPathRegEdit:
    case cmd::kEditCopyKeyPathRegFile:
    case cmd::kEditCopyKeyPathPowerShell:
    case cmd::kEditCopyKeyPathPowerShellProvider:
    case cmd::kEditCopyKeyPathEscaped:
    case cmd::kEditCopyKeyPathNative:
    case cmd::kEditCopyKeyPathNativeResolved:
        CopyKeyPathAs(command, node, key_path);
        return;
    case kSearchPermissions:
        if (can_permissions && target)
        {
            HandleMenuCommand(cmd::kEditPermissions, &*target);
        }
        else if (can_permissions)
        {
            run_on_key(cmd::kEditPermissions);
        }
        return;
    case kSearchOpenHive:
        if (can_open_hive)
        {
            run_on_key(cmd::kOptionsHiveFileDir);
        }
        return;
    case kSearchExport:
        if (can_export)
        {
            run_on_target(cmd::kFileExport);
        }
        return;
    case kSearchRename:
        if (can_rename)
        {
            run_on_target(cmd::kEditRename);
        }
        return;
    case kSearchDelete:
        if (can_delete)
        {
            run_on_target(cmd::kEditDelete);
        }
        return;
    default:
        return;
    }
}

}
