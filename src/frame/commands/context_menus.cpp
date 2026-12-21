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
    bool favorite = false;
    std::wstring expand_label;
};

bool FavoriteTarget(const RegistryNode& node, const search::Source& source)
{
    return source.kind == search::Source::Kind::kLocal && !node.simulated && !RegistryStore::IsVirtualRoot(node.root);
}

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
    frame::AppendCommand(menu, flags(key.favorite), cmd::kFavoritesAdd, util::Tr(L"Add to &Favorites..."));
    AppendMenuW(menu, MF_SEPARATOR, 0, nullptr);
    frame::AppendCommand(menu, MF_STRING, cmd::kViewRefresh, util::Tr(L"&Refresh"));
    AppendMenuW(menu, MF_SEPARATOR, 0, nullptr);
    frame::AppendCommand(menu, flags(key.can_rename && key.can_modify), cmd::kEditRename, util::Tr(L"Re&name"));
    frame::AppendCommand(menu, flags(key.can_rename && key.can_modify), cmd::kEditDelete, util::Tr(L"&Delete"));
    AppendMenuW(menu, MF_SEPARATOR, 0, nullptr);
    frame::AppendCommand(menu, flags(writable && key.has_security), cmd::kEditPermissions, util::Tr(L"Perm&issions..."));
    frame::AppendCommand(menu, flags(key.has_node), cmd::kEditKeyInfo, util::Tr(L"&Key Information..."));
}

} // namespace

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
    key.favorite = FavoriteNode(node) != nullptr;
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

    const auto session = session_;
    const RegistryTree* tree = &browse_.tree();
    const auto selected = node ? std::optional(*node) : std::nullopt;
    const int command = win32ui::TrackContextMenu(menu, screen_pt, hwnd_);
    if (command && EnsureSameTarget(session.get(), tree, selected ? &*selected : nullptr))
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

int MainWindow::Impl::TrackValueMenu(HMENU menu, POINT screen_pt, const ValueTarget* target, bool simulated)
{
    const bool find_value = IsSearchTabSelected();
    const auto flags = [&](int command) { return ValueCommandEnabled(command, target) ? MF_STRING : MF_STRING | MF_GRAYED; };
    win32ui::AppendMenuItem(menu, flags(cmd::kEditModify), cmd::kEditModify, util::Tr(L"&Modify..."), L"Enter");
    frame::AppendCommand(menu, flags(cmd::kEditModifyBinary), cmd::kEditModifyBinary, util::Tr(L"Modify &Binary Data..."));
    frame::AppendCommand(menu, flags(cmd::kEditChangeType), cmd::kEditChangeType, find_value ? util::Tr(L"Chan&ge Data Type...") : util::Tr(L"C&hange Data Type..."));
    frame::AppendCommand(menu, flags(cmd::kEditBits), cmd::kEditBits, util::Tr(L"Edit Bit&s..."));
    frame::AppendCommand(menu, flags(cmd::kEditDecodeValue), cmd::kEditDecodeValue, util::Tr(L"Decode &Value..."));
    frame::AppendCommand(menu, flags(cmd::kEditModifyComment), cmd::kEditModifyComment, util::Tr(L"Modif&y Comment..."));
    frame::AppendCommand(menu, MF_STRING, cmd::kEditResetDefault, find_value ? util::Tr(L"&Reset to Default") : util::Tr(L"Reset &to Default"));
    AppendMenuW(menu, MF_SEPARATOR, 0, nullptr);
    frame::AppendCommand(menu, flags(cmd::kEditCopyValueName), cmd::kEditCopyValueName, find_value ? util::Tr(L"Copy Val&ue Name") : util::Tr(L"Co&py Value Name"));
    frame::AppendCommand(menu, flags(cmd::kEditCopyValueData), cmd::kEditCopyValueData, find_value ? util::Tr(L"Copy Va&lue Data") : util::Tr(L"&Copy Value Data"));
    std::vector<std::wstring> links;
    if (ValueCommandEnabled(cmd::kEditCopyValueName, target))
    {
        const auto& row = target->values.front();
        const changes::CommentTarget comment{CommentKeyPath(target->node), row.name, row.type, row.data_size, false, CommentSource(target->source, target->node.root)};
        std::wstring text = changes::ResolveComment(value_comments_, default_comments_, comment).rule.text;
        RegistryValue entry;
        if ((row.type == REG_SZ || row.type == REG_EXPAND_SZ || row.type == REG_MULTI_SZ) && GetValueEntry(target->node, row.name, &entry))
        {
            text = value_format::DisplayData(entry.type, entry.data.data(), static_cast<DWORD>(entry.data.size())) + L'\n' + text;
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
    bool can_export = ValueCommandEnabled(cmd::kFileExport, target);
    if (!target && !find_value && browse_.current_node() && !browse_.current_node()->simulated)
    {
        can_export = std::ranges::any_of(SelectedListRows(browse_.values()), [](const ListRow* row) { return !row->missing; });
    }
    frame::AppendCommand(menu, can_export && !simulated ? MF_STRING : MF_GRAYED, cmd::kFileExport, util::Tr(L"&Export..."));
    const bool favorite = target && !simulated && FavoriteTarget(target->node, target->source);
    frame::AppendCommand(menu, favorite ? MF_STRING : MF_GRAYED, cmd::kFavoritesAdd, util::Tr(L"Add to &Favorites..."));
    AppendMenuW(menu, MF_SEPARATOR, 0, nullptr);
    frame::AppendCommand(menu, flags(cmd::kEditRename), cmd::kEditRename, util::Tr(L"Re&name"));
    frame::AppendCommand(menu, flags(cmd::kEditDelete), cmd::kEditDelete, util::Tr(L"&Delete"));
    if (find_value)
    {
        AppendMenuW(menu, MF_SEPARATOR, 0, nullptr);
        AppendSubmenu(menu, BuildNewMenu(true), util::Tr(L"Ne&w"), flags(cmd::kNewString));
        frame::AppendCommand(menu, flags(cmd::kEditPaste), cmd::kEditPaste, util::Tr(L"&Paste"));
        frame::AppendCommand(menu, flags(cmd::kEditPermissions), cmd::kEditPermissions, util::Tr(L"Perm&issions..."));
    }
    ApplySimpleMode(menu);
    RefreshResetDefaultMenu(menu, target);
    const int command = win32ui::TrackContextMenu(menu, screen_pt, hwnd_);
    if (command >= cmd::kOpenLinkBase && command < cmd::kOpenLinkBase + static_cast<int>(links.size()))
    {
        if (target && (target->tab_id || EnsureSameTarget(*target)))
        {
            ui::ReportUnlessCancelled(hwnd_, win32ui::ShellOpen(hwnd_, links[command - cmd::kOpenLinkBase].c_str()));
        }
        return 0;
    }
    return command;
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
    if (row && row->kind == rowkind::kValue)
    {
        const auto target = MainValueTarget();
        const int command = TrackValueMenu(menu, screen_pt, target ? &*target : nullptr, row->simulated);
        if (command == cmd::kFavoritesAdd)
        {
            if (target && EnsureSameTarget(*target))
            {
                AddFavorite(target->node);
            }
        }
        else if (command)
        {
            HandleMenuCommand(command, target ? &*target : nullptr);
        }
        return;
    }
    const auto selected = browse_.current_node() ? std::optional(*browse_.current_node()) : std::nullopt;
    std::optional<RegistryNode> child;
    if (row && row->kind == rowkind::kKey)
    {
        // key commands need one target row
        const bool single = ListView_GetSelectedCount(browse_.values().hwnd()) == 1;
        KeyMenu key;
        key.has_node = single;
        key.powershell_drive = selected && registry_path::HasPowerShellDrive(registry_path::Build(*selected));
        key.simulated = row->simulated;
        key.can_modify = !settings_.read_only;
        key.has_security = single && selected && !RegistryStore::IsVirtualRoot(selected->root);
        key.can_comment = single && !row->extra.empty();
        key.can_rename = single && !row->extra.empty();
        key.expand_label = util::Tr(L"E&xpand Key");
        if (selected && !row->extra.empty())
        {
            child = ChildNode(*selected, row->extra);
        }
        key.favorite = single && child && !row->simulated && FavoriteNode(&*child) != nullptr;
        if (single && selected && !key.simulated)
        {
            key.source_hive = selected->root == HKEY_CLASSES_ROOT;
            key.hive_file = CanOpenHiveFile(child ? *child : *selected);
        }
        AppendKeyMenu(menu, key);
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

    const auto session = session_;
    const RegistryTree* tree = &browse_.tree();
    const int command = win32ui::TrackContextMenu(menu, screen_pt, hwnd_);
    if (!command || !EnsureSameTarget(session.get(), tree, selected ? &*selected : nullptr))
    {
        return;
    }
    if (child && !SameNode(SelectedKeyNode(), *child))
    {
        ui::ShowError(hwnd_, util::Tr(L"The selection changed. Reopen the menu and choose again."));
        return;
    }
    if (child && command == cmd::kFavoritesAdd)
    {
        AddFavorite(*child);
        return;
    }
    if (child && ((command >= cmd::kNewKey && command <= cmd::kNewExpandString) || command == cmd::kNewVolatileKey || command == cmd::kNewSymbolicLink))
    {
        if (!SelectTreePath(registry_path::Build(*child)) || !browse_.current_node() || !SameNode(*browse_.current_node(), *child))
        {
            ui::ShowError(hwnd_, util::Tr(L"The selection changed. Reopen the menu and choose again."));
            return;
        }
    }
    HandleMenuCommand(command);
}

void MainWindow::Impl::OpenHistoryEntry(HistoryEntry entry)
{
    if (entry.key_path.empty())
    {
        return;
    }
    if (win32ui::StartsWithInsensitive(entry.action, L"Rename value ") && entry.revert_value.name.empty())
    {
        ui::ShowError(hwnd_, util::Tr(L"The key couldn't be found."));
    }
    else if (!OpenHistoryTarget(entry))
    {
        ui::ShowError(hwnd_, util::Tr(L"Failed to open history target."));
    }
}

void MainWindow::Impl::ShowHistoryContextMenu(int index, POINT screen_pt)
{
    if (!history_list_)
    {
        return;
    }
    HMENU menu = CreatePopupMenu();
    if (!menu)
    {
        return;
    }
    std::optional<HistoryEntry> entry;
    if (index >= 0 && static_cast<size_t>(index) < change_history_.entries().size())
    {
        // the menu loop allows appends and sorting
        if (ListView_GetSelectedCount(history_list_) == 1)
        {
            entry = change_history_.entries()[static_cast<size_t>(index)];
        }
        win32ui::AppendMenuItem(menu, MF_STRING | (entry && !entry->key_path.empty() ? 0 : MF_GRAYED), cmd::kHistoryOpenTarget, util::Tr(L"&Open Entry"), L"Enter");
        AppendMenuW(menu, MF_STRING | (entry && PrepareHistoryRevert(*entry) ? 0 : MF_GRAYED), cmd::kHistoryRevert, util::Tr(L"R&evert"));
        AppendMenuW(menu, MF_SEPARATOR, 0, nullptr);
        frame::AppendCommand(menu, MF_STRING, cmd::kEditCopy, util::Tr(L"&Copy"));
        AppendMenuW(menu, MF_SEPARATOR, 0, nullptr);
        win32ui::AppendMenuItem(menu, MF_STRING, cmd::kHistoryRemove, util::Tr(L"Remove &from History"), L"Del");
    }
    else
    {
        AppendMenuW(menu, MF_STRING, cmd::kViewRefresh, util::Tr(L"&Refresh"));
        AppendMenuW(menu, MF_SEPARATOR, 0, nullptr);
    }
    AppendMenuW(menu, MF_STRING | (change_history_.entries().empty() ? MF_GRAYED : 0), cmd::kEditDelete, util::Tr(L"Clear &History"));

    const int command = win32ui::TrackContextMenu(menu, screen_pt, hwnd_);

    if (command == cmd::kHistoryOpenTarget && entry)
    {
        OpenHistoryEntry(std::move(*entry));
    }
    else if (command == cmd::kHistoryRevert && entry)
    {
        RevertHistoryEntry(*entry);
    }
    else if (command == cmd::kEditCopy)
    {
        CopyListSelection(history_list_);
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
    if (!search_results_list_)
    {
        return;
    }
    if (index < 0)
    {
        if (HMENU menu = CreatePopupMenu())
        {
            win32ui::AppendListRowCommands(menu, search_results_list_);
            const int command = win32ui::TrackContextMenu(menu, screen_pt, hwnd_);
            win32ui::RunListRowCommand(search_results_list_, static_cast<UINT>(command));
        }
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
        if (search_tab.sources.size() < 2)
        {
            return;
        }
        first_source = search_tab.sources[0];
        second_source = search_tab.sources[1];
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
    const bool single = ListView_GetSelectedCount(search_results_list_) == 1;
    const bool find_value = !compare_row && !is_key_row && !trace_row;
    const auto target = find_value ? SearchValueTarget(search_tab, win32ui::SelectedListItems(search_results_list_)) : std::nullopt;
    search::Source target_source = row_source;
    std::wstring target_path = key_path;
    const auto raw_subkey = compare_row ? nullptr : search_tab.results[index].raw_subkey;
    RegistryNode node;
    if (compare_row)
    {
        const bool second_side = first_key_path.empty() || value_on_second;
        target_source = second_side ? second_source : first_source;
        target_path = second_side ? second_key_path : first_key_path;
    }
    const int slot = FindSourceTab(target_source);
    const uint64_t generation = search_tab.generation;
    std::shared_ptr<RegistrySession> producer;
    bool node_ok = target.has_value();
    if (target)
    {
        node = target->node;
        producer = target->session.lock();
    }
    else if (single && !compare_row && !find_value)
    {
        if (const auto* owner = SearchSourceTab(search_tab, source_index))
        {
            producer = owner->session;
            node_ok = ResolveSearchNode(target_source, search_tab.results[index], producer->roots, &node);
        }
    }
    else if (single && compare_row)
    {
        const auto owner = slot >= 0 ? tabs_[static_cast<size_t>(slot)].session : nullptr;
        auto path = target_path;
        if (owner && target_source.kind == search::Source::Kind::kOffline)
        {
            path = OfflineSourcePath(*owner, std::move(path), target_source.name);
        }
        if (target_source.kind == search::Source::Kind::kLocal)
        {
            node_ok = ResolvePathInRoots(LocalRoots(target_source.view), path, &node);
        }
        else if (owner)
        {
            node_ok = ResolvePathInRoots(owner->roots, path, &node);
        }
    }
    KeyInfo info = {};
    const bool key_exists = target || (node_ok && (!compare_row || slot >= 0) && RegistryStore::QueryKeyInfo(node, &info));
    if (key_exists && producer)
    {
        search_tab.source_sessions[source_index] = producer;
    }
    bool can_modify = !settings_.read_only && !search_tab.run;
    bool can_rename = key_exists && can_modify && (is_key_row ? !node.subkey.empty() : !row_value_name.empty());
    bool can_delete = key_exists && can_modify && (!is_key_row || !node.subkey.empty());
    bool can_permissions = key_exists && can_modify && target_source.kind != search::Source::Kind::kRegFile;
    bool can_open_hive = single && key_exists && CanOpenHiveFile(node);
    const bool can_favorite = key_exists && !compare_row && FavoriteTarget(node, target_source);

    enum
    {
        kSearchOpenKey = 51000,
        kSearchOpenKeyNewTab = 51001,
        kSearchOpenSecondKey = 51019,
        kSearchOpenSecondKeyNewTab = 51020,
        kSearchCopyKeyName = 51005,
        kSearchCopyKeyPath = 51006,
        kSearchOpenHive = 51008,
    };

    HMENU menu = CreatePopupMenu();
    if (!menu)
    {
        return;
    }
    const UINT one = MF_STRING | (single ? 0 : MF_GRAYED);
    if (compare_row)
    {
        const UINT first_flags = one | (first_key_path.empty() ? MF_GRAYED : 0);
        const UINT second_flags = one | (second_key_path.empty() ? MF_GRAYED : 0);
        const UINT first_open_flags = first_flags | (FindSourceTab(first_source) < 0 ? MF_GRAYED : 0);
        const UINT second_open_flags = second_flags | (FindSourceTab(second_source) < 0 ? MF_GRAYED : 0);
        AppendMenuW(menu, first_open_flags, kSearchOpenKey, util::Tr(L"Open &First Entry"));
        AppendMenuW(menu, first_flags, kSearchOpenKeyNewTab, util::Tr(L"Open Fi&rst Entry in New Tab"));
        AppendMenuW(menu, second_open_flags, kSearchOpenSecondKey, util::Tr(L"&Open Second Entry"));
        AppendMenuW(menu, second_flags, kSearchOpenSecondKeyNewTab, util::Tr(L"Open &Second Entry in New Tab"));
    }
    else
    {
        const UINT flags = one | (SearchUserMatches(target_source, target_path) ? 0 : MF_GRAYED);
        const UINT open_flags = flags | (slot < 0 ? MF_GRAYED : 0);
        win32ui::AppendMenuItem(menu, open_flags, kSearchOpenKey, util::Tr(L"Open &Key"), find_value || SearchResultOpensInNewTab() ? nullptr : L"Enter");
        win32ui::AppendMenuItem(menu, flags, kSearchOpenKeyNewTab, util::Tr(L"Open Key in New &Tab"), L"Ctrl+Shift+G");
    }
    AppendMenuW(menu, MF_SEPARATOR, 0, nullptr);
    if (!is_key_row && !find_value)
    {
        AppendMenuW(menu, one, cmd::kEditModify, util::Tr(L"&Modify..."));
        AppendMenuW(menu, one, cmd::kEditModifyBinary, util::Tr(L"Modify &Binary Data..."));
        AppendMenuW(menu, one | (trace_row ? MF_GRAYED : 0), cmd::kEditDecodeValue, util::Tr(L"Decode &Value..."));
        AppendMenuW(menu, one, cmd::kEditModifyComment, util::Tr(L"Modif&y Comment..."));
        AppendMenuW(menu, MF_SEPARATOR, 0, nullptr);
    }
    win32ui::AppendListRowCommands(menu, search_results_list_);
    AppendMenuW(menu, MF_SEPARATOR, 0, nullptr);
    AppendMenuW(menu, one, kSearchCopyKeyName, util::Tr(L"&Copy Key Name"));
    AppendMenuW(menu, one, kSearchCopyKeyPath, find_value ? util::Tr(L"Copy Key Pat&h") : util::Tr(L"Copy Key &Path"));
    AppendSubmenu(menu, BuildCopyKeyPathMenu(registry_path::HasPowerShellDrive(key_path)), util::Tr(L"Copy Key Path &As"), one);
    UINT open_hive_flags = MF_STRING | (can_open_hive ? 0 : MF_GRAYED);
    AppendMenuW(menu, open_hive_flags, kSearchOpenHive, find_value ? util::Tr(L"On-Disk Hive &File") : util::Tr(L"On-Disk &Hive File"));
    AppendMenuW(menu, MF_SEPARATOR, 0, nullptr);
    int command;
    if (find_value)
    {
        command = TrackValueMenu(menu, screen_pt, target ? &*target : nullptr);
    }
    else
    {
        AppendMenuW(menu, MF_STRING | (key_exists ? 0 : MF_GRAYED), cmd::kFileExport, util::Tr(L"&Export..."));
        if (!compare_row)
        {
            AppendMenuW(menu, MF_STRING | (can_favorite ? 0 : MF_GRAYED), cmd::kFavoritesAdd, util::Tr(L"Add to &Favorites..."));
        }
        AppendMenuW(menu, MF_SEPARATOR, 0, nullptr);
        AppendMenuW(menu, MF_STRING | (can_rename ? 0 : MF_GRAYED), cmd::kEditRename, util::Tr(L"Re&name"));
        AppendMenuW(menu, MF_STRING | (can_delete ? 0 : MF_GRAYED), cmd::kEditDelete, util::Tr(L"&Delete"));
        AppendMenuW(menu, MF_SEPARATOR, 0, nullptr);
        AppendMenuW(menu, MF_STRING | (can_permissions ? 0 : MF_GRAYED), cmd::kEditPermissions, util::Tr(L"Perm&issions..."));
        command = win32ui::TrackContextMenu(menu, screen_pt, hwnd_);
    }
    if (command == 0 || win32ui::RunListRowCommand(search_results_list_, static_cast<UINT>(command)) || (!single && !target))
    {
        return;
    }

    auto open_key = [&](bool new_tab) {
        return (compare_row || SearchUserMatches(target_source, target_path)) &&
               OpenSourceEntry(target_source, target_path, row_value_name, new_tab, !is_key_row, false, raw_subkey.get());
    };
    auto run_on_key = [&](int command) {
        if (!compare_row)
        {
            const auto* shown = ShownSearchTab();
            if (!key_exists || !shown || shown->generation != generation)
            {
                return;
            }
            const auto* owner = SearchSourceTab(*shown, source_index);
            if (!owner || owner->session != producer || !RegistryStore::KeyExists(node))
            {
                return;
            }
            const int index = static_cast<int>(owner - tabs_.data());
            if (!ActivateTabIndex(index) || session_ != producer)
            {
                return;
            }
            const ValueTarget key{producer, tabs_[index].id, node, target_source};
            if (!SelectTreePath(registry_path::Build(node), raw_subkey.get()))
            {
                return;
            }
            SetFocus(browse_.tree().hwnd());
            if (!EnsureSameTarget(key))
            {
                return;
            }
            if (command == cmd::kEditPermissions)
            {
                if (EnsureWritable())
                {
                    ShowPermissionsDialog(node, &key);
                }
                return;
            }
            if (GetFocus() != browse_.tree().hwnd())
            {
                return;
            }
        }
        else if (open_key(false))
        {
            SetFocus(browse_.tree().hwnd());
        }
        else
        {
            return;
        }
        HandleMenuCommand(command);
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
    case cmd::kFavoritesAdd:
        if (can_favorite)
        {
            AddFavorite(node);
        }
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
    case kSearchOpenHive:
        if (can_open_hive)
        {
            run_on_key(cmd::kOptionsHiveFileDir);
        }
        return;
    }
    if (target)
    {
        HandleMenuCommand(command, &*target);
    }
    else if (find_value)
    {
        return;
    }
    else if (is_key_row || command == cmd::kEditPermissions)
    {
        run_on_key(command);
    }
    else if ((!compare_row || RegistryStore::QueryValue(node, row_value_name, nullptr)) && open_key(false))
    {
        if (browse_.SelectValue(row_value_name))
        {
            SetFocus(browse_.values().hwnd());
            HandleMenuCommand(command);
        }
        else if (pending_value_ && value_list_loading_)
        {
            pending_value_->command = command;
        }
    }
}

} // namespace regkit
