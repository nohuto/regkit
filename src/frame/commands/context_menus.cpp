// Copyright (C) 2026 nohuto
// SPDX-License-Identifier: AGPL-3.0-or-later

#include "frame/window_impl.h"

#include "frame/commands/command_detail.h"
#include "registry/registry_path.h"
#include "registry/value_format.h"
#include "ui/feedback.h"
#include "win32/translation.h"

#include <win32ui/dialog/message_dialog.h>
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

enum
{
    kSearchOpenKey = 51000,
    kSearchOpenKeyNewTab = 51001,
    kSearchCopyKeyName = 51005,
    kSearchCopyKeyPath = 51006,
    kSearchOpenHive = 51008,
    kSearchOpenSecondKey = 51019,
    kSearchOpenSecondKeyNewTab = 51020,
};

} // namespace

struct MainWindow::Impl::ResultRow
{
    std::wstring key_path;
    std::wstring value_name;
    search::Source source;
    RegistryNode node;
    bool is_key = true;
    bool is_trace = false;
    bool value_menu = false;
    bool single = false;
    bool node_ok = false;
    bool key_exists = false;
    bool can_modify = false;
    std::optional<bool> can_favorite; // only Find rows have the command
};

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
            win32ui::ShellOpen(hwnd_, links[command - cmd::kOpenLinkBase].c_str());
        }
        return 0;
    }
    return command;
}

void MainWindow::Impl::ShowValueContextMenu(int index, POINT screen_pt)
{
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
    else
    {
        const bool created = entry.revert_kind == HistoryEntry::RevertKind::kDeleteKey;
        if ((created || entry.revert_kind == HistoryEntry::RevertKind::kRenameKey) && entry.raw_subkey.empty())
        {
            entry.key_path += L"\\" + (created ? registry_path::DisplayName(entry.revert_value.name) : entry.new_data);
        }
        if (!OpenHistoryTarget(entry))
        {
            ui::ShowError(hwnd_, util::Tr(L"Failed to open history target."));
        }
    }
}

void MainWindow::Impl::ShowHistoryContextMenu(int index, POINT screen_pt)
{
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
    if (search_tab.is_compare)
    {
        ShowCompareRowMenu(search_tab, static_cast<size_t>(index), screen_pt);
    }
    else
    {
        ShowFindRowMenu(search_tab, static_cast<size_t>(index), screen_pt);
    }
}

void MainWindow::Impl::ShowFindRowMenu(SearchTab& search_tab, size_t index, POINT screen_pt)
{
    const auto& result = search_tab.results[index];
    if (result.key_path.empty())
    {
        return;
    }
    const size_t source_index = result.source;
    const auto raw_subkey = result.raw_subkey;
    ResultRow row;
    row.key_path = result.key_path;
    if (source_index < search_tab.sources.size())
    {
        row.source = search_tab.sources[source_index];
    }
    row.is_trace = result.kind == search::ResultKind::kTraceValue;
    row.is_key = search::IsKeyRow(result);
    if (!row.is_key)
    {
        row.value_name = result.value_name;
    }
    row.single = ListView_GetSelectedCount(search_results_list_) == 1;
    row.value_menu = !row.is_key && !row.is_trace;
    const auto target = row.value_menu ? SearchValueTarget(search_tab, win32ui::SelectedListItems(search_results_list_)) : std::nullopt;
    const uint64_t generation = search_tab.generation;
    std::shared_ptr<RegistrySession> producer;
    row.node_ok = target.has_value();
    if (target)
    {
        row.node = target->node;
        producer = target->session.lock();
    }
    else if (row.single && !row.value_menu)
    {
        if (const auto* owner = SearchSourceTab(search_tab, source_index))
        {
            producer = owner->session;
            row.node_ok = ResolveSearchNode(row.source, result, producer->roots, &row.node);
        }
    }
    KeyInfo info = {};
    row.key_exists = target || (row.node_ok && RegistryStore::QueryKeyInfo(row.node, &info));
    if (row.key_exists && producer)
    {
        search_tab.source_sessions[source_index] = producer;
    }
    row.can_modify = row.key_exists && !settings_.read_only && !search_tab.run;
    row.can_favorite = row.key_exists && FavoriteTarget(row.node, row.source);

    HMENU menu = CreatePopupMenu();
    if (!menu)
    {
        return;
    }
    const UINT flags = MF_STRING | (row.single && SearchUserMatches(row.source, row.key_path) ? 0 : MF_GRAYED);
    const UINT open_flags = flags | (FindSourceTab(row.source) < 0 ? MF_GRAYED : 0);
    win32ui::AppendMenuItem(menu, open_flags, kSearchOpenKey, util::Tr(L"Open &Key"), row.value_menu || SearchResultOpensInNewTab() ? nullptr : L"Enter");
    win32ui::AppendMenuItem(menu, flags, kSearchOpenKeyNewTab, util::Tr(L"Open Key in New &Tab"), L"Ctrl+Shift+G");
    const int command = TrackResultMenu(menu, screen_pt, row, target ? &*target : nullptr);
    if (command == 0 || (!row.single && !target) || RunResultCopyCommand(command, row))
    {
        return;
    }

    auto open_key = [&](bool new_tab) {
        return SearchUserMatches(row.source, row.key_path) &&
               OpenSourceEntry(row.source, row.key_path, row.value_name, new_tab, !row.is_key, false, raw_subkey.get());
    };
    auto run_on_key = [&](int command) {
        const auto* shown = ShownSearchTab();
        if (!row.key_exists || !shown || shown->generation != generation)
        {
            return;
        }
        const auto* owner = SearchSourceTab(*shown, source_index);
        if (!owner || owner->session != producer || !RegistryStore::KeyExists(row.node))
        {
            return;
        }
        const int index = static_cast<int>(owner - tabs_.data());
        if (!ActivateTabIndex(index) || session_ != producer)
        {
            return;
        }
        const ValueTarget key{producer, tabs_[index].id, row.node, row.source};
        if (!SelectTreePath(registry_path::Build(row.node), raw_subkey.get()))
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
                ShowPermissionsDialog(row.node, &key);
            }
            return;
        }
        if (GetFocus() == browse_.tree().hwnd())
        {
            HandleMenuCommand(command);
        }
    };

    switch (command)
    {
    case kSearchOpenKey:
    case kSearchOpenKeyNewTab:
        open_key(command == kSearchOpenKeyNewTab || SearchResultOpensInNewTab());
        return;
    case cmd::kFavoritesAdd:
        if (*row.can_favorite)
        {
            AddFavorite(row.node);
        }
        return;
    case kSearchOpenHive:
        run_on_key(cmd::kOptionsHiveFileDir);
        return;
    }
    if (target)
    {
        HandleMenuCommand(command, &*target);
    }
    else if (row.value_menu)
    {
        return;
    }
    else if (row.is_key || command == cmd::kEditPermissions)
    {
        run_on_key(command);
    }
    else if (open_key(false))
    {
        RunOnResultValue(command, row.value_name);
    }
}

void MainWindow::Impl::ShowCompareRowMenu(const SearchTab& search_tab, size_t index, POINT screen_pt)
{
    const auto& result = search_tab.compare_rows[index];
    if (search_tab.sources.size() < 2 || result.key_path.empty())
    {
        return;
    }
    const search::Source first_source = search_tab.sources[0];
    const search::Source second_source = search_tab.sources[1];
    const std::wstring first_key_path = result.first_key_path;
    const std::wstring second_key_path = result.second_key_path;
    const bool second_side = first_key_path.empty() || (!result.is_key && result.first_missing);
    const std::wstring& target_path = second_side ? second_key_path : first_key_path;
    ResultRow row;
    row.key_path = result.key_path;
    row.source = second_side ? second_source : first_source;
    row.is_key = result.is_key;
    if (!row.is_key)
    {
        row.value_name = result.value_name;
    }
    row.single = ListView_GetSelectedCount(search_results_list_) == 1;
    const int slot = FindSourceTab(row.source);
    if (row.single)
    {
        const auto owner = slot >= 0 ? tabs_[static_cast<size_t>(slot)].session : nullptr;
        auto path = target_path;
        if (owner && row.source.kind == search::Source::Kind::kOffline)
        {
            path = OfflineSourcePath(*owner, std::move(path), row.source.name);
        }
        if (row.source.kind == search::Source::Kind::kLocal)
        {
            row.node_ok = ResolvePathInRoots(LocalRoots(row.source.view), path, &row.node);
        }
        else if (owner)
        {
            row.node_ok = ResolvePathInRoots(owner->roots, path, &row.node);
        }
    }
    KeyInfo info = {};
    row.key_exists = row.node_ok && slot >= 0 && RegistryStore::QueryKeyInfo(row.node, &info);
    row.can_modify = row.key_exists && !settings_.read_only && !search_tab.run;

    HMENU menu = CreatePopupMenu();
    if (!menu)
    {
        return;
    }
    const UINT first_flags = MF_STRING | (!row.single || first_key_path.empty() ? MF_GRAYED : 0);
    const UINT second_flags = MF_STRING | (!row.single || second_key_path.empty() ? MF_GRAYED : 0);
    const UINT first_open_flags = first_flags | (FindSourceTab(first_source) < 0 ? MF_GRAYED : 0);
    const UINT second_open_flags = second_flags | (FindSourceTab(second_source) < 0 ? MF_GRAYED : 0);
    AppendMenuW(menu, first_open_flags, kSearchOpenKey, util::Tr(L"Open &First Entry"));
    AppendMenuW(menu, first_flags, kSearchOpenKeyNewTab, util::Tr(L"Open Fi&rst Entry in New Tab"));
    AppendMenuW(menu, second_open_flags, kSearchOpenSecondKey, util::Tr(L"&Open Second Entry"));
    AppendMenuW(menu, second_flags, kSearchOpenSecondKeyNewTab, util::Tr(L"Open &Second Entry in New Tab"));
    const int command = TrackResultMenu(menu, screen_pt, row);
    if (command == 0 || !row.single || RunResultCopyCommand(command, row))
    {
        return;
    }

    auto open_key = [&] { return OpenSourceEntry(row.source, target_path, row.value_name, false, !row.is_key); };
    switch (command)
    {
    case kSearchOpenKey:
    case kSearchOpenKeyNewTab:
        OpenSourceEntry(first_source, first_key_path, row.value_name, command == kSearchOpenKeyNewTab || SearchResultOpensInNewTab(), !row.is_key);
        return;
    case kSearchOpenSecondKey:
    case kSearchOpenSecondKeyNewTab:
        OpenSourceEntry(second_source, second_key_path, row.value_name, command == kSearchOpenSecondKeyNewTab || SearchResultOpensInNewTab(), !row.is_key);
        return;
    }
    if (row.is_key || command == cmd::kEditPermissions || command == kSearchOpenHive)
    {
        if (open_key())
        {
            SetFocus(browse_.tree().hwnd());
            HandleMenuCommand(command == kSearchOpenHive ? cmd::kOptionsHiveFileDir : command);
        }
    }
    else if (RegistryStore::QueryValue(row.node, row.value_name, nullptr) && open_key())
    {
        RunOnResultValue(command, row.value_name);
    }
}

// adds everything below the open commands, 0 when a list command already ran
int MainWindow::Impl::TrackResultMenu(HMENU menu, POINT screen_pt, const ResultRow& row, const ValueTarget* target)
{
    const auto flags = [](bool enabled) { return MF_STRING | (enabled ? 0u : MF_GRAYED); };
    const UINT one = flags(row.single);
    AppendMenuW(menu, MF_SEPARATOR, 0, nullptr);
    if (!row.is_key && !row.value_menu)
    {
        AppendMenuW(menu, one, cmd::kEditModify, util::Tr(L"&Modify..."));
        AppendMenuW(menu, one, cmd::kEditModifyBinary, util::Tr(L"Modify &Binary Data..."));
        AppendMenuW(menu, flags(row.single && !row.is_trace), cmd::kEditDecodeValue, util::Tr(L"Decode &Value..."));
        AppendMenuW(menu, one, cmd::kEditModifyComment, util::Tr(L"Modif&y Comment..."));
        AppendMenuW(menu, MF_SEPARATOR, 0, nullptr);
    }
    win32ui::AppendListRowCommands(menu, search_results_list_);
    AppendMenuW(menu, MF_SEPARATOR, 0, nullptr);
    AppendMenuW(menu, one, kSearchCopyKeyName, util::Tr(L"&Copy Key Name"));
    AppendMenuW(menu, one, kSearchCopyKeyPath, row.value_menu ? util::Tr(L"Copy Key Pat&h") : util::Tr(L"Copy Key &Path"));
    AppendSubmenu(menu, BuildCopyKeyPathMenu(registry_path::HasPowerShellDrive(row.key_path)), util::Tr(L"Copy Key Path &As"), one);
    const bool has_hive = row.single && row.key_exists && CanOpenHiveFile(row.node);
    AppendMenuW(menu, flags(has_hive), kSearchOpenHive, row.value_menu ? util::Tr(L"On-Disk Hive &File") : util::Tr(L"On-Disk &Hive File"));
    AppendMenuW(menu, MF_SEPARATOR, 0, nullptr);
    int command;
    if (row.value_menu)
    {
        command = TrackValueMenu(menu, screen_pt, target);
    }
    else
    {
        const bool has_parent = !row.node.subkey.empty();
        AppendMenuW(menu, flags(row.key_exists), cmd::kFileExport, util::Tr(L"&Export..."));
        if (row.can_favorite)
        {
            AppendMenuW(menu, flags(*row.can_favorite), cmd::kFavoritesAdd, util::Tr(L"Add to &Favorites..."));
        }
        AppendMenuW(menu, MF_SEPARATOR, 0, nullptr);
        AppendMenuW(menu, flags(row.can_modify && (row.is_key ? has_parent : !row.value_name.empty())), cmd::kEditRename, util::Tr(L"Re&name"));
        AppendMenuW(menu, flags(row.can_modify && (!row.is_key || has_parent)), cmd::kEditDelete, util::Tr(L"&Delete"));
        AppendMenuW(menu, MF_SEPARATOR, 0, nullptr);
        AppendMenuW(menu, flags(row.can_modify && row.source.kind != search::Source::Kind::kRegFile), cmd::kEditPermissions, util::Tr(L"Perm&issions..."));
        command = win32ui::TrackContextMenu(menu, screen_pt, hwnd_);
    }
    return win32ui::RunListRowCommand(search_results_list_, static_cast<UINT>(command)) ? 0 : command;
}

bool MainWindow::Impl::RunResultCopyCommand(int command, const ResultRow& row)
{
    switch (command)
    {
    case kSearchCopyKeyName:
        {
            const std::wstring name = row.node_ok ? registry_path::DisplayName(LeafName(row.node)) : row.key_path.substr(row.key_path.find_last_of(L"\\/") + 1);
            if (!name.empty())
            {
                win32ui::CopyTextOrShowError(hwnd_, name);
            }
            return true;
        }
    case kSearchCopyKeyPath:
        win32ui::CopyTextOrShowError(hwnd_, row.key_path);
        return true;
    case cmd::kEditCopyKeyPathAbbrev:
    case cmd::kEditCopyKeyPathRegEdit:
    case cmd::kEditCopyKeyPathRegFile:
    case cmd::kEditCopyKeyPathPowerShell:
    case cmd::kEditCopyKeyPathPowerShellProvider:
    case cmd::kEditCopyKeyPathEscaped:
    case cmd::kEditCopyKeyPathNative:
    case cmd::kEditCopyKeyPathNativeResolved:
        CopyKeyPathAs(command, row.node, row.key_path);
        return true;
    }
    return false;
}

void MainWindow::Impl::RunOnResultValue(int command, const std::wstring& value_name)
{
    if (browse_.SelectValue(value_name))
    {
        SetFocus(browse_.values().hwnd());
        HandleMenuCommand(command);
    }
    else if (pending_value_ && value_list_loading_)
    {
        pending_value_->command = command;
    }
}

} // namespace regkit
