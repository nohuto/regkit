// Copyright (C) 2026 nohuto
// SPDX-License-Identifier: AGPL-3.0-or-later

#include "frame/window_impl.h"

#include "frame/detail/draw_detail.h"
#include "frame/detail/file_detail.h"
#include "registry/hive_files.h"
#include "registry/registry_path.h"
#include "ui/feedback.h"
#include "win32/file_dialog.h"
#include "win32/process_rights.h"
#include "win32/registry_native.h"
#include "win32/registry_view.h"
#include "win32/translation.h"

#include <win32ui/dialog/file_dialog.h>
#include <win32ui/dialog/text_prompt.h>
#include <win32ui/system/error_text.h>
#include <win32ui/system/file_io.h>
#include <win32ui/system/paths.h>
#include <win32ui/system/process_token.h>
#include <win32ui/system/strings.h>
#include <win32ui/window.h>

#include <algorithm>
#include <utility>

namespace regkit
{
using namespace window_detail;

namespace
{

bool SaveHiveAtomically(HKEY root, const std::wstring& path, std::wstring* error)
{
    std::wstring temp;
    DWORD probe = ERROR_FILE_EXISTS;
    for (int attempt = 0; attempt < 16 && probe == ERROR_FILE_EXISTS; ++attempt)
    {
        temp = path + win32ui::RandomFileSuffix(L".part");
        probe = GetFileAttributesW(temp.c_str()) == INVALID_FILE_ATTRIBUTES ? GetLastError() : ERROR_FILE_EXISTS;
    }
    if (probe != ERROR_FILE_NOT_FOUND)
    {
        *error = win32ui::FormatWin32Error(probe);
        return false;
    }
    if (RegistryStore::SaveOfflineHive(root, temp, error))
    {
        if (MoveFileExW(temp.c_str(), path.c_str(), MOVEFILE_REPLACE_EXISTING | MOVEFILE_WRITE_THROUGH))
        {
            return true;
        }
        *error = win32ui::FormatWin32Error(GetLastError());
    }
    DeleteFileW(temp.c_str());
    return false;
}

} // namespace

MainWindow::Impl::RegistrySession::~RegistrySession()
{
    if (!reg_file_data.empty())
    {
        for (const auto& entry : roots)
        {
            RegistryStore::UnregisterVirtualRoot(entry.root);
        }
    }
    if (mode != RegistryMode::kOffline)
    {
        return;
    }
    for (const auto& entry : roots)
    {
        RegistryStore::RemoveOfflineRoot(entry.root);
        RegistryStore::CloseOfflineHive(entry.root, nullptr);
    }
}

bool MainWindow::Impl::IsSelectedRegistryTab(int index, const RegistryTree* tree) const
{
    return TabCtrl_GetCurSel(tab_) == index && IsTabKind(index, TabEntry::Kind::kRegistry) && tabs_[static_cast<size_t>(index)].tree == tree;
}

MainWindow::Impl::RegistrySession* MainWindow::Impl::CurrentTabSession()
{
    const int index = CurrentRegistryTabIndex();
    return index >= 0 && static_cast<size_t>(index) < tabs_.size() ? tabs_[static_cast<size_t>(index)].session.get() : nullptr;
}

void MainWindow::Impl::ShowSession(const std::shared_ptr<RegistrySession>& session)
{
    const int index = CurrentRegistryTabIndex();
    if (index >= 0 && static_cast<size_t>(index) < tabs_.size())
    {
        auto& current = tabs_[static_cast<size_t>(index)].session;
        if (std::exchange(current, session) == local_session_ && session != local_session_)
        {
            RetireLocalBindings();
        }
    }
    const bool shown = session_ == session && !browse_.roots().empty();
    session_ = session;
    if (session_->mode == RegistryMode::kLocal)
    {
        session_->roots = LocalRoots(session_->view);
    }
    if (!shown)
    {
        ApplyRegistryRoots(session_->roots);
    }
    RefreshRegistryTabLabels();
    UpdateToolbarStates();
}

void MainWindow::Impl::ApplyRegistryRoots(const std::vector<RegistryRootEntry>& roots)
{
    browse_.roots() = roots;
    ResetHiveListCache();
    pending_value_.reset();
    browse_.set_current_node(nullptr);
    browse_.values().Clear();
    current_key_count_ = 0;
    current_value_count_ = 0;
    browse_.tree().SetRootLabel(TreeRootLabel(), TreeRootIcon());
    browse_.tree().PopulateRoots(browse_.roots());
    ResetNavigationState();
    UpdateStatus();

    SelectDefaultTreeItem();
}

std::vector<std::wstring> MainWindow::Impl::BuildVisibleTreePathParts(const std::wstring& path) const
{
    std::vector<std::wstring> parts = registry_path::Split(path);
    if (parts.empty())
    {
        return parts;
    }

    std::wstring root_label = TreeRootLabel();
    if (!root_label.empty() && !parts.empty() && win32ui::EqualsInsensitive(parts.front(), root_label))
    {
        parts.erase(parts.begin());
    }
    if (!parts.empty() && win32ui::EqualsInsensitive(parts.front(), L"Computer"))
    {
        parts.erase(parts.begin());
    }

    if (session_->mode == RegistryMode::kRemote && !session_->remote_machine.empty())
    {
        std::wstring machine = StripMachinePrefix(session_->remote_machine);
        if (!machine.empty() && !parts.empty() && win32ui::EqualsInsensitive(parts.front(), machine))
        {
            parts.erase(parts.begin());
        }
    }
    if (session_->mode == RegistryMode::kOffline && parts.size() >= 2)
    {
        const auto& root_name = session_->offline_root_name;
        const auto matches_label = [&](const RegistryRootEntry& root) {
            return win32ui::EqualsInsensitive(root.display_name, parts[1]);
        };
        if (!root_name.empty() && win32ui::EqualsInsensitive(parts[0], root_name) &&
            std::ranges::any_of(session_->roots, matches_label))
        {
            parts.erase(parts.begin());
        }
    }

    if (!parts.empty())
    {
        if (!win32ui::EqualsInsensitive(parts.front(), kRootKeysGroupLabel) &&
            !win32ui::EqualsInsensitive(parts.front(), kRealGroupLabel))
        {
            if (win32ui::EqualsInsensitive(parts.front(), L"REGISTRY"))
            {
                parts.insert(parts.begin(), kRealGroupLabel);
            }
            else
            {
                parts.insert(parts.begin(), kRootKeysGroupLabel);
            }
        }
    }
    return parts;
}

std::wstring MainWindow::Impl::TreeRootLabel() const
{
    if (session_->mode == RegistryMode::kRemote && !session_->remote_machine.empty())
    {
        return StripMachinePrefix(session_->remote_machine);
    }
    const std::wstring& name = win32ui::ComputerName();
    return name.empty() ? std::wstring(L"Computer") : name;
}

int MainWindow::Impl::TreeRootIcon() const
{
    return kLocalRegistryIconIndex + static_cast<int>(session_->mode);
}

void MainWindow::Impl::SelectDefaultTreeItem()
{
    if (!browse_.tree().hwnd())
    {
        return;
    }
    HTREEITEM root = TreeView_GetRoot(browse_.tree().hwnd());
    if (!root)
    {
        return;
    }
    if (HTREEITEM standard_group = win32ui::FindTreeChild(browse_.tree().hwnd(), root, kRootKeysGroupLabel))
    {
        TreeView_SelectItem(browse_.tree().hwnd(), standard_group);
        return;
    }
    HTREEITEM group = TreeView_GetChild(browse_.tree().hwnd(), root);
    while (group)
    {
        RegistryNode* node = browse_.tree().NodeFromItem(group);
        if (node)
        {
            TreeView_SelectItem(browse_.tree().hwnd(), group);
            return;
        }
        HTREEITEM child = TreeView_GetChild(browse_.tree().hwnd(), group);
        if (child)
        {
            TreeView_SelectItem(browse_.tree().hwnd(), child);
            return;
        }
        group = TreeView_GetNextSibling(browse_.tree().hwnd(), group);
    }
}

void MainWindow::Impl::CaptureRegistryTabState(int index, bool tree_state)
{
    if (!tree_state)
    {
        pending_value_.reset();
    }
    if (index < 0 || static_cast<size_t>(index) >= tabs_.size())
    {
        return;
    }
    TabEntry& entry = tabs_[static_cast<size_t>(index)];
    if (entry.kind == TabEntry::Kind::kSearch || !entry.tree || entry.tree->roots().empty())
    {
        return;
    }
    CaptureTreeState(*entry.tree, &entry.selected_path, tree_state ? &entry.expanded_paths : nullptr);
    if (entry.tree != &browse_.tree())
    {
        return;
    }
    if (!tree_state)
    {
        entry.value_filter = win32ui::WindowText(browse_.filter());
    }
    if (value_list_loading_ && win32ui::EqualsInsensitive(entry.selected_path, pending_value_selection_key_))
    {
        return;
    }
    entry.selected_values.clear();
    entry.selected_link = false;
    entry.value_top_index = 0;
    HWND list = browse_.values().hwnd();
    if (!list)
    {
        return;
    }
    entry.value_top_index = ListView_GetTopIndex(list);
    for (const int item : win32ui::SelectedListItems(list))
    {
        const ListRow* row = browse_.values().RowAt(item);
        if (row && row->kind == rowkind::kValue)
        {
            entry.selected_values.push_back(row->extra);
            entry.selected_link |= row->simulated;
        }
    }
}

void MainWindow::Impl::ResetRegistryTreeState()
{
    if (!browse_.tree().hwnd())
    {
        return;
    }
    HTREEITEM root = TreeView_GetRoot(browse_.tree().hwnd());
    if (!root)
    {
        return;
    }

    SuspendTreeRedraw();
    std::function<void(HTREEITEM)> collapse = [&](HTREEITEM item) {
        while (item)
        {
            HTREEITEM child = TreeView_GetChild(browse_.tree().hwnd(), item);
            if (child)
            {
                collapse(child);
            }
            // groups stay expanded from PopulateRoots, tab state stores key paths only
            if (browse_.tree().NodeFromItem(item))
            {
                TreeView_Expand(browse_.tree().hwnd(), item, TVE_COLLAPSE);
            }
            item = TreeView_GetNextSibling(browse_.tree().hwnd(), item);
        }
    };
    HTREEITEM child = TreeView_GetChild(browse_.tree().hwnd(), root);
    if (child)
    {
        collapse(child);
    }
    TreeView_SelectItem(browse_.tree().hwnd(), root);
}

void MainWindow::Impl::FlushTreeRedraw()
{
    if (tree_redraw_pending_)
    {
        tree_redraw_pending_ = false;
        browse_.tree().ResumeRedraw();
    }
}

void MainWindow::Impl::SuspendTreeRedraw()
{
    if (!tree_redraw_pending_ && PostMessageW(hwnd_, frame::message_id::kTreeRedraw, 0, 0))
    {
        tree_redraw_pending_ = true;
        browse_.tree().SuspendRedraw();
    }
}

std::wstring MainWindow::Impl::OfflineTreePrefix(const RegistrySession& session)
{
    return session.roots.size() == 1 ? session.roots.front().path_name : session.offline_root_name;
}

void MainWindow::Impl::RestoreRegistryTabState(int index)
{
    if (index < 0 || static_cast<size_t>(index) >= tabs_.size() || !browse_.tree().hwnd())
    {
        return;
    }
    TabEntry& entry = tabs_[static_cast<size_t>(index)];
    if (entry.kind == TabEntry::Kind::kSearch)
    {
        return;
    }
    if (entry.registry_mode == RegistryMode::kOffline && session_->mode == RegistryMode::kOffline && !session_->roots.empty())
    {
        const std::wstring prefix = OfflineTreePrefix(*session_);
        auto rebase = [&prefix](std::wstring& path) {
            if (path.starts_with(L'\\'))
            {
                path = path.size() == 1 ? prefix : prefix + path;
            }
        };
        rebase(entry.selected_path);
        std::for_each(entry.expanded_paths.begin(), entry.expanded_paths.end(), rebase);
    }
    ResetRegistryTreeState();
    if (entry.expanded_paths.empty() && entry.selected_path.empty())
    {
        SelectDefaultTreeItem();
        return;
    }
    ExpandTreePaths(entry.expanded_paths);
    if (entry.pending_history_target && !session_->reg_file_data.empty())
    {
        entry.pending_history_target = false;
        std::wstring nearest;
        FindNearestExistingPath(entry.selected_path, &nearest);
        if (nearest != entry.selected_path)
        {
            entry.selected_path = std::move(nearest);
            entry.selected_values.clear();
            entry.selected_link = false;
        }
    }
    if (!entry.selected_path.empty() && SelectTreePath(entry.selected_path))
    {
        RestoreValueSelection(entry);
        return;
    }
    SelectDefaultTreeItem();
}

void MainWindow::Impl::RestoreValueSelection(const TabEntry& entry)
{
    pending_value_selection_ = entry.selected_values;
    pending_link_selection_ = entry.selected_link;
    pending_value_top_index_ = entry.value_top_index;
    pending_value_selection_key_ =
        pending_value_selection_.empty() && pending_value_top_index_ == 0 ? std::wstring() : entry.selected_path;
}

bool MainWindow::Impl::ActivateTabTree(int index)
{
    TabEntry& entry = tabs_[static_cast<size_t>(index)];
    const bool fresh = !entry.tree;
    if (fresh)
    {
        // startup tree and cleared closed tab trees belong to no tab
        RegistryTree* shown = &browse_.tree();
        const auto owner = std::find_if(tabs_.begin(), tabs_.end(), [shown](const TabEntry& tab) { return tab.tree == shown; });
        entry.tree = owner == tabs_.end() ? shown : browse_.AddTree();
        if (!entry.tree)
        {
            // sharing a tree would mix keys from different tabs
            SelectTabIndex(static_cast<int>(owner - tabs_.begin()));
            return false;
        }
        if (owner != tabs_.end())
        {
            ConfigureTree(*entry.tree);
        }
        entry.id = ++next_tab_id_;
        entry.tree->synced_revision = RegistryStore::KeyRevision();
    }
    RegistryTree& previous = browse_.tree();
    if (entry.tree == &previous)
    {
        return fresh;
    }
    FlushTreeRedraw();
    RECT rect = {};
    win32ui::ChildRect(hwnd_, previous.hwnd(), &rect);
    const bool focused = GetFocus() == previous.hwnd();
    pending_value_list_name_.clear();
    browse_.values().Clear();
    ResetHiveListCache();
    browse_.SetActiveTree(entry.tree);
    SetWindowPos(entry.tree->hwnd(), nullptr, rect.left, rect.top, rect.right - rect.left, rect.bottom - rect.top, SWP_NOZORDER | SWP_NOACTIVATE);
    // use style bit, IsWindowVisible is false before the main window is shown
    ShowWindow(entry.tree->hwnd(), (GetWindowLongPtrW(previous.hwnd(), GWL_STYLE) & WS_VISIBLE) ? SW_SHOW : SW_HIDE);
    ShowWindow(previous.hwnd(), SW_HIDE);
    if (focused)
    {
        SetFocus(entry.tree->hwnd());
    }
    ResetNavigationState();
    return fresh;
}

void MainWindow::Impl::ResumeTabTree(int index)
{
    const TabEntry& entry = tabs_[static_cast<size_t>(index)];
    if (entry.session)
    {
        session_ = entry.session;
    }
    const auto same_root = [](const RegistryRootEntry& left, const RegistryRootEntry& right) {
        return left.root == right.root && left.view == right.view && left.display_name == right.display_name;
    };
    if (entry.session && !std::equal(browse_.roots().begin(), browse_.roots().end(), session_->roots.begin(), session_->roots.end(), same_root))
    {
        ReapplyRoots();
    }
    else if (browse_.tree().synced_revision != RegistryStore::KeyRevision())
    {
        RefreshWholeTree();
    }
    RestoreValueSelection(entry);
    ApplyTreeSelectionEffects(browse_.current_node(), entry.value_filter.c_str());
    RefreshRegistryTabLabels();
    UpdateToolbarStates();
}

std::wstring MainWindow::Impl::LocalRegistryTabLabel(int index) const
{
    if (index < 0 || static_cast<size_t>(index) >= tabs_.size())
    {
        return util::Tr(L"Local Registry");
    }
    const REGSAM view = tabs_[static_cast<size_t>(index)].registry_view;
    std::wstring base = view ? util::Tr(L"Local Registry (32-bit)") : util::Tr(L"Local Registry");
    const auto earlier = std::count_if(tabs_.begin(), tabs_.begin() + index, [view](const TabEntry& entry) {
        return entry.kind == TabEntry::Kind::kRegistry && entry.registry_mode == RegistryMode::kLocal && entry.registry_view == view;
    });
    if (earlier == 0)
    {
        return base;
    }
    return base + L" (" + std::to_wstring(earlier + 1) + L")";
}

void MainWindow::Impl::RefreshRegistryTabLabels()
{
    if (!tab_)
    {
        return;
    }
    for (size_t i = 0; i < tabs_.size(); ++i)
    {
        const TabEntry& entry = tabs_[i];
        if (entry.kind != TabEntry::Kind::kRegistry)
        {
            continue;
        }
        std::wstring label;
        if (entry.registry_mode == RegistryMode::kLocal)
        {
            label = LocalRegistryTabLabel(static_cast<int>(i));
        }
        else
        {
            continue;
        }
        TCITEMW item = {};
        item.mask = TCIF_TEXT;
        item.pszText = const_cast<wchar_t*>(label.c_str());
        TabCtrl_SetItem(tab_, static_cast<int>(i), &item);
    }
    UpdateTabWidth();
    InvalidateRect(tab_, nullptr, FALSE);
}

void MainWindow::Impl::AppendRealRegistryRoot(std::vector<RegistryRootEntry>* roots)
{
    if (!roots)
    {
        return;
    }
    if (!registry_root_.get())
    {
        registry_root_ = util::OpenNativeRegistryKey(L"\\REGISTRY", KEY_READ);
    }
    if (!registry_root_.get())
    {
        return;
    }
    RegistryRootEntry entry;
    entry.root = registry_root_.get();
    entry.display_name = L"REGISTRY";
    entry.path_name = L"REGISTRY";
    entry.group = RegistryRootGroup::kReal;
    roots->push_back(std::move(entry));
}

std::vector<RegistryRootEntry> MainWindow::Impl::LocalRoots(REGSAM view)
{
    std::vector<RegistryRootEntry> roots = RegistryStore::DefaultRoots(settings_.show_extra_hives);
    for (RegistryRootEntry& root : roots)
    {
        root.view = view;
    }
    if (!view && !settings_.simple_mode)
    {
        AppendRealRegistryRoot(&roots);
    }
    return roots;
}

void MainWindow::Impl::ReloadLocalRoots()
{
    local_session_->roots = LocalRoots(local_session_->view);
    for (const TabEntry& entry : tabs_)
    {
        if (entry.kind == TabEntry::Kind::kRegistry && entry.session && entry.session->mode == RegistryMode::kLocal)
        {
            entry.session->roots = LocalRoots(entry.session->view);
        }
    }
    RegistryStore::NoteKeyChange();
    const int index = tab_ ? TabCtrl_GetCurSel(tab_) : -1;
    if (session_->mode == RegistryMode::kLocal && (index < 0 || (static_cast<size_t>(index) < tabs_.size() && tabs_[static_cast<size_t>(index)].kind == TabEntry::Kind::kRegistry)))
    {
        ReapplyRoots();
    }
}

void MainWindow::Impl::ReapplyRoots()
{
    std::wstring selected;
    std::vector<std::wstring> expanded;
    CaptureTreeState(browse_.tree(), &selected, &expanded);
    ApplyRegistryRoots(session_->roots);
    ExpandTreePaths(expanded);
    if (!selected.empty())
    {
        SelectTreePath(selected);
    }
    browse_.tree().synced_revision = RegistryStore::KeyRevision();
}

std::shared_ptr<MainWindow::Impl::RegistrySession> MainWindow::Impl::LocalViewSession(REGSAM view)
{
    auto session = std::make_shared<RegistrySession>();
    session->view = view;
    return session;
}

bool MainWindow::Impl::ActivateLocalView(REGSAM view, const RegistryTree** created)
{
    if (session_->mode == RegistryMode::kLocal && session_->view == view && IsTabKind(TabCtrl_GetCurSel(tab_), TabEntry::Kind::kRegistry))
    {
        return true;
    }
    const auto found = std::ranges::find_if(tabs_, [view](const TabEntry& entry) {
        return entry.kind == TabEntry::Kind::kRegistry && entry.registry_mode == RegistryMode::kLocal && entry.registry_view == view;
    });
    if (found == tabs_.end())
    {
        return OpenLocalRegistryTab(view, created);
    }
    return ActivateTabIndex(static_cast<int>(found - tabs_.begin()));
}

void MainWindow::Impl::GoToOtherView()
{
    const RegistryNode* node = browse_.current_node();
    if (!node || session_->mode != RegistryMode::kLocal || !win32::HasAlternateView())
    {
        return;
    }
    const std::wstring path = registry_path::Build(*node);
    if (!ActivateLocalView(session_->view ? 0 : win32::kAlternateRegistryView))
    {
        return;
    }
    BeginJumpUiBatch();
    if (SelectTreePath(path))
    {
        ApplyTreeSelectionEffects(browse_.current_node());
    }
    EndJumpUiBatch();
}

std::wstring MainWindow::Impl::VirtualStoreTarget() const
{
    const RegistryNode* node = browse_.current_node();
    KeyDetails details;
    if (!node || session_->mode != RegistryMode::kLocal || !RegistryStore::QueryKeyDetails(*node, &details))
    {
        return {};
    }
    const std::wstring store = registry_path::VirtualStorePath(details.native.native_name);
    RegistryNode store_node;
    KeyInfo info;
    return !store.empty() && registry_path::ParseRoot(store, &store_node) && RegistryStore::QueryKeyInfo(store_node, &info) ? store : std::wstring();
}

std::wstring MainWindow::Impl::GlobalKeyTarget() const
{
    const RegistryNode* node = browse_.current_node();
    if (!node || session_->mode != RegistryMode::kLocal)
    {
        return {};
    }
    const std::wstring global = registry_path::GlobalKeyPath(registry_path::Build(*node));
    RegistryNode global_node;
    KeyInfo info;
    return !global.empty() && registry_path::ParseRoot(global, &global_node) && RegistryStore::QueryKeyInfo(global_node, &info) ? global : std::wstring();
}

bool MainWindow::Impl::SwitchToLocalRegistry()
{
    RegistrySession* current = CurrentTabSession();
    if (current && !ConfirmOfflineChanges(*current, util::Tr(L"The offline registry has unsaved changes.\n"
                                                             L"Save before switching?")))
    {
        return false;
    }
    if (current)
    {
        OfferRemoteServiceRestore(*current);
    }
    UpdateRegistryTabEntry(RegistryMode::kLocal, L"", L"");
    ShowSession(local_session_);
    return true;
}

bool MainWindow::Impl::SwitchToRemoteRegistry()
{
    std::wstring machine;
    const DWORD picked = win32ui::ChooseComputer(hwnd_, &machine);
    if (picked == ERROR_CANCELLED)
    {
        return false;
    }
    if (picked != ERROR_SUCCESS)
    {
        machine = session_->remote_machine;
        if (win32ui::PromptText(hwnd_, {.title = util::Tr(L"Connect to Remote Registry"), .label = util::Tr(L"Computer name (e.g. \\\\MACHINE):")}, &machine) != 0)
        {
            return false;
        }
    }
    return ConnectRemoteRegistry(machine, true);
}

bool MainWindow::Impl::ConnectRemoteRegistry(const std::wstring& name, bool open_new_tab)
{
    const std::wstring machine = NormalizeMachineName(name);
    if (machine.empty())
    {
        ui::ShowError(hwnd_, util::Tr(L"Computer name is required."));
        return false;
    }
    const int index = open_new_tab ? -1 : TabCtrl_GetCurSel(tab_);
    const auto* tree = &browse_.tree();
    auto session = std::make_shared<RegistrySession>();
    session->mode = RegistryMode::kRemote;
    session->remote_machine = machine;
    LONG result = RegConnectRegistryW(machine.c_str(), HKEY_LOCAL_MACHINE, session->remote_hklm.put());
    if (result != ERROR_SUCCESS && OfferRemoteServiceStart(machine, session.get()))
    {
        result = RegConnectRegistryW(machine.c_str(), HKEY_LOCAL_MACHINE, session->remote_hklm.put());
    }
    if (result != ERROR_SUCCESS)
    {
        ui::ShowError(hwnd_, win32ui::FormatWin32Error(result));
        OfferRemoteServiceRestore(*session);
        return false;
    }
    const LONG hku_result = RegConnectRegistryW(machine.c_str(), HKEY_USERS, session->remote_hku.put());
    const auto current = !open_new_tab && IsSelectedRegistryTab(index, tree) ? tabs_[static_cast<size_t>(index)].session : nullptr;
    if (current)
    {
        if (!ConfirmOfflineChanges(*current, util::Tr(L"The offline registry has unsaved changes.\n"
                                                      L"Save before switching?")))
        {
            OfferRemoteServiceRestore(*session);
            return false;
        }
        OfferRemoteServiceRestore(*current, true, session.get());
    }
    if (!open_new_tab && !IsSelectedRegistryTab(index, tree))
    {
        OfferRemoteServiceRestore(*session);
        return false;
    }
    const std::wstring prefix = machine + L"\\";
    session->roots.push_back({session->remote_hklm.get(), L"HKEY_LOCAL_MACHINE", prefix + L"HKEY_LOCAL_MACHINE"});
    if (session->remote_hku)
    {
        session->roots.push_back({session->remote_hku.get(), L"HKEY_USERS", prefix + L"HKEY_USERS"});
    }
    if (tab_ && open_new_tab && AddRegistryTab(RegistryMode::kRemote, util::Tr(L"Remote Registry")) < 0)
    {
        OfferRemoteServiceRestore(*session);
        return false;
    }
    const auto pending = std::ranges::find_if(pending_remote_services_, [&](const auto& service) {
        return win32ui::EqualsInsensitive(service.first, machine);
    });
    if (pending != pending_remote_services_.end())
    {
        session->remote_service_start_type = pending->second;
        pending_remote_services_.erase(pending);
    }
    UpdateRegistryTabEntry(RegistryMode::kRemote, L"", machine);
    UpdateTabText(util::Tr(L"Remote Registry") + std::wstring(L" (") + StripMachinePrefix(machine) + L")");
    ShowSession(session);
    if (open_new_tab)
    {
        ApplyViewVisibility();
    }
    if (hku_result != ERROR_SUCCESS)
    {
        ui::ShowError(hwnd_, util::TrError(L"Connected to HKEY_LOCAL_MACHINE, but HKEY_USERS was unavailable.", hku_result));
        return open_new_tab || IsSelectedRegistryTab(index, tree);
    }
    return true;
}

bool MainWindow::Impl::OfferRemoteServiceStart(const std::wstring& machine, RegistrySession* session)
{
    util::ServiceState service;
    if (util::QueryRemoteRegistryService(machine, &service) != ERROR_SUCCESS || service.state != SERVICE_STOPPED)
    {
        return false;
    }
    const bool disabled = service.start_type == SERVICE_DISABLED;
    const wchar_t* message = disabled ? util::Tr(L"The Remote Registry service on this computer is disabled. Set it to start manually and start it?")
                                      : util::Tr(L"The Remote Registry service on this computer is stopped. Start it?");
    if (ui::PromptKeyChoice(hwnd_, message, machine, util::Tr(L"Remote Registry"), util::Tr(L"Start"), L"", util::Tr(L"Cancel")) != IDYES)
    {
        return false;
    }
    HCURSOR previous = SetCursor(LoadCursorW(nullptr, IDC_WAIT));
    const LONG started = util::StartRemoteRegistryService(machine, disabled);
    SetCursor(previous);
    if (started != ERROR_SUCCESS)
    {
        ui::ShowError(hwnd_, util::TrError(L"The Remote Registry service couldn't be started.", started));
        return false;
    }
    session->remote_service_start_type = service.start_type;
    return true;
}

void MainWindow::Impl::OfferRemoteServiceRestore(RegistrySession& session, bool hand_over, RegistrySession* replacement)
{
    if (session.mode != RegistryMode::kRemote || !session.remote_service_start_type)
    {
        return;
    }
    const DWORD start_type = *session.remote_service_start_type;
    session.remote_service_start_type.reset();
    if (replacement && win32ui::EqualsInsensitive(replacement->remote_machine, session.remote_machine))
    {
        replacement->remote_service_start_type = start_type;
        return;
    }
    for (TabEntry& entry : tabs_)
    {
        if (hand_over && entry.session && entry.session.get() != &session && entry.session->mode == RegistryMode::kRemote &&
            win32ui::EqualsInsensitive(entry.session->remote_machine, session.remote_machine))
        {
            entry.session->remote_service_start_type = start_type;
            return;
        }
    }
    const wchar_t* message = start_type == SERVICE_DISABLED
                                 ? util::Tr(L"RegKit started the Remote Registry service on this computer. Stop it and disable it again?")
                                 : util::Tr(L"RegKit started the Remote Registry service on this computer. Stop it again?");
    if (ui::PromptKeyChoice(hwnd_, message, session.remote_machine, util::Tr(L"Remote Registry"), util::Tr(L"Stop"), L"", util::Tr(L"Keep Running")) != IDYES)
    {
        return;
    }
    const LONG stopped = util::StopRemoteRegistryService(session.remote_machine, start_type);
    if (stopped != ERROR_SUCCESS)
    {
        ui::ShowError(hwnd_, util::TrError(L"The Remote Registry service couldn't be stopped.", stopped));
    }
}

bool MainWindow::Impl::SwitchToOfflineRegistry()
{
    const int choice =
        ui::PromptChoice(hwnd_, util::Tr(L"Load the offline registry from a single hive file, or from a folder of hives?"), util::Tr(L"Offline Registry"), util::Tr(L"Hive File"), util::Tr(L"Folder"), util::Tr(L"Cancel"), {90, 70, 70}, 470);
    std::wstring hive_path;
    DWORD error = ERROR_SUCCESS;
    if (choice == IDYES)
    {
        error = win32ui::ChooseFileToOpen(hwnd_, {.filters = kOfflineHiveFilter}, &hive_path);
    }
    else if (choice == IDNO)
    {
        error = win32ui::ChooseFolder(hwnd_, &hive_path);
    }
    else
    {
        return false;
    }
    if (!ui::ReportUnlessCancelled(hwnd_, error))
    {
        return false;
    }
    return LoadOfflineRegistryFromPath(hive_path, true);
}

bool MainWindow::Impl::LoadOfflineRegistryFromPath(const std::wstring& path, bool open_new_tab)
{
    RegistrySession* current = CurrentTabSession();
    if (!open_new_tab && current && !ConfirmOfflineChanges(*current, util::Tr(L"The offline registry has unsaved changes.\n"
                                                                              L"Save before switching?")))
    {
        return false;
    }
    if (!open_new_tab && current)
    {
        OfferRemoteServiceRestore(*current);
    }

    std::wstring selection_path = win32ui::TrimTrailingSeparators(path);
    if (selection_path.empty())
    {
        return false;
    }

    bool is_dir = win32ui::IsDirectory(selection_path.c_str());
    std::vector<OfflineHiveCandidate> candidates;
    if (is_dir)
    {
        CollectOfflineHivesInFolder(selection_path, &candidates);
        if (candidates.empty())
        {
            ui::ShowError(hwnd_, util::Tr(L"The selected folder doesn't contain a registry hive file."));
            return false;
        }
    }
    else
    {
        std::wstring mount_name = win32ui::TrimWhitespace(win32ui::FileBaseName(selection_path));
        if (mount_name.empty())
        {
            mount_name = L"OfflineHive";
        }
        candidates.push_back({selection_path, mount_name});
    }

    auto session = std::make_shared<RegistrySession>();
    session->mode = RegistryMode::kOffline;
    session->offline_root_name = ResolveOfflineRootName(selection_path, is_dir, browse_.current_node());
    session->roots.reserve(candidates.size());
    session->offline_root_paths.reserve(candidates.size());

    std::wstring error;
    for (const auto& candidate : candidates)
    {
        RegistryRootEntry root{nullptr, candidate.label, session->offline_root_name + L"\\" + candidate.label};
        session->offline_root_paths.push_back(candidate.path);
        if (!RegistryStore::OpenOfflineHive(candidate.path, &root.root, &error))
        {
            if (!error.empty())
            {
                ui::ShowError(hwnd_, error);
            }
            return false;
        }
        session->roots.push_back(std::move(root));
        RegistryStore::AddOfflineRoot(session->roots.back().root);
    }

    if (tab_ && open_new_tab && AddRegistryTab(RegistryMode::kOffline, util::Tr(L"Offline Registry")) < 0)
    {
        return false;
    }

    std::wstring tab_text = util::Tr(L"Offline Registry");
    tab_text += L" (" + OfflineTreePrefix(*session) + L")";
    UpdateTabText(tab_text);
    UpdateRegistryTabEntry(RegistryMode::kOffline, selection_path, L"");
    ShowSession(session);
    if (open_new_tab)
    {
        ApplyViewVisibility();
    }
    HistoryEntry history;
    history.action = L"Load offline registry";
    history.new_data = selection_path;
    AppendHistoryEntry(std::move(history));
    return true;
}

bool MainWindow::Impl::SaveOfflineRegistry(RegistrySession& session, bool choose_path)
{
    if (session.mode != RegistryMode::kOffline || session.roots.empty())
    {
        ui::ShowError(hwnd_, util::Tr(L"No offline registry is loaded."));
        return false;
    }
    if (session.roots.size() > 1)
    {
        for (size_t i = 0; i < session.roots.size(); ++i)
        {
            const std::wstring& path = session.offline_root_paths[i];
            if (path.empty())
            {
                ui::ShowError(hwnd_, util::Tr(L"Failed to resolve offline hive path for saving."));
                return false;
            }
            std::wstring error;
            if (!SaveHiveAtomically(session.roots[i].root, path, &error))
            {
                ui::ShowError(hwnd_, error.empty() ? util::Tr(L"Failed to save offline hive.") : error);
                return false;
            }
        }
        session.offline_dirty = false;
        HistoryEntry history;
        history.action = L"Save offline registry";
        history.new_data = std::to_wstring(session.roots.size()) + L" hives";
        AppendHistoryEntry(std::move(history));
        return true;
    }
    std::wstring path = session.offline_root_paths.front();
    if ((choose_path || path.empty()) &&
        !ui::ReportUnlessCancelled(hwnd_, win32::ChooseFileToSave(hwnd_, ui::kHiveFileFilter, path, &path)))
    {
        return false;
    }

    std::wstring error;
    if (!SaveHiveAtomically(session.roots.front().root, path, &error))
    {
        ui::ShowError(hwnd_, error.empty() ? util::Tr(L"Failed to save offline hive.") : error);
        return false;
    }
    session.offline_root_paths.front() = path;
    for (TabEntry& tab : tabs_)
    {
        if (tab.session.get() == &session)
        {
            tab.offline_path = path;
        }
    }
    session.offline_dirty = false;
    HistoryEntry history;
    history.action = L"Save offline registry";
    history.new_data = path;
    AppendHistoryEntry(std::move(history));
    return true;
}

void MainWindow::Impl::NavigateToAddress()
{
    std::wstring path;
    std::wstring value_name;
    bool value_missing = false;
    if (ResolveJumpTarget(win32ui::WindowText(browse_.address()), &path, &value_name, &value_missing))
    {
        if (!SelectTreePath(path))
        {
            return;
        }
        UpdateAddressBar(browse_.current_node());
        if (value_name.empty())
        {
            return;
        }
        if (value_missing)
        {
            PromptMissingValue(value_name);
        }
        else
        {
            SelectValueWhenReady(value_name);
        }
        return;
    }
    if (!path.empty())
    {
        PromptMissingPath(path);
    }
}

void MainWindow::Impl::PromptMissingValue(const std::wstring& value_name)
{
    ui::PromptKeyChoice(hwnd_, util::Tr(L"The key was opened, but it doesn't contain this value:"), registry_path::DisplayName(value_name), util::Tr(L"Value Not Found"), util::Tr(L"OK"), L"", L"");
}

void MainWindow::Impl::PromptMissingPath(const std::wstring& path)
{
    std::wstring nearest;
    if (!FindNearestExistingPath(path, &nearest) || nearest.empty())
    {
        ui::ShowWarning(hwnd_, util::TrDetail(L"Registry path not found.", path));
        return;
    }
    std::wstring message = util::Tr(L"The registry key doesn't exist:");
    if (settings_.read_only)
    {
        message += L"\n";
        message += util::Tr(L"Read only mode is enabled.");
    }
    const RegistrySession* session = session_.get();
    const RegistryTree* tree = &browse_.tree();
    const int result = settings_.read_only
                           ? ui::PromptKeyChoice(hwnd_, message, path, util::Tr(L"Registry Path Not Found"), util::Tr(L"Go to Nearest Key"), L"", util::Tr(L"Cancel"), {150, 70, 70})
                           : ui::PromptKeyChoice(hwnd_, message, path, util::Tr(L"Registry Path Not Found"), util::Tr(L"Go to Nearest Key"), util::Tr(L"Create Key"), util::Tr(L"Cancel"), {150, 100, 70});
    if ((result != IDYES && result != IDNO) || !EnsureSameTarget(session, tree, nullptr))
    {
        return;
    }
    if (result == IDYES)
    {
        SelectTreePath(nearest);
        return;
    }
    RegistryNode node;
    const LONG status = ResolvePathToNode(path, &node) ? CreateRegistryPath(node) : ERROR_INVALID_PARAMETER;
    if (status != ERROR_SUCCESS)
    {
        ui::ShowError(hwnd_, util::TrError(L"Failed to create registry key.", status));
        return;
    }
    RefreshTreeItem(FindTreeItem(nearest));
    SelectTreePath(path);
}

void MainWindow::Impl::ApplyQueuedExternalJump()
{
    if (queued_external_jump_target_.empty())
    {
        return;
    }
    std::wstring target = std::move(queued_external_jump_target_);
    queued_external_jump_target_.clear();
    if (!NavigateToExternalJump(target))
    {
        ui::ShowWarning(hwnd_, util::TrDetail(L"Registry path not found.", target));
    }
}

bool MainWindow::Impl::ResolveJumpTarget(const std::wstring& target, std::wstring* key_path, std::wstring* value_name, bool* value_missing) const
{
    return registry_path::ResolveJumpTarget(
        target,
        [this](const std::wstring& path) {
            auto normalized = NormalizeRegistryPath(path);
            if (session_->mode == RegistryMode::kRemote && !normalized.empty())
            {
                normalized = registry_path::JoinSubkey(session_->remote_machine, normalized);
            }
            return normalized;
        },
        [this](const std::wstring& path, RegistryNode* node) { return KeyPathExists(path, node); },
        key_path,
        value_name,
        value_missing
    );
}

bool MainWindow::Impl::ActivateLocalRegistryTab()
{
    if (!IsLocalRegistryTabIndex(TabCtrl_GetCurSel(tab_)))
    {
        const int local_tab = FindLocalRegistryTabIndex();
        if (local_tab < 0)
        {
            if (!OpenLocalRegistryTab())
            {
                return false;
            }
        }
        else
        {
            SelectTabIndex(local_tab);
            ApplyTabSelection(local_tab);
            if (TabCtrl_GetCurSel(tab_) != local_tab)
            {
                return false;
            }
        }
    }
    return session_ == local_session_ || SwitchToLocalRegistry();
}

void MainWindow::Impl::QueueCompatJump(const RegistryNode& node)
{
    pending_compat_jump_ = registry_path::Build(node);
    SetTimer(hwnd_, kCompatJumpTimerId, kCompatJumpDelayMs, nullptr);
}

void MainWindow::Impl::FlushExternalNavigation()
{
    if (flushing_external_navigation_ || updating_value_list_)
    {
        return;
    }
    flushing_external_navigation_ = true;
    if (!pending_compat_jump_.empty())
    {
        KillTimer(hwnd_, kCompatJumpTimerId);
        const std::wstring target = std::move(pending_compat_jump_);
        pending_compat_jump_.clear();
        NavigateToExternalJump(target);
    }
    const ULONGLONG deadline = GetTickCount64() + 2000;
    MSG message = {};
    while (value_list_loading_ && GetTickCount64() < deadline)
    {
        if (PeekMessageW(&message, hwnd_, frame::message_id::kValueListReady, frame::message_id::kValueListReady, PM_REMOVE))
        {
            HandleValueWorkerMessage(message.message, message.wParam, message.lParam);
        }
        else
        {
            MsgWaitForMultipleObjects(0, nullptr, FALSE, 10, QS_POSTMESSAGE);
        }
    }
    flushing_external_navigation_ = false;
}

bool MainWindow::Impl::NavigateToExternalJump(const std::wstring& target)
{
    if (!ActivateLocalRegistryTab())
    {
        return false;
    }
    std::wstring key_path;
    std::wstring value_name;
    bool value_missing = false;
    if (!ResolveJumpTarget(target, &key_path, &value_name, &value_missing))
    {
        if (!key_path.empty())
        {
            PromptMissingPath(key_path);
        }
        return !key_path.empty();
    }
    if (!NavigateToResolvedExternalJump(key_path, value_missing ? std::wstring() : value_name))
    {
        return false;
    }
    if (value_missing)
    {
        PromptMissingValue(value_name);
    }
    return true;
}

bool MainWindow::Impl::SearchResultOpensInNewTab()
{
    const SearchTab* tab = ShownSearchTab();
    return tab && tab->open_in_new_tab;
}

bool MainWindow::Impl::NavigateToResolvedExternalJump(const std::wstring& key_path, const std::wstring& value_name)
{
    if (key_path.empty() || !ActivateLocalRegistryTab())
    {
        return false;
    }

    ApplyViewVisibility();
    UpdateStatus();

    BeginJumpUiBatch();
    if (!SelectTreePath(key_path))
    {
        EndJumpUiBatch();
        return false;
    }
    ApplyTreeSelectionEffects(browse_.current_node());
    EndJumpUiBatch();

    pending_value_.reset();
    if (!value_name.empty())
    {
        if (!browse_.SelectValue(value_name) && browse_.current_node() && !value_list_loading_)
        {
            UpdateValueListForNode(browse_.current_node());
        }
        if (value_list_loading_)
        {
            pending_value_ = PendingValue{value_name};
        }
    }
    return true;
}

} // namespace regkit
