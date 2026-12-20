// Copyright (C) 2026 nohuto
// SPDX-License-Identifier: AGPL-3.0-or-later

#include "frame/window_impl.h"

#include "frame/detail/file_detail.h"
#include "frame/search/compare_dialog.h"
#include "frame/window/message_ids.h"
#include "registry/registry_path.h"
#include "ui/feedback.h"
#include "win32/process_rights.h"
#include "win32/translation.h"

#include <win32ui/system/error_text.h>
#include <win32ui/system/paths.h>
#include <win32ui/system/strings.h>
#include <win32ui/system/worker.h>

#include <algorithm>
#include <array>
#include <utility>

namespace regkit
{
using namespace command_detail;

namespace
{

struct ComparePayload : win32ui::PostedPayload
{
    uint64_t generation = 0;
    std::wstring error;
    std::vector<search::compare::Row> rows;
    search::compare::RowFilter filter = search::compare::RowFilter::kDifferences;
    std::vector<search::Source> sources;
    std::wstring unreadable;
};

bool ResolveRemoteNode(const std::wstring& machine, const std::wstring& base, win32ui::UniqueHKey* key, RegistryNode* node, std::wstring* error)
{
    const size_t slash = base.find(L'\\');
    const std::wstring root_name = base.substr(0, slash);
    HKEY root = registry_path::RootFromName(root_name);
    if (root == HKEY_LOCAL_MACHINE || root == HKEY_USERS)
    {
        const LONG status = RegConnectRegistryW(machine.c_str(), root, key->put());
        if (status != ERROR_SUCCESS)
        {
            *error = win32ui::FormatWin32Error(status);
            return false;
        }
        node->root = key->get();
        node->root_name = machine + L"\\" + root_name;
        node->subkey = slash == std::wstring::npos ? std::wstring() : base.substr(slash + 1);
        return true;
    }
    *error = util::TrDetail(L"Network registry path not found.", base);
    return false;
}

} // namespace

void MainWindow::Impl::StartCompareRegistries()
{
    const auto session = session_;
    const auto roots = browse_.roots();
    const auto contexts = RegistryPathContexts();
    const auto sid = util::GetCurrentUserSidString();
    search::Source shown{search::Source::Kind::kLocal, {}, session->view};
    for (const auto& entry : tabs_)
    {
        if (entry.session == session && entry.kind != TabEntry::Kind::kSearch)
        {
            shown = TabSource(entry);
            break;
        }
    }
    const std::wstring path = browse_.current_node() ? registry_path::Build(*browse_.current_node()) : L"HKEY_LOCAL_MACHINE";
    const std::wstring selected_subkey = browse_.current_node() ? browse_.current_node()->subkey : L"";
    CompareDialogDefaults defaults;
    defaults.left.key_path = path;
    defaults.right.key_path = path;
    workspace::DialogState state = LoadDialogState();
    workspace::DialogFields last(&state, false);
    CompareDialogFields(last, &defaults);
    for (CompareDialogSelection* side : {&defaults.left, &defaults.right})
    {
        if (side->type == CompareSourceType::kRegistry)
        {
            side->key_path = path;
        }
    }

    CompareDialogDefaults selection;
    if (!ShowCompareDialog(hwnd_, defaults, &selection))
    {
        return;
    }
    const auto before = state;
    workspace::DialogFields store(&state, true);
    CompareDialogFields(store, &selection);
    ui::ReportSaveFailure(hwnd_, workspace::DialogStatePath(), workspace::SaveDialogState(state, before));

    struct Side
    {
        CompareDialogSelection source;
        std::wstring base;
        RegistryNode node;
    };

    std::array<Side, 2> sides = {Side{selection.left}, Side{selection.right}};
    for (Side& side : sides)
    {
        if (side.source.type == CompareSourceType::kOfflineHive)
        {
            side.base = side.source.key_path;
            continue;
        }
        side.base = side.source.type == CompareSourceType::kNetwork
                        ? NormalizeRegistryPath(side.source.key_path, sid, {window_detail::StripMachinePrefix(side.source.file_path)})
                        : NormalizeRegistryPath(side.source.key_path, sid, contexts);
        if (side.base.empty())
        {
            ui::ShowError(hwnd_, util::Tr(L"Invalid registry path."));
            return;
        }
        if (side.source.type != CompareSourceType::kRegistry)
        {
            continue;
        }
        if (session->mode == RegistryMode::kRemote)
        {
            side.base = registry_path::JoinSubkey(session->remote_machine, side.base);
        }
        if (session_ != session || !std::ranges::equal(roots, browse_.roots(), [](const auto& a, const auto& b) {
                return a.root == b.root && a.view == b.view && a.path_name == b.path_name;
            }) ||
            !ResolvePathInRoots(roots, side.base, &side.node))
        {
            ui::ShowError(hwnd_, util::TrDetail(L"Registry path not found.", side.base));
            return;
        }
        if (side.base == path)
        {
            side.node.subkey = selected_subkey;
        }
    }
    auto hold = std::make_shared<SourceHold>();
    hold->sessions.push_back(session);
    for (Side& side : sides)
    {
        if (side.source.type == CompareSourceType::kRegistry)
        {
            side.node.root = hold->Hold(side.node.root);
        }
    }

    auto source_ref = [&](const CompareDialogSelection& sel) {
        switch (sel.type)
        {
        case CompareSourceType::kRegFile:
            return search::Source{search::Source::Kind::kRegFile, sel.file_path};
        case CompareSourceType::kOfflineHive:
            return search::Source{search::Source::Kind::kOffline, sel.file_path};
        case CompareSourceType::kNetwork:
            return search::Source{search::Source::Kind::kRemote, sel.file_path};
        default:
            break;
        }
        return shown;
    };
    std::vector<search::Source> sources = {source_ref(selection.left), source_ref(selection.right)};

    const uint64_t started = compare_session_.Start(
        L"CompareThread",
        [hwnd = hwnd_, sides, hold, filter = selection.filter, sources = std::move(sources), sid, contexts](
            uint64_t generation,
            std::atomic_bool& cancel
        ) mutable {
            auto build_snapshot = [&](const Side& side, search::compare::Snapshot* snapshot, std::wstring* error) -> bool {
                const CompareDialogSelection& source = side.source;
                if (source.type == CompareSourceType::kRegFile)
                {
                    return search::compare::LoadRegFile(
                        *source.document,
                        side.base,
                        source.recursive,
                        [&](const std::wstring& path) { return NormalizeRegistryPath(path, sid, contexts); },
                        snapshot,
                        error,
                        cancel
                    );
                }
                if (source.type == CompareSourceType::kOfflineHive)
                {
                    auto close = [](HKEY hive) {
                        RegistryStore::RemoveOfflineRoot(hive);
                        RegistryStore::CloseOfflineHive(hive, nullptr);
                    };
                    win32ui::UniqueNullable<HKEY, decltype(close)> hive;
                    if (!RegistryStore::OpenOfflineHive(source.file_path, hive.put(), error))
                    {
                        return false;
                    }
                    RegistryStore::AddOfflineRoot(hive.get());
                    RegistryNode hive_node;
                    hive_node.root = hive.get();
                    hive_node.root_name = win32ui::FileName(source.file_path);
                    hive_node.subkey = side.base;
                    const bool ok = search::compare::CaptureRegistry(registry_path::Build(hive_node), hive_node, source.recursive, snapshot, error, cancel);
                    if (!ok && error->empty())
                    {
                        *error = util::TrDetail(L"Failed to read the hive file.", source.file_path);
                    }
                    return ok;
                }
                if (source.type == CompareSourceType::kNetwork)
                {
                    win32ui::UniqueHKey key;
                    RegistryNode node;
                    return ResolveRemoteNode(source.file_path, side.base, &key, &node, error) &&
                           search::compare::CaptureRegistry(registry_path::Build(node), node, source.recursive, snapshot, error, cancel);
                }
                return search::compare::CaptureRegistry(side.base, side.node, source.recursive, snapshot, error, cancel);
            };

            std::unique_ptr<ComparePayload> payload;
            try
            {
                payload = std::make_unique<ComparePayload>();
                payload->generation = generation;
                payload->filter = filter;
                payload->sources = std::move(sources);
                std::array<search::compare::Snapshot, 2> snapshots;
                std::array<std::wstring, 2> errors;
                bool ok[2] = {};
                const auto read = [&](size_t i) noexcept {
                    try
                    {
                        ok[i] = build_snapshot(sides[i], &snapshots[i], &errors[i]);
                    }
                    catch (...)
                    {
                    }
                };
                std::jthread right;
                try
                {
                    right = std::jthread(read, 1);
                }
                catch (const std::exception&)
                {
                }
                read(0);
                if (right.joinable())
                {
                    right.join();
                }
                else
                {
                    read(1);
                }
                if (cancel.load())
                {
                    return;
                }
                if (!ok[0] || !ok[1])
                {
                    payload->error = std::move(errors[ok[0] ? 1 : 0]);
                    if (payload->error.empty())
                    {
                        payload->error = util::Tr(L"Registry comparison failed.");
                    }
                }
                else
                {
                    payload->rows = search::compare::BuildRows(snapshots[0], snapshots[1], filter, cancel);
                    for (const auto& side : snapshots)
                    {
                        if (side.unreadable.empty())
                        {
                            continue;
                        }
                        if (!payload->unreadable.empty())
                        {
                            payload->unreadable += L"\n\n";
                        }
                        payload->unreadable += util::TrDetail(L"Couldn't read the registry key.", side.base_path + L"\\" + side.unreadable.front());
                        if (side.first_error)
                        {
                            payload->unreadable += L"\n" + win32ui::FormatWin32Error(side.first_error);
                        }
                        payload->unreadable += L"\n" + util::TrLabel(L"Skipped", std::to_wstring(side.unreadable.size()));
                    }
                }
            }
            catch (...)
            {
                payload.reset();
            }
            while (!cancel.load() && !win32ui::PostPayload(hwnd, frame::message_id::kCompareReady, static_cast<WPARAM>(generation), payload))
            {
                Sleep(50);
            }
        }
    );
    if (!started)
    {
        ui::ShowStartError(hwnd_);
        return;
    }
    SetStatusMessage(util::Tr(L"Compare Registries..."), 0);
}

void MainWindow::Impl::ApplyComparePayload(WPARAM wparam, LPARAM lparam)
{
    if (!lparam && compare_session_.IsCurrent(wparam))
    {
        compare_session_.Join();
        SetStatusMessage(L"");
        ui::ShowError(hwnd_, util::Tr(L"Registry comparison failed."));
        return;
    }
    auto payload = win32ui::TakePayload<ComparePayload>(lparam);
    if (!payload || !compare_session_.IsCurrent(payload->generation))
    {
        return;
    }
    compare_session_.Join();
    SetStatusMessage(L"");
    if (!payload->error.empty())
    {
        ui::ShowError(hwnd_, payload->error);
        return;
    }

    SearchTab tab;
    tab.label = util::Tr(L"Registry Comparison");
    tab.compare_rows = std::move(payload->rows);
    tab.is_compare = true;
    tab.compare_filter = payload->filter;
    tab.sources = std::move(payload->sources);
    TCITEMW item = {};
    item.mask = TCIF_TEXT;
    item.pszText = tab.label.data();
    const int tab_index = TabCtrl_InsertItem(tab_, TabCtrl_GetItemCount(tab_), &item);
    if (tab_index < 0)
    {
        ui::ShowError(hwnd_, util::Tr(L"The tab couldn't be opened."));
        return;
    }
    const int search_index = static_cast<int>(search_tabs_.size());
    search_tabs_.push_back(std::move(tab));
    tabs_.push_back({TabEntry::Kind::kSearch, search_index});

    UpdateTabWidth();
    SelectTabIndex(tab_index);
    active_search_tab_index_ = tab_index;
    UpdateSearchResultsView();
    ApplyViewVisibility();
    UpdateStatus();
    if (!payload->unreadable.empty())
    {
        ui::ShowWarning(hwnd_, payload->unreadable);
    }
}

search::Source MainWindow::Impl::TabSource(const TabEntry& entry)
{
    if (entry.kind == TabEntry::Kind::kRegFile)
    {
        return {search::Source::Kind::kRegFile, entry.reg_file_path, 0, entry.reg_file_session_key};
    }
    if (entry.kind == TabEntry::Kind::kRegistry)
    {
        if (entry.registry_mode == RegistryMode::kOffline)
        {
            return {search::Source::Kind::kOffline, entry.offline_path, 0, std::to_wstring(entry.id)};
        }
        if (entry.registry_mode == RegistryMode::kRemote)
        {
            return {search::Source::Kind::kRemote, entry.remote_machine};
        }
        return {search::Source::Kind::kLocal, {}, entry.registry_view};
    }
    return {};
}

search::Source MainWindow::Impl::CurrentTabSource() const
{
    const int index = tab_ ? TabCtrl_GetCurSel(tab_) : -1;
    return index >= 0 && static_cast<size_t>(index) < tabs_.size() ? TabSource(tabs_[static_cast<size_t>(index)]) : search::Source{};
}

int MainWindow::Impl::FindSourceTab(const search::Source& source, bool unique) const
{
    int found = -1;
    for (size_t i = 0; i < tabs_.size(); ++i)
    {
        const TabEntry& entry = tabs_[i];
        if (entry.kind == TabEntry::Kind::kSearch)
        {
            continue;
        }
        const search::Source candidate = TabSource(entry);
        if (candidate.kind != source.kind || (!source.instance.empty() && candidate.instance != source.instance))
        {
            continue;
        }
        const bool local = source.kind == search::Source::Kind::kLocal;
        if ((local || unique) && candidate.view != source.view)
        {
            continue;
        }
        if (!local && (unique || !source.name.empty()) && !win32ui::EqualsInsensitive(candidate.name, source.name))
        {
            continue;
        }
        if (!unique)
        {
            return static_cast<int>(i);
        }
        if (!entry.session)
        {
            if (source.kind == search::Source::Kind::kRegFile)
            {
                return -1;
            }
            continue;
        }
        if (found >= 0 && tabs_[static_cast<size_t>(found)].session != entry.session)
        {
            return -1;
        }
        found = static_cast<int>(i);
    }
    return found;
}

const MainWindow::Impl::TabEntry* MainWindow::Impl::SearchSourceTab(const SearchTab& tab, size_t index) const
{
    if (index >= tab.source_sessions.size())
    {
        return nullptr;
    }
    const auto& binding = tab.source_sessions[index];
    if (!binding)
    {
        const auto& source = tab.sources[index];
        if (source.kind == search::Source::Kind::kRegFile && source.instance.empty() &&
            std::ranges::count_if(tab.sources, [&](const auto& other) { return search::SameSource(source, other); }) > 1)
        {
            return nullptr;
        }
        const int slot = FindSourceTab(source, true);
        if (slot < 0)
        {
            return nullptr;
        }
        const auto& owner = tabs_[static_cast<size_t>(slot)];
        const auto& paths = owner.session->offline_root_paths;
        // folder mount labels depend on discovery order
        if (owner.registry_mode == RegistryMode::kOffline && (paths.size() != 1 || !win32ui::EqualsInsensitive(paths.front(), owner.offline_path)))
        {
            return nullptr;
        }
        return &owner;
    }
    const auto session = binding->lock();
    if (!session)
    {
        return nullptr;
    }
    const auto owner = std::ranges::find(tabs_, session, &TabEntry::session);
    return owner == tabs_.end() ? nullptr : &*owner;
}

bool MainWindow::Impl::SearchUserMatches(const search::Source& source, std::wstring_view path)
{
    if (source.kind != search::Source::Kind::kLocal)
    {
        return true;
    }
    const std::wstring_view users = source.name;
    const auto split = users.find(L',');
    if (registry_path::HasComponentPrefix(path, L"HKEY_CURRENT_USER"))
    {
        const auto user = users.substr(0, split);
        return !user.empty() && user == util::GetCurrentUserSidString();
    }
    if (registry_path::HasComponentPrefix(path, L"HKEY_CLASSES_ROOT"))
    {
        const auto classes = split == users.npos ? users : users.substr(split + 1);
        return !classes.empty() && classes == util::GetClassesUserSidString();
    }
    return true;
}

bool MainWindow::Impl::ResolveSearchNode(const search::Source& source, const search::Result& row, const std::vector<RegistryRootEntry>& roots, RegistryNode* node)
{
    std::wstring_view path = row.key_path;
    if (!row.raw_subkey && path.find(registry_path::kNullSymbol) != std::wstring_view::npos)
    {
        return false;
    }
    const bool offline = source.kind == search::Source::Kind::kOffline;
    const bool mounted = offline && (registry_path::HasComponentPrefix(path, L"HKEY_USERS") || registry_path::HasComponentPrefix(path, L"HKEY_LOCAL_MACHINE"));
    if (mounted)
    {
        const size_t slash = path.find(L'\\');
        if (slash == std::wstring_view::npos)
        {
            return false;
        }
        path.remove_prefix(slash + 1);
    }
    for (const auto& root : roots)
    {
        std::wstring_view prefix = offline ? root.display_name : root.path_name;
        std::wstring file;
        if (offline && !mounted && roots.size() == 1 && !registry_path::HasComponentPrefix(path, prefix))
        {
            file = win32ui::FileName(source.name);
            prefix = file;
        }
        if (prefix.empty() || !registry_path::HasComponentPrefix(path, prefix))
        {
            continue;
        }
        if (node->root || !root.root || root.view != source.view)
        {
            return false;
        }
        if (!SearchUserMatches(source, path))
        {
            return false;
        }
        const auto subkey = path.substr(std::min(path.size(), prefix.size() + 1));
        if (row.raw_subkey && row.raw_subkey->size() != subkey.size())
        {
            return false;
        }
        node->root = root.root;
        node->root_name = root.path_name;
        node->view = root.view;
        node->subkey = row.raw_subkey ? *row.raw_subkey : subkey;
    }
    return node->root != nullptr;
}

std::optional<MainWindow::Impl::ValueTarget> MainWindow::Impl::SearchValueTarget(SearchTab& tab, std::span<const int> rows, bool validate)
{
    if (tab.is_compare || rows.empty() || static_cast<size_t>(rows.front()) >= tab.results.size())
    {
        return {};
    }
    const auto& first = tab.results[rows.front()];
    const auto* owner = SearchSourceTab(tab, first.source);
    if (!owner || first.kind != search::ResultKind::kValue)
    {
        return {};
    }
    ValueTarget target{owner->session, 0, {}, TabSource(*owner), tab.generation};
    auto& binding = tab.source_sessions[first.source];
    if (!ResolveSearchNode(tab.sources[first.source], first, owner->session->roots, &target.node) || (validate && binding && !RegistryStore::KeyExists(target.node)))
    {
        return {};
    }
    target.values.reserve(rows.size());
    for (const size_t i : rows)
    {
        if (i >= tab.results.size())
        {
            return {};
        }
        const auto& row = tab.results[i];
        if (row.kind != search::ResultKind::kValue || row.source != first.source || !win32ui::EqualsInsensitive(row.key_path, first.key_path) ||
            (row.raw_subkey != first.raw_subkey && (!row.raw_subkey || !first.raw_subkey || *row.raw_subkey != *first.raw_subkey)))
        {
            return {};
        }
        if (validate && !binding && !RegistryStore::QueryValue(target.node, row.value_name, nullptr))
        {
            return {};
        }
        target.values.push_back({row.value_name, row.type, row.data_size, row.row_id});
    }
    if (validate)
    {
        binding = owner->session;
    }
    return target;
}

std::wstring MainWindow::Impl::OfflineSourcePath(const RegistrySession& session, std::wstring path, std::wstring_view hive_path)
{
    if (session.mode != RegistryMode::kOffline || session.roots.size() != 1)
    {
        return path;
    }
    const auto& root = session.roots.front();
    const auto& mount = root.path_name;
    const auto file = win32ui::FileName(hive_path);
    const std::wstring_view prefixes[] = {mount, root.display_name, file};
    for (const auto prefix : prefixes)
    {
        if (!prefix.empty() && registry_path::HasComponentPrefix(path, prefix))
        {
            path.erase(0, prefix.size() + 1);
            break;
        }
    }
    return path.empty() ? mount : mount + L"\\" + path;
}

bool MainWindow::Impl::OpenSourceEntry(const search::Source& source, const std::wstring& path, const std::wstring& value_name, bool new_tab, bool value_row, bool accept_pending, const std::wstring* raw_subkey, const TabEntry* owner)
{
    if (!tab_ || path.empty() || (!raw_subkey && path.find(registry_path::kNullSymbol) != std::wstring::npos))
    {
        return false;
    }
    const int existing = owner ? static_cast<int>(owner - tabs_.data()) : FindSourceTab(source);
    if (!new_tab && existing < 0)
    {
        return false;
    }
    const bool select_value = value_row || !value_name.empty();
    bool selected = false;
    if (source.kind == search::Source::Kind::kRegFile)
    {
        std::wstring expected;
        if (new_tab)
        {
            if (!OpenRegFileTab(source.name, true, &expected))
            {
                return false;
            }
        }
        else
        {
            expected = RegFileSessionKey(tabs_[static_cast<size_t>(existing)]);
            if (existing == TabCtrl_GetCurSel(tab_) ? !SyncRegFileTabSelection() : !ActivateTabIndex(existing))
            {
                return false;
            }
        }
        const int index = TabCtrl_GetCurSel(tab_);
        if (!IsTabKind(index, TabEntry::Kind::kRegFile) || tabs_[static_cast<size_t>(index)].reg_file_session_key != expected)
        {
            return false;
        }
        auto& entry = tabs_[static_cast<size_t>(index)];
        if (entry.session->roots.empty())
        {
            const auto pending = reg_file_parse_sessions_.find(expected);
            if (pending == reg_file_parse_sessions_.end())
            {
                return false;
            }
            entry.pending_history_target = false;
            pending->second->selected_path = path;
            pending->second->selected_values.clear();
            if (select_value)
            {
                pending->second->selected_values.push_back(value_name);
            }
            return accept_pending;
        }
        RegistryNode node;
        if (!raw_subkey && !KeyPathExists(path, &node))
        {
            return false;
        }
        selected = SelectTreePath(path, raw_subkey);
    }
    else
    {
        const bool offline = source.kind == search::Source::Kind::kOffline;
        const bool remote = source.kind == search::Source::Kind::kRemote;
        if (new_tab)
        {
            if (!OpenLocalRegistryTab(offline || remote ? 0 : source.view))
            {
                return false;
            }
            if (offline && !LoadOfflineRegistryFromPath(source.name, false))
            {
                return false;
            }
            if (remote && !ConnectRemoteRegistry(source.name))
            {
                return false;
            }
        }
        else if (!ActivateTabIndex(existing))
        {
            return false;
        }
        const auto& resolved = offline ? OfflineSourcePath(*session_, path, source.name) : path;
        RegistryNode node;
        selected = (raw_subkey || KeyPathExists(resolved, &node)) && SelectTreePath(resolved, raw_subkey);
    }
    ApplyViewVisibility();
    UpdateStatus();
    if (selected && select_value)
    {
        SelectValueWhenReady(value_name);
    }
    return selected;
}

} // namespace regkit
