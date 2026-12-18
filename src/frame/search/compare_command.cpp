// Copyright (C) 2026 nohuto
// SPDX-License-Identifier: AGPL-3.0-or-later

#include "frame/commands/command_detail.h"
#include "frame/window_impl.h"
#include "win32/shell_paths.h"
#include "win32/translation.h"

#include <win32ui/system/error_text.h>

#include <array>

namespace regkit
{
using namespace command_detail;

namespace
{

bool ResolveRemoteNode(const std::wstring& machine, const std::wstring& base, win32ui::UniqueHKey* key, RegistryNode* node, std::wstring* error)
{
    std::wstring rest = base;
    const std::wstring prefix = machine + L"\\";
    if (StartsWithInsensitive(rest, prefix))
    {
        rest = rest.substr(prefix.size());
    }
    const size_t slash = rest.find(L'\\');
    const std::wstring root_name = slash == std::wstring::npos ? rest : rest.substr(0, slash);
    HKEY root = nullptr;
    if (EqualsInsensitive(root_name, L"HKEY_LOCAL_MACHINE") || EqualsInsensitive(root_name, L"HKLM"))
    {
        root = HKEY_LOCAL_MACHINE;
    }
    else if (EqualsInsensitive(root_name, L"HKEY_USERS") || EqualsInsensitive(root_name, L"HKU"))
    {
        root = HKEY_USERS;
    }
    if (root)
    {
        const LONG status = RegConnectRegistryW(machine.c_str(), root, key->put());
        if (status != ERROR_SUCCESS)
        {
            *error = win32ui::FormatWin32Error(status);
            return false;
        }
        node->root = key->get();
        node->root_name = machine + L"\\" + root_name;
        node->subkey = slash == std::wstring::npos ? std::wstring() : rest.substr(slash + 1);
        KeyInfo info = {};
        if (RegistryStore::QueryKeyInfo(*node, &info))
        {
            return true;
        }
    }
    *error = util::TrDetail(L"Network registry path not found.", base);
    return false;
}

}

void MainWindow::Impl::StartCompareRegistries()
{
    const auto session = session_;
    const auto roots = browse_.roots();
    const auto contexts = RegistryPathContexts();
    const auto sid = util::GetCurrentUserSidString();
    search::Source shown{search::Source::Kind::kLocal, {}, session->view};
    for (size_t i = 0; i < tabs_.size(); ++i)
    {
        const auto& entry = tabs_[i];
        if (entry.session == session && entry.kind != TabEntry::Kind::kSearch)
        {
            shown = TabSource(static_cast<int>(i));
            if (entry.kind == TabEntry::Kind::kRegFile)
            {
                shown.instance = entry.reg_file_session_key;
            }
            break;
        }
    }
    const std::wstring path = browse_.current_node() ? registry_path::Build(*browse_.current_node()) : L"HKEY_LOCAL_MACHINE";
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
        side.base = NormalizeRegistryPath(side.source.key_path, sid, contexts);
        if (side.base.empty() && side.source.type != CompareSourceType::kOfflineHive)
        {
            ui::ShowError(hwnd_, util::Tr(L"Invalid registry path."));
            return;
        }
        KeyInfo info = {};
        if (side.source.type == CompareSourceType::kRegistry &&
            (session_ != session || !std::ranges::equal(roots, browse_.roots(), [](const auto& a, const auto& b) {
                 return a.root == b.root && a.view == b.view && a.path_name == b.path_name;
             }) ||
             !ResolvePathInRoots(roots, side.base, &side.node) || !RegistryStore::QueryKeyInfo(side.node, &info)))
        {
            ui::ShowError(hwnd_, util::TrDetail(L"Registry path not found.", side.base));
            return;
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
                        source.file_path,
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
                    hive_node.root_name = util::FileName(source.file_path);
                    hive_node.subkey = side.base;
                    const bool ok = search::compare::CaptureRegistry(side.base.empty() ? hive_node.root_name : side.base, hive_node, source.recursive, snapshot, error, cancel);
                    if (!ok && error->empty())
                    {
                        *error = util::TrDetail(L"Failed to read the hive file.", source.file_path);
                    }
                    return ok;
                }
                if (source.type == CompareSourceType::kNetwork)
                {
                    const std::wstring machine = TrimWhitespace(source.file_path);
                    if (machine.empty())
                    {
                        *error = util::Tr(L"Select a computer to compare against.");
                        return false;
                    }
                    win32ui::UniqueHKey key;
                    RegistryNode node;
                    return ResolveRemoteNode(machine, side.base, &key, &node, error) &&
                           search::compare::CaptureRegistry(side.base, node, source.recursive, snapshot, error, cancel);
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

void MainWindow::Impl::ApplyComparePayload(std::unique_ptr<ComparePayload> payload)
{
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

search::Source MainWindow::Impl::TabSource(int index) const
{
    if (index < 0 || static_cast<size_t>(index) >= tabs_.size())
    {
        return {};
    }
    const TabEntry& entry = tabs_[static_cast<size_t>(index)];
    if (entry.kind == TabEntry::Kind::kRegFile)
    {
        return {search::Source::Kind::kRegFile, entry.reg_file_path};
    }
    if (entry.kind == TabEntry::Kind::kRegistry)
    {
        if (entry.registry_mode == RegistryMode::kOffline)
        {
            return {search::Source::Kind::kOffline, entry.offline_path};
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
    return TabSource(tab_ ? TabCtrl_GetCurSel(tab_) : -1);
}

int MainWindow::Impl::FindSourceTab(const search::Source& source) const
{
    for (size_t i = 0; i < tabs_.size(); ++i)
    {
        const TabEntry& entry = tabs_[i];
        if (entry.kind == TabEntry::Kind::kSearch)
        {
            continue;
        }
        const search::Source candidate = TabSource(static_cast<int>(i));
        if (candidate.kind != source.kind || (!source.instance.empty() && entry.reg_file_session_key != source.instance))
        {
            continue;
        }
        if (source.kind == search::Source::Kind::kLocal ? entry.registry_mode == RegistryMode::kLocal && candidate.view == source.view
                                                        : source.name.empty() || EqualsInsensitive(candidate.name, source.name))
        {
            return static_cast<int>(i);
        }
    }
    return -1;
}

// paths start with the full mount, the bare mount or the hive file name
std::wstring MainWindow::Impl::OfflineSourcePath(const RegistrySession& session, std::wstring path, std::wstring_view hive_path)
{
    if (session.offline_mount.empty())
    {
        return path;
    }
    const std::wstring mount = OfflineTreePrefix(session);
    for (const std::wstring& prefix : {mount, session.offline_mount, util::FileName(hive_path)})
    {
        if (prefix.empty())
        {
            continue;
        }
        if (EqualsInsensitive(path, prefix))
        {
            path.clear();
            break;
        }
        if (StartsWithInsensitive(path, prefix + L"\\"))
        {
            path.erase(0, prefix.size() + 1);
            break;
        }
    }
    return path.empty() ? mount : mount + L"\\" + path;
}

bool MainWindow::Impl::OpenSourceEntry(const search::Source& source, const std::wstring& path, const std::wstring& value_name, bool new_tab)
{
    if (!tab_ || path.empty())
    {
        return false;
    }
    const int existing = FindSourceTab(source);
    if (!new_tab && existing < 0)
    {
        return false;
    }
    bool selected = false;
    if (source.kind == search::Source::Kind::kRegFile)
    {
        if (new_tab)
        {
            if (!OpenRegFileTab(source.name, true))
            {
                return false;
            }
        }
        else if (existing == TabCtrl_GetCurSel(tab_))
        {
            if (!SyncRegFileTabSelection())
            {
                return false;
            }
        }
        else if (!ActivateTabIndex(existing))
        {
            return false;
        }
        const int index = TabCtrl_GetCurSel(tab_);
        if (!IsTabKind(index, TabEntry::Kind::kRegFile))
        {
            return false;
        }
        const auto& entry = tabs_[static_cast<size_t>(index)];
        if (entry.reg_file_roots.empty())
        {
            const auto pending = reg_file_parse_sessions_.find(entry.reg_file_session_key);
            if (pending != reg_file_parse_sessions_.end())
            {
                tabs_[static_cast<size_t>(index)].pending_history_target = false;
                pending->second->selected_path = path;
                pending->second->selected_values.clear();
                if (!value_name.empty())
                {
                    pending->second->selected_values.push_back(value_name);
                }
            }
            return false;
        }
        RegistryNode node;
        if (!KeyPathExists(path, &node))
        {
            return false;
        }
        selected = SelectTreePath(path);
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
        selected = KeyPathExists(resolved, &node) && SelectTreePath(resolved);
    }
    ApplyViewVisibility();
    UpdateStatus();
    if (selected && !value_name.empty())
    {
        SelectValueWhenReady(value_name);
    }
    return selected;
}

}
