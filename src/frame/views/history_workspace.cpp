// Copyright (C) 2026 nohuto
// SPDX-License-Identifier: AGPL-3.0-or-later

#include "frame/window_impl.h"

#include "dialogs/comment_editor.h"
#include "frame/detail/control_detail.h"
#include "frame/detail/draw_detail.h"
#include "frame/detail/file_detail.h"
#include "frame/tools/launch_bridge.h"
#include "registry/registry_path.h"
#include "registry/value_format.h"
#include "search/result_file.h"
#include "ui/feedback.h"
#include "win32/file_text.h"
#include "win32/process_rights.h"
#include "win32/registry_view.h"
#include "win32/shell_paths.h"
#include "win32/translation.h"
#include "workspace/state_file.h"
#include "workspace/tab_state.h"

#include <win32ui/dialog/autocomplete.h>
#include <win32ui/gdi/fonts.h>
#include <win32ui/system/error_text.h>
#include <win32ui/system/file_io.h>
#include <win32ui/system/paths.h>
#include <win32ui/system/process_launch.h>
#include <win32ui/system/process_token.h>
#include <win32ui/system/strings.h>
#include <win32ui/theme/palette.h>
#include <win32ui/window_metrics.h>
#include <win32ui/window_placement.h>

namespace regkit
{

namespace
{

search::Source::Kind ToSourceKind(int value)
{
    return value < 0 || value > static_cast<int>(search::Source::Kind::kRegFile)
               ? search::Source::Kind::kLocal
               : static_cast<search::Source::Kind>(value);
}

std::wstring HistorySourceName(const search::Source& source, std::wstring_view path)
{
    if (source.kind == search::Source::Kind::kLocal)
    {
        if (registry_path::HasComponentPrefix(path, L"HKEY_CURRENT_USER"))
        {
            return util::GetCurrentUserSidString();
        }
        if (registry_path::HasComponentPrefix(path, L"HKEY_CLASSES_ROOT"))
        {
            return util::GetClassesUserSidString();
        }
    }
    return source.name;
}

bool ReserveTabFiles(const std::wstring& folder, const std::wstring& excluded, std::unordered_set<std::wstring>* reserved)
{
    bool readable = true;
    const DWORD listed = win32ui::ForEachFile(win32ui::JoinPath(folder, L"*.ini").c_str(), [&](const WIN32_FIND_DATAW& data) {
        if (data.dwFileAttributes & FILE_ATTRIBUTE_DIRECTORY)
        {
            return true;
        }
        const auto name = win32ui::ToLower(data.cFileName);
        uint64_t pid = 0;
        uint64_t created = 0;
        if (name != L"tabs.ini")
        {
            constexpr std::wstring_view prefix = L"session_";
            constexpr std::wstring_view suffix = L".ini";
            if (!name.starts_with(prefix) || !name.ends_with(suffix))
            {
                return true;
            }
            const auto identity = std::wstring_view(name).substr(prefix.size(), name.size() - prefix.size() - suffix.size());
            const auto split = identity.find(L'_');
            if (split == std::wstring_view::npos)
            {
                return true;
            }
            pid = win32ui::ParseUnsigned(identity.substr(0, split)).value_or(0);
            created = win32ui::ParseUnsigned(identity.substr(split + 1)).value_or(0);
            if (!pid || pid > MAXDWORD || name != L"session_" + std::to_wstring(pid) + L"_" + std::to_wstring(created) + L".ini")
            {
                return true;
            }
        }
        const auto manifest = win32ui::JoinPath(folder, data.cFileName);
        if (win32ui::EqualsInsensitive(manifest, excluded))
        {
            return true;
        }
        reserved->insert(name);
        std::wstring content;
        if (!util::ReadStateFile(manifest, &content, nullptr))
        {
            readable = false;
            return true;
        }
        std::wstring error;
        const auto state = workspace::ParseTabs(content, &error);
        if (!error.empty() || (pid && content.empty()))
        {
            // a valid handoff can outlive its source
            const auto process = static_cast<DWORD>(pid);
            bool abandoned = false;
            if (pid && created)
            {
                if (process == GetCurrentProcessId())
                {
                    const auto started = win32ui::ProcessCreationTime(process);
                    abandoned = started && started != created;
                }
                else
                {
                    abandoned = win32ui::WaitForProcessExit(process, created, 0) == ERROR_SUCCESS;
                }
            }
            if (!abandoned || !DeleteFileW(manifest.c_str()))
            {
                readable = false;
            }
            return true;
        }
        for (const auto& tab : state.tabs)
        {
            reserved->insert(win32ui::ToLower(tab.search_cache_file));
            reserved->insert(win32ui::ToLower(tab.compare_cache_file));
        }
        return true;
    });
    return readable && listed == ERROR_SUCCESS;
}

bool DeleteCacheFile(const std::wstring& path)
{
    if (path.empty() || DeleteFileW(path.c_str()) != 0)
    {
        return true;
    }
    const DWORD error = GetLastError();
    return error == ERROR_FILE_NOT_FOUND || error == ERROR_PATH_NOT_FOUND;
}

bool DeleteCacheFiles(const std::wstring& folder, const wchar_t* pattern_name, const std::unordered_set<std::wstring>& reserved = {}, bool sweep_results = true)
{
    bool deleted = true;
    const DWORD error = win32ui::ForEachFile(win32ui::JoinPath(folder, pattern_name).c_str(), [&](const WIN32_FIND_DATAW& data) {
        const auto name = win32ui::ToLower(data.cFileName);
        const bool result = name.ends_with(L".tsv") && (name.starts_with(L"search_") || name.starts_with(L"compare_") || name.starts_with(L"session_"));
        if (!sweep_results && (result || (name.starts_with(L"session_") && name.ends_with(L".ini"))))
        {
            return true;
        }
        if (!(data.dwFileAttributes & FILE_ATTRIBUTE_DIRECTORY) && !reserved.contains(name))
        {
            const auto path = win32ui::JoinPath(folder, data.cFileName);
            // a lazy reader or another process may deny delete sharing
            if (!DeleteCacheFile(path) && (!result || GetLastError() != ERROR_SHARING_VIOLATION))
            {
                deleted = false;
            }
        }
        return true;
    });
    return deleted && (error == ERROR_SUCCESS || error == ERROR_PATH_NOT_FOUND);
}

}
using namespace window_detail;

void MainWindow::Impl::AppendHistoryEntry(const std::wstring& action, const std::wstring& old_data, const std::wstring& new_data)
{
    HistoryEntry entry;
    entry.action = action;
    entry.old_data = old_data;
    entry.new_data = new_data;
    if (browse_.current_node())
    {
        entry.key_path = registry_path::Build(*browse_.current_node());
    }
    AppendHistoryEntry(std::move(entry));
}

HistoryEntry MainWindow::Impl::ValueHistoryEntry(const std::wstring& action, const std::wstring& old_data, const std::wstring& new_data, const RegistryNode& node, const std::wstring& value_name, HistoryEntry::RevertKind revert_kind, const RegistryValue* revert_value)
{
    HistoryEntry entry;
    entry.action = action;
    entry.old_data = old_data;
    entry.new_data = new_data;
    entry.key_path = registry_path::Build(node);
    if (entry.key_path.find(registry_path::kNullSymbol) != std::wstring::npos)
    {
        entry.raw_subkey = node.subkey;
    }
    entry.value_name = value_name;
    entry.revert_kind = revert_kind;
    if (revert_value)
    {
        entry.revert_value = *revert_value;
    }
    return entry;
}

void MainWindow::Impl::AppendValueHistoryEntry(const std::wstring& action, const std::wstring& old_data, const std::wstring& new_data, const RegistryNode& node, const std::wstring& value_name, HistoryEntry::RevertKind revert_kind, const RegistryValue* revert_value, const search::Source* source)
{
    AppendHistoryEntry(ValueHistoryEntry(action, old_data, new_data, node, value_name, revert_kind, revert_value), source);
}

void MainWindow::Impl::AppendHistoryEntry(HistoryEntry entry, const search::Source* source)
{
    std::vector<HistoryEntry> entries;
    entries.push_back(std::move(entry));
    AppendHistoryEntries(std::move(entries), source ? *source : HistorySource());
}

std::optional<search::Source> MainWindow::Impl::HistorySource() const
{
    return IsSearchTabSelected() ? std::nullopt : std::optional<search::Source>(CurrentTabSource());
}

void MainWindow::Impl::AppendHistoryEntries(std::vector<HistoryEntry> entries, const std::optional<search::Source>& source)
{
    if (!history_list_ || entries.empty())
    {
        return;
    }
    for (HistoryEntry& entry : entries)
    {
        if (win32ui::StartsWithInsensitive(entry.action, L"Rename value "))
        {
            entry.revert_value.name = entry.old_data;
        }
        entry.action = registry_path::DisplayName(entry.action);
        entry.old_data = registry_path::DisplayName(entry.old_data);
        entry.new_data = registry_path::DisplayName(entry.new_data);
        entry.backup_mode = backup_privileges_ != nullptr;
        if (source)
        {
            entry.source_kind = static_cast<int>(source->kind);
            entry.source_name = HistorySourceName(*source, entry.key_path);
            entry.source_view = source->view;
            entry.source_instance = source->instance;
        }
    }
    const std::vector<HistoryEntry> appended = change_history_.Append(std::move(entries), static_cast<size_t>(history_max_rows_));
    if (history_loaded_)
    {
        AppendHistoryCache(appended);
    }
    change_history_.Sort(history_sort_column_, history_sort_ascending_, history_sort_earlier_);
    RebuildHistoryList();
}

bool MainWindow::Impl::PrepareHistoryRevert(const HistoryEntry& entry, HistoryEntry* prepared) const
{
    search::Source source = CurrentTabSource();
    source.name = HistorySourceName(source, entry.key_path);
    auto same_source = [&source](const HistoryEntry& candidate) {
        return candidate.source_kind == static_cast<int>(source.kind) && search::SameSource({source.kind, candidate.source_name, candidate.source_view, candidate.source_instance}, source);
    };
    if (entry.source_kind < 0 || IsSearchTabSelected() || !same_source(entry))
    {
        return false;
    }
    if (entry.raw_subkey.empty() && entry.key_path.find(registry_path::kNullSymbol) != std::wstring::npos)
    {
        return false;
    }
    if (entry.key_path.empty() || entry.revert_kind == HistoryEntry::RevertKind::kNone)
    {
        return false;
    }
    *prepared = entry;

    // rows without a source may have changed this tree too
    std::vector<const HistoryEntry*> later_entries;
    later_entries.reserve(change_history_.entries().size());
    for (const HistoryEntry& candidate : change_history_.entries())
    {
        if (candidate.timestamp <= entry.timestamp || (candidate.source_kind >= 0 && !same_source(candidate)))
        {
            continue;
        }
        if (win32ui::StartsWithInsensitive(candidate.action, L"Rename key"))
        {
            // tree renames record the renamed key, list renames record its parent
            const auto parent = candidate.action == L"Rename key" ? registry_path::Parent(candidate.key_path) : candidate.key_path;
            if (registry_path::HasComponentPrefix(entry.key_path, registry_path::JoinSubkey(parent, candidate.old_data)) ||
                registry_path::HasComponentPrefix(entry.key_path, registry_path::JoinSubkey(parent, candidate.new_data)))
            {
                return false;
            }
        }
        else if (win32ui::EqualsInsensitive(candidate.key_path, entry.key_path) && win32ui::EqualsInsensitive(candidate.raw_subkey, entry.raw_subkey))
        {
            later_entries.push_back(&candidate);
        }
    }
    std::stable_sort(
        later_entries.begin(),
        later_entries.end(),
        [](const HistoryEntry* left, const HistoryEntry* right) { return left->timestamp < right->timestamp; }
    );
    const bool deleted = win32ui::StartsWithInsensitive(entry.action, L"Delete value ");
    for (const HistoryEntry* candidate : later_entries)
    {
        if (win32ui::StartsWithInsensitive(candidate->action, L"Rename value "))
        {
            const auto& original = candidate->revert_value.name;
            if (original.empty())
            {
                if (win32ui::EqualsInsensitive(candidate->old_data, registry_path::DisplayName(prepared->value_name)) || win32ui::EqualsInsensitive(candidate->value_name, prepared->value_name))
                {
                    return false;
                }
                continue;
            }
            if (win32ui::EqualsInsensitive(original, prepared->value_name))
            {
                if (deleted)
                {
                    continue;
                }
                if (candidate->source_kind < 0)
                {
                    return false;
                }
                prepared->value_name = candidate->value_name;
            }
            else if (win32ui::EqualsInsensitive(candidate->value_name, prepared->value_name))
            {
                return false;
            }
        }
        else if (candidate->revert_kind == HistoryEntry::RevertKind::kDeleteValue && win32ui::EqualsInsensitive(candidate->value_name, prepared->value_name))
        {
            return false;
        }
    }
    if (prepared->revert_kind == HistoryEntry::RevertKind::kSetValue)
    {
        prepared->revert_value.name = prepared->value_name;
        if (prepared->value_name == entry.value_name)
        {
            return true;
        }
    }

    RegistryNode node;
    if (!ResolvePathToNode(prepared->key_path, &node))
    {
        return false;
    }
    if (!prepared->raw_subkey.empty())
    {
        node.subkey = prepared->raw_subkey;
    }
    RegistryValue current;
    return RegistryStore::QueryValue(node, prepared->value_name, &current);
}

bool MainWindow::Impl::OpenHistoryTarget(const HistoryEntry& entry)
{
    if (entry.key_path.empty() || (win32ui::StartsWithInsensitive(entry.action, L"Rename value ") && entry.revert_value.name.empty()))
    {
        return false;
    }
    search::Source source;
    if (entry.source_kind >= 0)
    {
        source = {ToSourceKind(entry.source_kind), entry.source_name, entry.source_view, entry.source_instance};
    }
    if (OpenSourceEntry(source, entry.key_path, entry.value_name, false))
    {
        return true;
    }
    const int index = FindSourceTab(source);
    if (index < 0 || !tab_ || index != TabCtrl_GetCurSel(tab_))
    {
        return false;
    }
    if (source.kind == search::Source::Kind::kRegFile)
    {
        const auto pending = reg_file_parse_sessions_.find(tabs_[static_cast<size_t>(index)].reg_file_session_key);
        if (pending != reg_file_parse_sessions_.end())
        {
            if (pending->second->selected_path != entry.key_path)
            {
                return false;
            }
            tabs_[static_cast<size_t>(index)].pending_history_target = true;
            return true;
        }
    }
    const auto& path = source.kind == search::Source::Kind::kOffline ? OfflineSourcePath(*session_, entry.key_path, source.name) : entry.key_path;
    std::wstring nearest;
    return FindNearestExistingPath(path, &nearest) && OpenSourceEntry(source, nearest, L"", false);
}

bool MainWindow::Impl::RevertHistoryEntry(const HistoryEntry& entry)
{
    HistoryEntry prepared;
    if (!EnsureWritable() || !PrepareHistoryRevert(entry, &prepared))
    {
        return false;
    }
    const RegistrySession* session = session_.get();
    const RegistryTree* tree = &browse_.tree();
    if (win32ui::IsProcessPrivileged() &&
        ui::PromptKeyChoice(hwnd_, util::Tr(L"Revert this change with elevated rights?"), prepared.value_name.empty() ? prepared.key_path : prepared.key_path + L"\\" + prepared.value_name, util::Tr(L"Revert"), util::Tr(L"Revert"), L"", util::Tr(L"Cancel")) != IDYES)
    {
        return false;
    }
    if (!EnsureSameTarget(session, tree, nullptr))
    {
        return false;
    }

    const auto data_text = [](const RegistryValue& value) {
        return value_format::Data(value.type, value.data.data(), static_cast<DWORD>(value.data.size()));
    };
    LONG status = ERROR_FILE_NOT_FOUND;
    HistoryEntry revert_entry;
    RegistryValue current;
    const bool set = prepared.revert_kind == HistoryEntry::RevertKind::kSetValue;
    RegistryNode node;
    if ((set || prepared.revert_kind == HistoryEntry::RevertKind::kDeleteValue) && ResolvePathToNode(prepared.key_path, &node))
    {
        if (!prepared.raw_subkey.empty())
        {
            node.subkey = prepared.raw_subkey;
        }
        const auto& name = set ? prepared.revert_value.name : prepared.value_name;
        if (RegistryStore::QueryValue(node, name, &current))
        {
            revert_entry.old_data = data_text(current);
        }
        if (set)
        {
            status = RegistryStore::SetValue(node, name, prepared.revert_value.type, prepared.revert_value.data);
            revert_entry.new_data = data_text(prepared.revert_value);
        }
        else
        {
            status = RegistryStore::DeleteValue(node, name);
        }
    }

    if (status != ERROR_SUCCESS)
    {
        ui::ShowError(hwnd_, util::TrError(L"Failed to revert history entry.", status));
        return false;
    }

    MarkOfflineDirty();
    ValueTarget target{session_, 0, node, CurrentTabSource()};
    if (set)
    {
        target.values.push_back({prepared.value_name});
        UpdateSearchValue(target, prepared.revert_value, false);
    }
    else
    {
        changes::UndoOperation deletion;
        deletion.type = changes::UndoOperation::Type::kDeleteValue;
        deletion.node = node;
        deletion.old_value.name = prepared.value_name;
        UpdateComments({&deletion, 1}, target.source, true);
        SearchValueChange change;
        change.deleted.insert(win32ui::ToLower(prepared.value_name));
        ReconcileSearchValues(target, std::move(change));
    }
    revert_entry.action = L"Revert: " + entry.action;
    revert_entry.key_path = prepared.key_path;
    revert_entry.value_name = prepared.value_name;
    AppendHistoryEntry(std::move(revert_entry));
    RefreshTreeSelection();
    if (browse_.current_node())
    {
        UpdateValueListForNode(browse_.current_node());
    }
    return true;
}

bool MainWindow::Impl::HistoryStaysInMemory()
{
    return win32ui::IsProcessSystem() || win32ui::IsProcessTrustedInstaller();
}

void MainWindow::Impl::AppendHistoryCache(const std::vector<HistoryEntry>& entries)
{
    if (HistoryStaysInMemory() || history_unreadable_ || (entries.empty() && pending_history_.empty()))
    {
        return;
    }
    const bool retrying = !pending_history_.empty();
    pending_history_.insert(pending_history_.end(), entries.begin(), entries.end());
    {
        const workspace::StateLock lock(util::GetCacheFolder());
        if (lock.owned() && changes::UpdateHistoryFile(HistoryCachePath(), pending_history_) == ERROR_SUCCESS)
        {
            pending_history_.clear();
            return;
        }
    }
    if (!retrying)
    {
        ReportFileError(L"", L"", util::Tr(L"The history couldn't be written to disk. It is "
                                           L"kept for this session only."));
    }
}

std::wstring MainWindow::Impl::HistoryCachePath()
{
    return util::GetCacheFolder(L"history.tsv");
}

std::wstring MainWindow::Impl::TabsCachePath()
{
    return util::GetCacheFolder(L"tabs.ini");
}

std::wstring MainWindow::Impl::SearchTabCachePath(const std::wstring& file)
{
    std::wstring folder = util::GetCacheFolder();
    if (folder.empty())
    {
        return L"";
    }
    if (file.empty() || file.find_first_of(L"\\/:") != std::wstring::npos)
    {
        return L"";
    }
    return win32ui::JoinPath(folder, file);
}

bool MainWindow::Impl::EnsureSearchTabResultsLoaded(int search_index)
{
    if (search_index < 0 || static_cast<size_t>(search_index) >= search_tabs_.size())
    {
        return false;
    }
    SearchTab& tab = search_tabs_[static_cast<size_t>(search_index)];
    if (tab.cache_file.empty())
    {
        return true;
    }
    if (tab.is_compare)
    {
        std::wstring error;
        const std::wstring path = SearchTabCachePath(tab.cache_file);
        const workspace::StateLock lock(util::GetCacheFolder());
        if (!lock.owned())
        {
            ReportFileError(path, win32ui::FormatWin32Error(ERROR_LOCK_VIOLATION));
            return true;
        }
        if (!search::compare::LoadRows(path, &tab.compare_rows, &error))
        {
            ReportFileError(path, error);
            return true;
        }
        tab.cache_reader.reset();
        tab.cache_file.clear();
        return true;
    }

    if (tab.load_pending)
    {
        return false;
    }
    StartSearchTabLoadWorker();
    auto task = std::make_unique<SearchTabLoadTask>();
    // allocated here, a failed allocation in the worker would leave load_pending set
    task->payload = std::make_unique<SearchTabLoadPayload>();
    task->payload->generation = ++search_tab_load_generation_;
    task->payload->sort_revision = tab.sort_revision;
    task->payload->path = SearchTabCachePath(tab.cache_file);
    task->sort_column = tab.sort_column;
    task->sort_ascending = tab.sort_ascending;
    task->sort_earlier = tab.sort_earlier;
    task->sources = tab.sources;
    task->hwnd = hwnd_;
    tab.load_generation = task->payload->generation;
    bool accepted = false;
    const std::unique_ptr<SearchTabLoadTask> displaced = search_tab_loader_.Submit(std::move(task), &accepted);
    tab.load_pending = accepted;
    if (accepted && displaced)
    {
        if (SearchTab* other = SearchTabByLoadGeneration(displaced->payload->generation))
        {
            other->load_pending = false;
        }
    }
    return false;
}

MainWindow::Impl::SearchTab* MainWindow::Impl::SearchTabByLoadGeneration(uint64_t generation)
{
    const auto found = std::find_if(search_tabs_.begin(), search_tabs_.end(), [generation](const SearchTab& tab) { return tab.load_generation == generation; });
    return found != search_tabs_.end() ? &*found : nullptr;
}

void MainWindow::Impl::ApplySearchTabLoad(std::unique_ptr<SearchTabLoadPayload> owned)
{
    if (!owned)
    {
        return;
    }
    // a superseded load may never post its completion
    const int current = SearchIndexFromTab(TabCtrl_GetCurSel(tab_));
    for (size_t i = 0; i < search_tabs_.size(); ++i)
    {
        if (search_tabs_[i].load_pending && search_tabs_[i].load_generation < owned->generation)
        {
            search_tabs_[i].load_pending = false;
            if (static_cast<int>(i) == current)
            {
                EnsureSearchTabResultsLoaded(current);
            }
        }
    }
    SearchTab* found = SearchTabByLoadGeneration(owned->generation);
    if (!found)
    {
        return;
    }
    SearchTab& tab = *found;
    const int tab_index = static_cast<int>(found - search_tabs_.data());
    tab.load_pending = false;
    if (owned->error_code != ERROR_SUCCESS)
    {
        owned->error = win32ui::FormatWin32Error(owned->error_code);
    }
    if (!owned->error.empty())
    {
        ReportFileError(owned->path, owned->error);
        return;
    }
    tab.results = std::move(owned->rows);
    for (const auto& change : tab.pending_changes)
    {
        tab.ApplyValueChange(tab.results, change);
    }
    tab.pending_changes.clear();
    for (auto& row : tab.results)
    {
        row.row_id = tab.next_row_id++;
    }
    tab.sort_dirty = false;
    tab.cache_reader.reset();
    tab.cache_file.clear();
    if (tab.sort_revision != owned->sort_revision)
    {
        SortSearchTabResults(&tab);
    }
    if (SearchIndexFromTab(TabCtrl_GetCurSel(tab_)) == tab_index)
    {
        UpdateSearchResultsView();
        UpdateStatus();
    }
}

bool MainWindow::Impl::ClearTabsCache()
{
    const std::wstring folder = util::GetCacheFolder();
    if (folder.empty())
    {
        return false;
    }
    const workspace::StateLock lock(folder);
    if (!lock.owned())
    {
        return false;
    }
    std::unordered_set<std::wstring> reserved;
    const auto tabs = TabsCachePath();
    bool cleared = DeleteCacheFile(tabs);
    if (!ReserveTabFiles(folder, tabs, &reserved))
    {
        return cleared;
    }
    for (const wchar_t* pattern_name : {L"search_*.tsv", L"compare_*.tsv", L"session_*.tsv"})
    {
        cleared = DeleteCacheFiles(folder, pattern_name, reserved) && cleared;
    }
    return cleared;
}

bool MainWindow::Impl::ClearCache(CacheKind kind)
{
    if (kind == CacheKind::kTabs)
    {
        return ClearTabsCache();
    }
    bool cleared = true;
    const bool all = kind == CacheKind::kAll;
    const std::wstring folder = util::GetCacheFolder();
    if (folder.empty())
    {
        return false;
    }
    if (all || kind == CacheKind::kTreeState)
    {
        KillTimer(hwnd_, kTreeStateTimerId);
        tree_state_saver_.Stop();
    }
    const workspace::StateLock lock(folder);
    if (!lock.owned())
    {
        return false;
    }
    if (all || kind == CacheKind::kHistory)
    {
        const bool deleted = DeleteCacheFile(HistoryCachePath());
        if (deleted)
        {
            ClearHistoryItems(false);
            history_unreadable_ = false;
        }
        cleared = deleted && cleared;
    }
    if (all || kind == CacheKind::kSearchHistory)
    {
        cleared = DeleteCacheFile(win32ui::JoinPath(folder, L"search_history.txt")) && cleared;
    }
    if (all || kind == CacheKind::kDialogState)
    {
        cleared = DeleteCacheFile(win32ui::JoinPath(folder, L"dialog_state.ini")) && cleared;
    }
    if (all || kind == CacheKind::kTreeState)
    {
        cleared = DeleteCacheFile(TreeStatePath()) && cleared;
    }
    if (all || kind == CacheKind::kTemporary)
    {
        cleared = DeleteCacheFiles(folder, L"export_*.reg") && cleared;
    }
    if (all)
    {
        std::unordered_set<std::wstring> reserved;
        const bool sweep = ReserveTabFiles(folder, TabsCachePath(), &reserved);
        cleared = DeleteCacheFiles(folder, L"*", reserved, sweep) && cleared;
    }
    return cleared;
}

void MainWindow::Impl::LoadTabs()
{
    if (!tab_)
    {
        return;
    }
    const workspace::StateLock lock(util::GetCacheFolder());
    const auto& instance = MainWindow::InstanceName();
    if (lock.owned() && !instance.empty())
    {
        workspace_owner_.reset(CreateMutexW(nullptr, FALSE, (instance + L".Workspace").c_str()));
        if (GetLastError() == ERROR_ALREADY_EXISTS)
        {
            workspace_owner_.reset();
        }
    }
    tabs_.clear();
    search_tabs_.clear();
    active_search_tab_index_ = -1;
    TabCtrl_DeleteAllItems(tab_);

    int active_index = 0;
    const auto& restart = win32::GetRestartOptions();
    const std::wstring session_path = restart.restore_session ? RestartSessionPath(restart.parent) : std::wstring();
    workspace::TabState state;
    bool keep_tree_state = settings_.save_tree_state;
    std::wstring error;
    if (!lock.owned())
    {
        ReportFileError(TabsCachePath(), win32ui::FormatWin32Error(ERROR_LOCK_VIOLATION));
    }
    else if (restart.restore_session && workspace::LoadTabs(session_path, &state, &error))
    {
        pending_remote_services_ = std::move(state.remote_services);
        keep_tree_state = true;
        DeleteFileW(session_path.c_str());
    }
    else
    {
        if (!error.empty())
        {
            ReportFileError(session_path, error);
            error.clear();
        }
        if (settings_.save_tab_kinds != 0)
        {
            workspace::LoadTabs(TabsCachePath(), &state, &error);
            if (!error.empty())
            {
                ReportFileError(TabsCachePath(), error);
            }
        }
    }
    {
        std::unordered_set<std::wstring> restored_files;
        int saved_index = 0;
        for (workspace::PersistedTab& saved : state.tabs)
        {
            if (saved_index++ <= state.active_index)
            {
                active_index = static_cast<int>(tabs_.size());
            }
            std::wstring label = std::move(saved.label);
            if (saved.kind == workspace::PersistedTab::Kind::kSearch)
            {
                SearchTab search_tab;
                // preview and sort results find their tab by generation, row ids repeat across tabs
                search_tab.generation = ++search_generation_;
                search_tab.label = label.empty() ? util::Tr(L"Find") : std::move(label);
                search_tab.is_compare = saved.is_compare;
                search_tab.incomplete = saved.incomplete;
                if (saved.compare_filter >= 0 &&
                    saved.compare_filter <= static_cast<int>(search::compare::RowFilter::kAll))
                {
                    search_tab.compare_filter = static_cast<search::compare::RowFilter>(saved.compare_filter);
                }
                const size_t sources = saved.source_kinds.size();
                for (size_t s = 0; sources == saved.source_names.size() && sources == saved.source_views.size() && s < sources; ++s)
                {
                    search::Source source;
                    source.kind = ToSourceKind(saved.source_kinds[s]);
                    source.name = std::move(saved.source_names[s]);
                    if (win32::HasAlternateView())
                    {
                        source.view = static_cast<REGSAM>(saved.source_views[s]) & win32::kAlternateRegistryView;
                    }
                    search_tab.sources.push_back(std::move(source));
                }
                search_tab.source_sessions.resize(search_tab.sources.size());
                TCITEMW item = {};
                item.mask = TCIF_TEXT;
                item.pszText = search_tab.label.data();
                if (TabCtrl_InsertItem(tab_, TabCtrl_GetItemCount(tab_), &item) < 0)
                {
                    continue;
                }
                auto& file = search_tab.cache_file;
                file = std::move(saved.is_compare ? saved.compare_cache_file : saved.search_cache_file);
                const std::wstring prefix = saved.is_compare ? L"compare_" : L"search_";
                if ((!file.starts_with(prefix) && !file.starts_with(L"session_" + prefix)) || !file.ends_with(L".tsv") ||
                    file.find_first_of(L"\\/:") != std::wstring::npos || !restored_files.insert(win32ui::ToLower(file)).second)
                {
                    file.clear();
                }
                if (!file.empty())
                {
                    const auto path = win32ui::ExtendedPath(SearchTabCachePath(file).c_str());
                    search_tab.cache_reader.reset(CreateFileW(path.c_str(), GENERIC_READ, FILE_SHARE_READ, nullptr, OPEN_EXISTING, FILE_ATTRIBUTE_NORMAL, nullptr));
                }
                search_tabs_.push_back(std::move(search_tab));
                const int search_index = static_cast<int>(search_tabs_.size() - 1);
                tabs_.push_back({TabEntry::Kind::kSearch, search_index});
                if (!search_tabs_.back().is_compare)
                {
                    active_search_tab_index_ = static_cast<int>(tabs_.size()) - 1;
                }
                continue;
            }
            const bool reg_file = saved.kind == workspace::PersistedTab::Kind::kRegFile;
            if (!reg_file && (saved.registry_mode < static_cast<int>(RegistryMode::kLocal) ||
                              saved.registry_mode > static_cast<int>(RegistryMode::kOffline)))
            {
                continue;
            }
            if (label.empty())
            {
                label = reg_file ? win32ui::FileName(saved.source_path) : util::Tr(L"Local Registry");
            }
            TCITEMW item = {};
            item.mask = TCIF_TEXT;
            item.pszText = label.data();
            if (TabCtrl_InsertItem(tab_, TabCtrl_GetItemCount(tab_), &item) < 0)
            {
                continue;
            }
            TabEntry entry;
            if (reg_file)
            {
                entry.kind = TabEntry::Kind::kRegFile;
                entry.reg_file_path = std::move(saved.source_path);
                entry.reg_file_label = std::move(label);
            }
            else
            {
                entry.kind = TabEntry::Kind::kRegistry;
                entry.registry_mode = static_cast<RegistryMode>(saved.registry_mode);
                entry.registry_view = entry.registry_mode == RegistryMode::kLocal && win32::HasAlternateView() ? static_cast<REGSAM>(saved.registry_view) & win32::kAlternateRegistryView : 0;
                if (entry.registry_mode == RegistryMode::kOffline)
                {
                    entry.offline_path = std::move(saved.source_path);
                }
                entry.remote_machine = std::move(saved.remote_machine);
            }
            if (keep_tree_state)
            {
                entry.selected_path = std::move(saved.selected_path);
                entry.selected_values = std::move(saved.selected_values);
                entry.selected_link = saved.selected_link;
                entry.value_top_index = saved.value_top_index;
                entry.expanded_paths = std::move(saved.expanded_paths);
            }
            tabs_.push_back(std::move(entry));
        }
    }

    if (tabs_.empty())
    {
        TCITEMW item = {};
        item.mask = TCIF_TEXT;
        item.pszText = const_cast<wchar_t*>(util::Tr(L"Local Registry"));
        TabCtrl_InsertItem(tab_, 0, &item);
        tabs_.emplace_back();
        active_index = 0;
    }

    int count = TabCtrl_GetItemCount(tab_);
    if (count > 0)
    {
        const int sel = std::clamp(active_index, 0, count - 1);
        TabCtrl_SetCurSel(tab_, sel);
        if (IsTabKind(sel, TabEntry::Kind::kSearch))
        {
            active_search_tab_index_ = sel;
        }
    }
    RefreshRegistryTabLabels();
}

bool MainWindow::Impl::SaveTabs()
{
    return !workspace_owner_ || SaveTabState(TabsCachePath(), settings_.save_tab_kinds);
}

int MainWindow::Impl::TabSaveKind(const TabEntry& entry) const
{
    if (entry.kind == TabEntry::Kind::kRegFile)
    {
        return workspace::kSaveTabsRegFile;
    }
    if (entry.kind == TabEntry::Kind::kSearch)
    {
        const size_t index = static_cast<size_t>(entry.search_index);
        return entry.search_index >= 0 && index < search_tabs_.size() && search_tabs_[index].is_compare
                   ? workspace::kSaveTabsCompare
                   : workspace::kSaveTabsSearch;
    }
    return entry.registry_mode == RegistryMode::kOffline  ? workspace::kSaveTabsOffline
           : entry.registry_mode == RegistryMode::kRemote ? workspace::kSaveTabsRemote
                                                          : workspace::kSaveTabsLocal;
}

bool MainWindow::Impl::SaveTabState(const std::wstring& path, int kinds)
{
    if (!tab_ || path.empty())
    {
        return true;
    }
    for (int index = 0; index < static_cast<int>(tabs_.size()); ++index)
    {
        CaptureRegistryTabState(index, true);
    }
    std::wstring folder = util::GetCacheFolder();
    if (folder.empty())
    {
        return false;
    }
    const workspace::StateLock lock(folder);
    if (!lock.owned())
    {
        return false;
    }

    const bool session = path != TabsCachePath();
    workspace::TabState previous;
    std::wstring error;
    if (!workspace::LoadTabs(path, &previous, &error) && !error.empty())
    {
        return false;
    }
    std::unordered_set<std::wstring> reserved_files;
    for (const SearchTab& tab : search_tabs_)
    {
        if (!tab.cache_file.empty())
        {
            reserved_files.insert(win32ui::ToLower(tab.cache_file));
        }
    }
    workspace::TabState state;
    if (session)
    {
        state.remote_services = pending_remote_services_;
        for (const auto& tab : tabs_)
        {
            if (!tab.session || !tab.session->remote_service_start_type)
            {
                continue;
            }
            const auto& machine = tab.session->remote_machine;
            if (std::ranges::none_of(state.remote_services, [&](const auto& service) { return win32ui::EqualsInsensitive(service.first, machine); }))
            {
                state.remote_services.emplace_back(machine, *tab.session->remote_service_start_type);
            }
        }
    }
    struct StagedResults
    {
        std::vector<std::wstring> files;
        ~StagedResults()
        {
            for (const auto& file : files)
            {
                DeleteFileW(file.c_str());
            }
        }
    } staged;
    staged.files.reserve(search_tabs_.size());
    int active_index = TabCtrl_GetCurSel(tab_);
    int tab_count = TabCtrl_GetItemCount(tab_);
    for (int i = 0; i < tab_count; ++i)
    {
        if (static_cast<size_t>(i) >= tabs_.size())
        {
            break;
        }
        const auto& entry = tabs_[static_cast<size_t>(i)];
        const int entry_kind = TabSaveKind(entry);
        if ((kinds & entry_kind) == 0)
        {
            continue;
        }
        wchar_t text[256] = {};
        TCITEMW item = {};
        item.mask = TCIF_TEXT;
        item.pszText = text;
        item.cchTextMax = static_cast<int>(_countof(text));
        workspace::PersistedTab saved;
        if (TabCtrl_GetItem(tab_, i, &item) && item.pszText)
        {
            saved.label = item.pszText;
        }
        if (entry.kind == TabEntry::Kind::kSearch)
        {
            int search_index = entry.search_index;
            if (search_index < 0 || static_cast<size_t>(search_index) >= search_tabs_.size())
            {
                continue;
            }
            SearchTab& search_tab = search_tabs_[static_cast<size_t>(search_index)];
            const auto& original = search_tab.cache_file;
            const bool update = !original.empty() && !search_tab.pending_changes.empty();
            std::wstring& file = search_tab.is_compare ? saved.compare_cache_file : saved.search_cache_file;
            if (!original.empty() && !update && original.starts_with(L"session_") == session)
            {
                if (!search_tab.cache_reader && win32ui::IsMissing(SearchTabCachePath(original).c_str()))
                {
                    return false;
                }
                file = original;
            }
            else
            {
                file = session ? L"session_" : L"";
                file += search_tab.is_compare ? L"compare_" : L"search_";
                file += win32ui::RandomFileSuffix(L".tsv");
                std::wstring destination = SearchTabCachePath(file);
                if (GetFileAttributesW(destination.c_str()) != INVALID_FILE_ATTRIBUTES || GetLastError() != ERROR_FILE_NOT_FOUND)
                {
                    return false;
                }
                bool written;
                if (update)
                {
                    const auto cache_path = SearchTabCachePath(original);
                    search::ResultBatch rows;
                    if (!search::LoadResults(cache_path, &rows, &error) && (!error.empty() || win32ui::IsMissing(cache_path.c_str())))
                    {
                        return false;
                    }
                    for (const auto& change : search_tab.pending_changes)
                    {
                        search_tab.ApplyValueChange(rows, change);
                    }
                    written = search::SaveResults(destination, rows);
                }
                else if (!original.empty())
                {
                    written = CopyFileW(SearchTabCachePath(original).c_str(), destination.c_str(), TRUE) != FALSE;
                }
                else
                {
                    written = search_tab.is_compare ? search::compare::SaveRows(destination, search_tab.compare_rows)
                                                    : search::SaveResults(destination, search_tab.results);
                }
                if (!written)
                {
                    return false;
                }
                staged.files.push_back(std::move(destination));
            }
            reserved_files.insert(win32ui::ToLower(file));
            if (saved.label.empty())
            {
                saved.label = search_tab.label;
            }
            saved.kind = workspace::PersistedTab::Kind::kSearch;
            saved.is_compare = search_tab.is_compare;
            saved.incomplete = search_tab.incomplete;
            saved.compare_filter = static_cast<int>(search_tab.compare_filter);
            for (const search::Source& source : search_tab.sources)
            {
                saved.source_kinds.push_back(static_cast<int>(source.kind));
                saved.source_names.push_back(source.name);
                saved.source_views.push_back(static_cast<int>(source.view));
            }
        }
        else
        {
            saved.selected_path = entry.selected_path;
            saved.selected_values = entry.selected_values;
            saved.selected_link = entry.selected_link;
            saved.value_top_index = entry.value_top_index;
            saved.expanded_paths = entry.expanded_paths;
            if (entry.kind == TabEntry::Kind::kRegFile)
            {
                if (entry.reg_file_path.empty())
                {
                    continue;
                }
                saved.kind = workspace::PersistedTab::Kind::kRegFile;
                saved.source_path = entry.reg_file_path;
                if (saved.label.empty())
                {
                    saved.label = entry.reg_file_label;
                }
            }
            else
            {
                if (saved.label.empty())
                {
                    saved.label = entry.registry_mode == RegistryMode::kLocal ? LocalRegistryTabLabel(i) : util::Tr(L"Local Registry");
                }
                saved.registry_mode = static_cast<int>(entry.registry_mode);
                saved.registry_view = static_cast<int>(entry.registry_view);
                saved.source_path = entry.offline_path;
                saved.remote_machine = entry.remote_machine;
                // paths relative to the hive survive a changed mount name
                if (entry.registry_mode == RegistryMode::kOffline && entry.session && entry.session->mode == RegistryMode::kOffline && !entry.session->roots.empty())
                {
                    const std::wstring prefix = OfflineTreePrefix(*entry.session);
                    auto relative = [&prefix](std::wstring& path) {
                        if (win32ui::EqualsInsensitive(path, prefix) || win32ui::StartsWithInsensitive(path, prefix + L"\\"))
                        {
                            path = path.size() == prefix.size() ? L"\\" : path.substr(prefix.size());
                        }
                    };
                    relative(saved.selected_path);
                    std::for_each(saved.expanded_paths.begin(), saved.expanded_paths.end(), relative);
                }
            }
        }
        if (i == active_index)
        {
            state.active_index = static_cast<int>(state.tabs.size());
        }
        state.tabs.push_back(std::move(saved));
    }
    if (!workspace::SaveTabs(path, state))
    {
        return false;
    }
    staged.files.clear();

    if (ReserveTabFiles(folder, path, &reserved_files))
    {
        for (const wchar_t* pattern : {L"search_*.tsv", L"compare_*.tsv", L"session_*.tsv"})
        {
            DeleteCacheFiles(folder, pattern, reserved_files);
        }
    }
    return true;
}

std::wstring MainWindow::Impl::CommentsPath()
{
    return util::GetAppDataFolder(L"comments.jsonc");
}

std::wstring MainWindow::Impl::CommentKeyPath(const RegistryNode& node)
{
    if (RegistryStore::IsOfflineRoot(node.root))
    {
        return node.subkey;
    }
    return registry_path::JoinSubkey(node.root_name.empty() ? registry_path::RootName(node.root) : node.root_name, node.subkey);
}

changes::CommentRoot MainWindow::Impl::CommentSource(const search::Source& source, HKEY root) const
{
    switch (source.kind)
    {
    case search::Source::Kind::kRemote:
        return {L"remote:" + StripMachinePrefix(source.name)};
    case search::Source::Kind::kOffline:
        {
            if (!root)
            {
                root = browse_.current_node()->root;
            }
            for (const auto& tab : tabs_)
            {
                if (!tab.session || tab.session->mode != RegistryMode::kOffline)
                {
                    continue;
                }
                const auto& roots = tab.session->roots;
                const auto found = std::ranges::find(roots, root, &RegistryRootEntry::root);
                if (found != roots.end())
                {
                    return {L"offline:" + tab.session->offline_root_paths[found - roots.begin()], found->path_name};
                }
            }
            return {L"offline:" + source.name};
        }
    case search::Source::Kind::kRegFile:
        return {L"regfile:" + source.name};
    default:
        return {source.view == win32::kAlternateRegistryView ? L"32" : L""};
    }
}

bool MainWindow::Impl::ImportCommentsFromFile(const std::wstring& path, size_t* imported, std::wstring* error)
{
    std::wstring content;
    std::vector<changes::CommentRule> rules;
    if (const DWORD code = win32ui::ReadTextFile(path.c_str(), &content, util::kMaxCommentFileBytes); code != ERROR_SUCCESS)
    {
        if (error)
        {
            *error = win32ui::FileReadErrorText(code);
        }
        return false;
    }
    if (!changes::ParseComments(content, &rules, error))
    {
        return false;
    }
    *imported = rules.size();
    auto previous = value_comments_;
    value_comments_.Merge(rules);
    if (!SaveComments(previous))
    {
        if (!pending_comments_)
        {
            pending_comments_.emplace().base = std::move(previous);
        }
        ui::ShowError(hwnd_, util::Tr(L"Comments were imported but couldn't be saved."));
    }
    RefreshValueListComments();
    return true;
}

void MainWindow::Impl::RefreshValueListComments()
{
    if (!browse_.current_node())
    {
        return;
    }
    const bool changed = ApplyValueComments(&browse_.values().rows());
    if (changed)
    {
        browse_.values().InvalidateFilterCache();
    }
    if (browse_.values().HasFilter())
    {
        browse_.values().RebuildFilter();
    }
    else if (changed && browse_.values().hwnd())
    {
        RedrawWindow(browse_.values().hwnd(), nullptr, nullptr, RDW_INVALIDATE | RDW_NOERASE);
    }
}

bool MainWindow::Impl::ApplyValueComments(std::vector<ListRow>* rows) const
{
    const std::wstring path = CommentKeyPath(*browse_.current_node());
    const auto owner = std::ranges::find(tabs_, &browse_.tree(), &TabEntry::tree);
    const auto source = CommentSource(owner == tabs_.end() ? CurrentTabSource() : TabSource(*owner));
    const bool key_rules = value_comments_.HasKeyRules() || default_comments_.HasKeyRules();
    bool changed = false;
    for (auto& row : *rows)
    {
        std::wstring display;
        if (row.kind == rowkind::kValue)
        {
            display =
                FormatCommentDisplay(changes::ResolveComment(value_comments_, default_comments_, {path, row.extra, row.value_type, row.value_data_size, false, source})
                                         .rule.text);
        }
        else if (row.kind == rowkind::kKey && !row.extra.empty() && key_rules)
        {
            display = FormatCommentDisplay(
                changes::ResolveComment(value_comments_, default_comments_, {registry_path::JoinSubkey(path, row.extra), {}, 0, 0, true, source})
                    .rule.text
            );
        }
        if (row.comment != display)
        {
            row.comment = std::move(display);
            changed = true;
        }
    }
    if (browse_.columns().SortsBy(kValueColComment))
    {
        SortValueRows(rows, browse_.columns().sort_column, browse_.columns().sort_ascending, browse_.columns().sort_earlier);
        changed = true;
    }
    return changed;
}

bool MainWindow::Impl::EditComments(const std::vector<changes::CommentTarget>& targets, const ValueTarget* selection)
{
    if (targets.empty())
    {
        return false;
    }
    const changes::CommentTarget& first = targets.front();
    const changes::ResolvedComment shown = changes::ResolveComment(value_comments_, default_comments_, first);
    bool same_text = true;
    bool same_type = true;
    bool same_size = true;
    bool can_restore = false;
    for (const changes::CommentTarget& target : targets)
    {
        const changes::ResolvedComment resolved = changes::ResolveComment(value_comments_, default_comments_, target);
        same_text = same_text && resolved.rule.text == shown.rule.text;
        same_type = same_type && target.type == first.type;
        same_size = same_size && target.data_size == first.data_size;
        can_restore = can_restore || (resolved.user && default_comments_.Match(target));
    }

    const bool edits_rule = same_text && shown.user;
    const changes::CommentRule value_rule = changes::ValueRule(first);
    const bool broad =
        edits_rule && (shown.rule.key_scope != value_rule.key_scope || shown.rule.type != value_rule.type ||
                       shown.rule.data_size || !win32ui::EqualsInsensitive(shown.rule.key_path, value_rule.key_path));
    editors::CommentRequest request;
    request.key = first.key;
    request.text = same_text ? shown.rule.text : std::wstring();
    request.scope.key_path = registry_path::DisplayName(first.mounted_path.empty() ? first.path : first.mounted_path);
    const auto selected_path = request.scope.key_path;
    const auto session = selection ? selection->session.lock() : session_;
    if (broad)
    {
        request.scope.rule = true;
        request.scope.same_type = shown.rule.type.has_value();
        request.scope.same_size = shown.rule.data_size.has_value();
        request.scope.in_key = shown.rule.key_scope != changes::CommentKeyScope::kAny;
        request.scope.include_subkeys = shown.rule.key_scope == changes::CommentKeyScope::kRecursive;
        if (shown.rule.key_scope == changes::CommentKeyScope::kRecursive)
        {
            request.scope.key_path = registry_path::DisplayName(shown.rule.key_path);
        }
    }
    request.name = L"\"" + (first.name.empty() ? std::wstring(util::Tr(L"(Default)")) : registry_path::DisplayName(first.name)) + L"\"";
    request.type = same_type ? value_format::TypeName(first.type) : util::Tr(L"Different types");
    request.size = same_size ? value_format::ByteCount(static_cast<size_t>(first.data_size))
                             : util::Tr(L"Different lengths");
    request.multiple = targets.size() > 1;
    request.can_restore = can_restore;
    editors::CommentResult result;
    while (editors::EditComment(hwnd_, request, &result))
    {
        if (selection && !EnsureSameTarget(*selection))
        {
            return false;
        }
        auto saved = value_comments_;
        const std::wstring text = win32ui::IsBlank(result.text) ? std::wstring() : result.text;
        std::vector<changes::CommentRule> updates;
        for (const changes::CommentTarget& target : targets)
        {
            if (result.restore_default)
            {
                if (const auto* rule = value_comments_.Match(target))
                {
                    value_comments_.Erase(*rule);
                }
                continue;
            }
            changes::CommentRule rule = changes::ValueRule(target);
            if (result.scope.rule)
            {
                value_comments_.Erase(rule);
                if (broad && targets.size() == 1)
                {
                    value_comments_.Erase(shown.rule);
                }
                rule.type = result.scope.same_type ? std::optional<DWORD>(target.type) : std::nullopt;
                rule.data_size = result.scope.same_size ? std::optional<uint64_t>(target.data_size) : std::nullopt;
                rule.key_path = result.scope.in_key ? win32ui::TrimWhitespace(result.scope.key_path) : std::wstring();
                rule.key_scope = rule.key_path.empty()          ? changes::CommentKeyScope::kAny
                                 : result.scope.include_subkeys ? changes::CommentKeyScope::kRecursive
                                                                : changes::CommentKeyScope::kExact;
                if (rule.key_scope != changes::CommentKeyScope::kExact)
                {
                    rule.source.clear();
                }
                else if (result.scope.key_path == selected_path)
                {
                    rule.key_path = target.path;
                }
                else if (!target.mounted_path.empty())
                {
                    for (size_t i = 0; i < session->offline_root_paths.size(); ++i)
                    {
                        const auto& mount = session->roots[i].path_name;
                        if (registry_path::HasComponentPrefix(rule.key_path, mount))
                        {
                            rule.source = L"offline:" + session->offline_root_paths[i];
                            rule.key_path.erase(0, mount.size() + 1);
                            break;
                        }
                    }
                }
            }
            rule.text = text;
            if (text.empty() && !default_comments_.Match(target))
            {
                value_comments_.Erase(rule);
            }
            else
            {
                updates.push_back(std::move(rule));
            }
        }
        if (!updates.empty())
        {
            value_comments_.Merge(updates);
        }
        if (SaveComments(saved))
        {
            if (selection && !selection->tab_id)
            {
                RefreshValueTarget(*selection);
            }
            else
            {
                RefreshValueListComments();
            }
            return true;
        }
        value_comments_ = std::move(saved);
        request.text = std::move(result.text);
        request.scope = std::move(result.scope);
        ui::ShowError(hwnd_, util::Tr(L"The comment couldn't be saved."));
    }
    return false;
}

void MainWindow::Impl::ReportFileError(const std::wstring& path, const std::wstring& reason, const wchar_t* headline)
{
    std::wstring text = headline ? headline : util::Tr(L"RegKit couldn't read this file and didn't use it.");
    if (!path.empty())
    {
        text.append(L"\n").append(path);
    }
    if (!reason.empty())
    {
        text.append(L"\n").append(reason);
    }
    file_errors_.push_back(std::move(text));
    PostFileErrors();
}

void MainWindow::Impl::PostFileErrors()
{
    if (!file_errors_.empty() && !file_errors_posted_ && hwnd_ && deferred_startup_complete_)
    {
        file_errors_posted_ = PostMessageW(hwnd_, frame::message_id::kShowFileErrors, 0, 0) != FALSE;
    }
}

void MainWindow::Impl::ShowFileErrors()
{
    while (!file_errors_.empty())
    {
        const std::wstring error = std::move(file_errors_.front());
        file_errors_.erase(file_errors_.begin());
        ui::ShowError(hwnd_, error);
    }
    file_errors_posted_ = false;
}

workspace::DialogState MainWindow::Impl::LoadDialogState()
{
    std::wstring error;
    workspace::DialogState state = workspace::LoadDialogState(&error);
    if (!error.empty())
    {
        ReportFileError(workspace::DialogStatePath(), error);
    }
    return state;
}

void MainWindow::Impl::LoadSettings()
{
    const auto& startup = LoadStartupSettings();
    if (!startup.loaded)
    {
        if (!startup.error.empty())
        {
            ReportFileError(SettingsPath(), startup.error);
        }
        return;
    }
    settings_ = startup.settings;
    saved_settings_ = settings_;
    util::SetCurrentUserFollowsShell(settings_.hkcu_follows_shell_user);
    win32ui::SetAutoCompleteEnabled(settings_.autocomplete);
    win32ui::ParseThemeMode(settings_.theme_mode, &theme_mode_);
    if (!IsKnownIconSetName(settings_.icon_set))
    {
        settings_.icon_set = kIconSetPhosphor;
    }
    if (!settings_.font_face.empty())
    {
        wcsncpy_s(custom_font_.lfFaceName, settings_.font_face.c_str(), _TRUNCATE);
    }
    if (settings_.font_size > 0)
    {
        custom_font_.lfHeight = win32ui::FontHeight(settings_.font_size);
    }
    custom_font_.lfWeight = settings_.font_weight;
    custom_font_.lfItalic = settings_.font_italic ? TRUE : FALSE;
    recent_trace_paths_.Assign(std::move(settings_.recent_traces));
    recent_default_paths_.Assign(std::move(settings_.recent_defaults));
}

workspace::Settings MainWindow::Impl::CurrentSettings() const
{
    workspace::Settings settings = settings_;
    RECT normal = {};
    bool maximized = false;
    if (IsWindow(hwnd_) && win32ui::CaptureNormalRect(hwnd_, &normal, &maximized))
    {
        settings.window_x = normal.left;
        settings.window_y = normal.top;
        settings.window_width = normal.right - normal.left;
        settings.window_height = normal.bottom - normal.top;
        settings.window_dpi = static_cast<int>(win32ui::DpiForWindow(hwnd_));
        settings.window_maximized = maximized;
    }
    settings.theme_mode = win32ui::ThemeModeName(theme_mode_);
    settings.font_face = custom_font_.lfFaceName;
    settings.font_size = win32ui::FontPointSize(custom_font_, 9);
    settings.font_weight = custom_font_.lfWeight;
    settings.font_italic = custom_font_.lfItalic != FALSE;
    settings.recent_traces = recent_trace_paths_.items();
    settings.recent_defaults = recent_default_paths_.items();
    settings.value_column_widths.clear();
    settings.value_column_visible.clear();
    for (const win32ui::ListColumn& column : browse_.columns().items)
    {
        settings.value_column_widths.push_back(column.width_dip);
        settings.value_column_visible.push_back(column.visible);
    }
    return settings;
}

void MainWindow::Impl::SaveSettings(bool report_error)
{
    if (close_.action == CloseAction::kResetSaved)
    {
        return;
    }
    const std::wstring path = SettingsPath();
    const DWORD error = workspace::SaveSettings(path, CurrentSettings(), &saved_settings_);
    if (report_error)
    {
        ui::ReportSaveFailure(hwnd_, path, error);
    }
}
std::wstring MainWindow::Impl::SettingsPath()
{
    return util::GetAppDataFolder(L"settings.ini");
}

std::wstring MainWindow::Impl::TreeStatePath()
{
    return util::GetCacheFolder(L"tree_state.ini");
}

void MainWindow::Impl::StartTreeStateWorker()
{
    if (!workspace_owner_ || !settings_.save_tree_state || tree_state_saver_.running())
    {
        return;
    }
    tree_state_saver_.Start(L"TreeStateSaverThread", std::chrono::seconds(2), [this](const workspace::TreeState& state) {
        workspace::SaveTreeState(TreeStatePath(), state);
    });
}

}
