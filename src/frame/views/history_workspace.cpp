// Copyright (C) 2026 nohuto
// SPDX-License-Identifier: AGPL-3.0-or-later

#include "frame/window_detail.h"
#include "frame/window_impl.h"
#include "registry/value_format.h"
#include "win32/translation.h"

#include <win32ui/dialog/autocomplete.h>
#include <win32ui/gdi/fonts.h>
#include <win32ui/system/error_text.h>
#include <win32ui/system/process_token.h>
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

bool DeleteCacheFile(const std::wstring& path)
{
    if (path.empty() || DeleteFileW(path.c_str()) != 0)
    {
        return true;
    }
    const DWORD error = GetLastError();
    return error == ERROR_FILE_NOT_FOUND || error == ERROR_PATH_NOT_FOUND;
}

bool DeleteCacheFiles(const std::wstring& folder, const wchar_t* pattern_name)
{
    if (folder.empty() || !pattern_name || !*pattern_name)
    {
        return false;
    }
    bool deleted = true;
    const DWORD error = util::ForEachFile(util::JoinPath(folder, pattern_name).c_str(), [&](const WIN32_FIND_DATAW& data) {
        if ((data.dwFileAttributes & FILE_ATTRIBUTE_DIRECTORY) == 0)
        {
            deleted = DeleteCacheFile(util::JoinPath(folder, data.cFileName)) && deleted;
        }
        return true;
    });
    return deleted && (error == ERROR_SUCCESS || error == ERROR_PATH_NOT_FOUND);
}

// instances sharing a cache folder write and clean up the same manifest and result files
class CacheFolderLock
{
  public:
    explicit CacheFolderLock(const std::wstring& folder)
        : mutex_(CreateMutexW(nullptr, FALSE, (L"Local\\RegKit.Cache." + std::to_wstring(std::hash<std::wstring>{}(win32ui::ToLower(folder)))).c_str()))
    {
        // a hung instance must not freeze this one, the write then runs unlocked
        const DWORD wait = mutex_ ? WaitForSingleObject(mutex_.get(), 10000) : WAIT_FAILED;
        owned_ = wait == WAIT_OBJECT_0 || wait == WAIT_ABANDONED;
    }
    ~CacheFolderLock()
    {
        if (owned_)
        {
            ReleaseMutex(mutex_.get());
        }
    }
    CacheFolderLock(const CacheFolderLock&) = delete;
    CacheFolderLock& operator=(const CacheFolderLock&) = delete;

  private:
    win32ui::UniqueHandle mutex_;
    bool owned_ = false;
};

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
    entry.value_name = value_name;
    entry.revert_kind = revert_kind;
    if (revert_value)
    {
        entry.revert_value = *revert_value;
    }
    return entry;
}

void MainWindow::Impl::AppendValueHistoryEntry(const std::wstring& action, const std::wstring& old_data, const std::wstring& new_data, const RegistryNode& node, const std::wstring& value_name, HistoryEntry::RevertKind revert_kind, const RegistryValue* revert_value)
{
    AppendHistoryEntry(ValueHistoryEntry(action, old_data, new_data, node, value_name, revert_kind, revert_value));
}

void MainWindow::Impl::AppendHistoryEntry(HistoryEntry entry)
{
    std::vector<HistoryEntry> entries;
    entries.push_back(std::move(entry));
    AppendHistoryEntries(std::move(entries));
}

std::optional<search::Source> MainWindow::Impl::HistorySource() const
{
    return IsSearchTabSelected() ? std::nullopt : std::optional<search::Source>(CurrentTabSource());
}

void MainWindow::Impl::AppendHistoryEntries(std::vector<HistoryEntry> entries)
{
    AppendHistoryEntries(std::move(entries), HistorySource());
}

void MainWindow::Impl::AppendHistoryEntries(std::vector<HistoryEntry> entries, const std::optional<search::Source>& source)
{
    if (!history_list_ || entries.empty())
    {
        return;
    }
    for (HistoryEntry& entry : entries)
    {
        entry.action = registry_path::DisplayName(entry.action);
        entry.old_data = registry_path::DisplayName(entry.old_data);
        entry.new_data = registry_path::DisplayName(entry.new_data);
        entry.backup_mode = backup_privileges_ != nullptr;
        if (source)
        {
            entry.source_kind = static_cast<int>(source->kind);
            entry.source_name = source->name;
            entry.source_view = source->view;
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
    const search::Source source = CurrentTabSource();
    auto same_source = [&source](const HistoryEntry& candidate) {
        return candidate.source_kind == static_cast<int>(source.kind) && search::SameSource({source.kind, candidate.source_name, candidate.source_view}, source);
    };
    if (entry.source_kind < 0 || IsSearchTabSelected() || !same_source(entry))
    {
        return false;
    }
    auto query_value = [this](const std::wstring& path, const std::wstring& name, RegistryValue* value) {
        RegistryNode node;
        return ResolvePathToNode(path, &node) && RegistryStore::QueryValue(node, name, value);
    };
    if (!changes::PrepareRevert(entry, prepared))
    {
        return false;
    }

    // rows without a source may have changed this tree too
    std::vector<const HistoryEntry*> later_entries;
    later_entries.reserve(change_history_.entries().size());
    for (const HistoryEntry& candidate : change_history_.entries())
    {
        if (candidate.timestamp > entry.timestamp && EqualsInsensitive(candidate.key_path, entry.key_path) &&
            (candidate.source_kind < 0 || same_source(candidate)))
        {
            later_entries.push_back(&candidate);
        }
    }
    std::stable_sort(
        later_entries.begin(),
        later_entries.end(),
        [](const HistoryEntry* left, const HistoryEntry* right) { return left->timestamp < right->timestamp; }
    );
    const bool deleted = StartsWithInsensitive(entry.action, L"Delete value ");
    for (const HistoryEntry* candidate : later_entries)
    {
        if (StartsWithInsensitive(candidate->action, L"Rename value "))
        {
            if (EqualsInsensitive(candidate->old_data, prepared->value_name))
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
            else if (EqualsInsensitive(candidate->value_name, prepared->value_name))
            {
                return false;
            }
        }
        else if (candidate->revert_kind == HistoryEntry::RevertKind::kDeleteValue && EqualsInsensitive(candidate->value_name, prepared->value_name))
        {
            return false;
        }
    }
    if (prepared->revert_kind == HistoryEntry::RevertKind::kSetValue)
    {
        prepared->revert_value.name = prepared->value_name;
        return true;
    }

    RegistryValue current;
    return query_value(prepared->key_path, prepared->value_name, &current);
}

bool MainWindow::Impl::OpenHistoryTarget(const HistoryEntry& entry)
{
    if (entry.key_path.empty())
    {
        return false;
    }
    // rows without a source open in the local registry
    search::Source source;
    if (entry.source_kind >= 0)
    {
        source = {ToSourceKind(entry.source_kind), entry.source_name, entry.source_view};
    }
    if (OpenSourceEntry(source, entry.key_path, entry.value_name, false))
    {
        return true;
    }
    std::wstring nearest;
    return FindSourceTab(source) >= 0 && FindNearestExistingPath(entry.key_path, &nearest) && !nearest.empty() && OpenSourceEntry(source, nearest, L"", false);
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
    if (util::IsProcessPrivileged() &&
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
    bool ok = false;
    HistoryEntry revert_entry;
    RegistryValue current;
    is_replaying_ = true;
    switch (prepared.revert_kind)
    {
    case HistoryEntry::RevertKind::kSetValue:
        {
            RegistryNode node;
            if (ResolvePathToNode(prepared.key_path, &node))
            {
                // a value that can be set but not read logs empty old data like a missing one
                revert_entry.old_data = RegistryStore::QueryValue(node, prepared.revert_value.name, &current) ? data_text(current) : std::wstring();
                ok = RegistryStore::SetValue(node, prepared.revert_value.name, prepared.revert_value.type, prepared.revert_value.data);
                revert_entry.new_data = data_text(prepared.revert_value);
            }
            break;
        }
    case HistoryEntry::RevertKind::kDeleteValue:
        {
            RegistryNode node;
            if (ResolvePathToNode(prepared.key_path, &node))
            {
                revert_entry.old_data = RegistryStore::QueryValue(node, prepared.value_name, &current) ? data_text(current) : std::wstring();
                ok = RegistryStore::DeleteValue(node, prepared.value_name);
            }
            break;
        }
    default:
        break;
    }
    is_replaying_ = false;

    if (!ok)
    {
        ui::ShowError(hwnd_, util::Tr(L"Failed to revert history entry."));
        return false;
    }

    MarkOfflineDirty();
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

bool MainWindow::Impl::AppendHistoryCache(const std::vector<HistoryEntry>& entries)
{
    if (HistoryStaysInMemory() || history_unreadable_ || entries.empty())
    {
        return true;
    }
    if (changes::AppendHistoryFile(HistoryCachePath(), entries))
    {
        history_cache_failed_ = false;
        return true;
    }
    if (!history_cache_failed_)
    {
        history_cache_failed_ = true;
        ui::ShowError(hwnd_, util::Tr(L"The history couldn't be written to disk. It is "
                                      L"kept for this session only."));
    }
    return false;
}

std::wstring MainWindow::Impl::HistoryCachePath()
{
    std::wstring folder = util::GetCacheFolder();
    if (folder.empty())
    {
        return L"";
    }
    return util::JoinPath(folder, L"history.tsv");
}

std::wstring MainWindow::Impl::TabsCachePath()
{
    std::wstring folder = util::GetCacheFolder();
    if (folder.empty())
    {
        return L"";
    }
    return util::JoinPath(folder, L"tabs.ini");
}

std::wstring MainWindow::Impl::SessionCachePath()
{
    std::wstring folder = util::GetCacheFolder();
    if (folder.empty())
    {
        return L"";
    }
    return util::JoinPath(folder, L"session.ini");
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
    return util::JoinPath(folder, file);
}

bool MainWindow::Impl::EnsureSearchTabResultsLoaded(int search_index)
{
    if (search_index < 0 || static_cast<size_t>(search_index) >= search_tabs_.size())
    {
        return false;
    }
    SearchTab& tab = search_tabs_[static_cast<size_t>(search_index)];
    if (tab.results_loaded)
    {
        return true;
    }
    tab.last_ui_count = 0;
    if (tab.is_compare)
    {
        if (!tab.compare_cache_file.empty())
        {
            std::wstring error;
            const std::wstring path = SearchTabCachePath(tab.compare_cache_file);
            // an unread file stays as saved, an empty list would replace it on exit
            if (!search::compare::LoadRows(path, &tab.compare_rows, &error) && !error.empty())
            {
                ReportFileError(path, error);
                return true;
            }
        }
        tab.results_loaded = true;
        return true;
    }
    if (tab.cache_file.empty())
    {
        tab.results_loaded = true;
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
    // loads run in submit order, an older load still pending was superseded before its post went through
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
    for (auto& row : tab.results)
    {
        row.row_id = tab.next_row_id++;
    }
    tab.sort_dirty = false;
    tab.results_loaded = true;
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
    const CacheFolderLock lock(folder);
    bool cleared = true;
    for (const std::wstring& path : {TabsCachePath(), SessionCachePath()})
    {
        cleared = DeleteCacheFile(path) && cleared;
    }
    for (const wchar_t* pattern_name : {L"search_*.tsv", L"compare_*.tsv"})
    {
        cleared = DeleteCacheFiles(folder, pattern_name) && cleared;
    }
    return cleared;
}

bool MainWindow::Impl::ClearCache(CacheKind kind)
{
    bool cleared = true;
    const bool all = kind == CacheKind::kAll;
    const std::wstring folder = util::GetCacheFolder();
    if (folder.empty())
    {
        return false;
    }
    if (all || kind == CacheKind::kTabs)
    {
        cleared = ClearTabsCache() && cleared;
    }
    if (all || kind == CacheKind::kHistory)
    {
        ClearHistoryItems(false);
        history_cache_failed_ = false;
        const bool deleted = DeleteCacheFile(HistoryCachePath());
        history_unreadable_ = history_unreadable_ && !deleted;
        cleared = deleted && cleared;
    }
    if (all || kind == CacheKind::kSearchHistory)
    {
        cleared = DeleteCacheFile(util::JoinPath(folder, L"search_history.txt")) && cleared;
    }
    if (all || kind == CacheKind::kDialogState)
    {
        cleared = DeleteCacheFile(util::JoinPath(folder, L"dialog_state.ini")) && cleared;
    }
    if (all || kind == CacheKind::kTreeState)
    {
        KillTimer(hwnd_, kTreeStateTimerId);
        tree_state_saver_.Stop();
        cleared = DeleteCacheFile(TreeStatePath()) && cleared;
    }
    if (all || kind == CacheKind::kTemporary)
    {
        cleared = DeleteCacheFiles(folder, L"export_*.reg") && cleared;
    }
    if (all)
    {
        const CacheFolderLock lock(folder);
        cleared = DeleteCacheFiles(folder, L"*") && cleared;
    }
    return cleared;
}

void MainWindow::Impl::LoadTabs()
{
    if (!tab_)
    {
        return;
    }
    tabs_.clear();
    search_tabs_.clear();
    active_search_tab_index_ = -1;
    TabCtrl_DeleteAllItems(tab_);

    int active_index = 0;
    bool loaded = false;
    const bool restore_session = win32::RestoreSessionRequested();
    const std::wstring session_path = SessionCachePath();
    workspace::TabState state;
    bool keep_tree_state = settings_.save_tree_state;
    std::wstring error;
    if (restore_session && workspace::LoadTabs(session_path, &state, &error))
    {
        loaded = true;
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
            loaded = workspace::LoadTabs(TabsCachePath(), &state, &error);
            if (!error.empty())
            {
                ReportFileError(TabsCachePath(), error);
            }
        }
    }
    auto restore_tree_state = [keep_tree_state](TabEntry* entry, workspace::PersistedTab* saved) {
        if (!keep_tree_state)
        {
            return;
        }
        entry->selected_path = std::move(saved->selected_path);
        entry->selected_values = std::move(saved->selected_values);
        entry->value_top_index = saved->value_top_index;
        entry->expanded_paths = std::move(saved->expanded_paths);
    };
    if (loaded)
    {
        active_index = state.active_index;
        std::unordered_set<std::wstring> restored_files;
        for (workspace::PersistedTab& saved : state.tabs)
        {
            std::wstring label = std::move(saved.label);
            if (saved.kind == workspace::PersistedTab::Kind::kSearch)
            {
                SearchTab search_tab;
                // preview and sort results find their tab by generation, row ids repeat across tabs
                search_tab.generation = ++search_generation_;
                search_tab.label = label.empty() ? util::Tr(L"Find") : std::move(label);
                search_tab.cache_file = std::move(saved.search_cache_file);
                search_tab.compare_cache_file = std::move(saved.compare_cache_file);
                // only names the cleanup owns, one tab per file
                for (const auto& [name, prefix] : {std::pair{&search_tab.cache_file, L"search_"}, std::pair{&search_tab.compare_cache_file, L"compare_"}})
                {
                    if (!name->empty() && (!name->starts_with(prefix) || !name->ends_with(L".tsv") || !restored_files.insert(ToLower(*name)).second))
                    {
                        name->clear();
                    }
                }
                search_tab.is_compare = saved.is_compare;
                if (saved.compare_filter >= 0 &&
                    saved.compare_filter <= static_cast<int>(search::compare::RowFilter::kAll))
                {
                    search_tab.compare_filter = static_cast<search::compare::RowFilter>(saved.compare_filter);
                }
                search_tab.results_loaded =
                    search_tab.is_compare ? search_tab.compare_cache_file.empty() : search_tab.cache_file.empty();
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
                TCITEMW item = {};
                item.mask = TCIF_TEXT;
                item.pszText = search_tab.label.data();
                if (TabCtrl_InsertItem(tab_, TabCtrl_GetItemCount(tab_), &item) < 0)
                {
                    continue;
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
            if (saved.kind == workspace::PersistedTab::Kind::kRegFile)
            {
                if (label.empty())
                {
                    label = util::FileName(saved.source_path);
                }
                TCITEMW item = {};
                item.mask = TCIF_TEXT;
                item.pszText = label.data();
                if (TabCtrl_InsertItem(tab_, TabCtrl_GetItemCount(tab_), &item) < 0)
                {
                    continue;
                }
                TabEntry entry;
                entry.kind = TabEntry::Kind::kRegFile;
                entry.reg_file_path = std::move(saved.source_path);
                entry.reg_file_label = label;
                restore_tree_state(&entry, &saved);
                tabs_.push_back(std::move(entry));
                continue;
            }
            if (saved.registry_mode < static_cast<int>(RegistryMode::kLocal) || saved.registry_mode > static_cast<int>(RegistryMode::kOffline))
            {
                continue;
            }
            if (label.empty())
            {
                label = util::Tr(L"Local Registry");
            }
            TCITEMW item = {};
            item.mask = TCIF_TEXT;
            item.pszText = label.data();
            if (TabCtrl_InsertItem(tab_, TabCtrl_GetItemCount(tab_), &item) < 0)
            {
                continue;
            }
            TabEntry entry;
            entry.kind = TabEntry::Kind::kRegistry;
            entry.registry_mode = static_cast<RegistryMode>(saved.registry_mode);
            entry.registry_view = entry.registry_mode == RegistryMode::kLocal && win32::HasAlternateView() ? static_cast<REGSAM>(saved.registry_view) & win32::kAlternateRegistryView : 0;
            entry.offline_path =
                entry.registry_mode == RegistryMode::kOffline ? std::move(saved.source_path) : std::wstring();
            entry.remote_machine = std::move(saved.remote_machine);
            restore_tree_state(&entry, &saved);
            tabs_.push_back(std::move(entry));
        }
    }

    if (!loaded || tabs_.empty())
    {
        TCITEMW item = {};
        item.mask = TCIF_TEXT;
        item.pszText = const_cast<wchar_t*>(util::Tr(L"Local Registry"));
        TabCtrl_InsertItem(tab_, 0, &item);
        TabEntry entry;
        entry.kind = TabEntry::Kind::kRegistry;
        entry.registry_mode = RegistryMode::kLocal;
        tabs_.push_back(std::move(entry));
        active_index = 0;
    }

    int count = TabCtrl_GetItemCount(tab_);
    if (count > 0)
    {
        int sel = ClampValue(active_index, 0, count - 1);
        TabCtrl_SetCurSel(tab_, sel);
        if (IsSearchTabIndex(sel))
        {
            active_search_tab_index_ = sel;
        }
    }
    RefreshRegistryTabLabels();
}

bool MainWindow::Impl::SaveTabs()
{
    return SaveTabState(TabsCachePath(), settings_.save_tab_kinds);
}

bool MainWindow::Impl::SaveSessionTabs()
{
    return SaveTabState(SessionCachePath(), workspace::kSaveTabsAll);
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
    const CacheFolderLock lock(folder);

    std::unordered_set<std::wstring> referenced_files;
    std::unordered_set<std::wstring> reserved_files;
    for (const auto& search_tab : search_tabs_)
    {
        for (const std::wstring* name : {&search_tab.cache_file, &search_tab.compare_cache_file})
        {
            if (!name->empty())
            {
                reserved_files.insert(*name);
            }
        }
    }
    workspace::TabState state;
    bool saved_all = true;
    int active_index = TabCtrl_GetCurSel(tab_);
    int saved_active_index = -1;

    int search_file_index = 0;
    int tab_count = TabCtrl_GetItemCount(tab_);
    int saved_index = 0;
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
        if (i == active_index)
        {
            saved_active_index = saved_index;
        }
        wchar_t text[256] = {};
        TCITEMW item = {};
        item.mask = TCIF_TEXT;
        item.pszText = text;
        item.cchTextMax = static_cast<int>(_countof(text));
        std::wstring label;
        if (TabCtrl_GetItem(tab_, i, &item))
        {
            label = text;
        }
        if (entry.kind == TabEntry::Kind::kSearch)
        {
            int search_index = entry.search_index;
            if (search_index < 0 || static_cast<size_t>(search_index) >= search_tabs_.size())
            {
                continue;
            }
            SearchTab& search_tab = search_tabs_[static_cast<size_t>(search_index)];
            std::wstring& stored_name = search_tab.is_compare ? search_tab.compare_cache_file : search_tab.cache_file;
            std::wstring file_name = stored_name;
            if (file_name.empty())
            {
                const wchar_t* prefix = search_tab.is_compare ? L"compare_" : L"search_";
                do
                {
                    file_name = prefix + std::to_wstring(search_file_index++) + L".tsv";
                } while (referenced_files.find(file_name) != referenced_files.end() ||
                         reserved_files.find(file_name) != reserved_files.end());
                stored_name = file_name;
                reserved_files.insert(file_name);
            }
            if (search_tab.results_loaded)
            {
                const bool written =
                    search_tab.is_compare
                        ? search::compare::SaveRows(SearchTabCachePath(file_name), search_tab.compare_rows)
                        : search::SaveResults(SearchTabCachePath(file_name), search_tab.results);
                if (!written)
                {
                    saved_all = false;
                    continue;
                }
            }
            referenced_files.insert(file_name);
            if (label.empty())
            {
                label = search_tab.label;
            }
            workspace::PersistedTab saved;
            saved.kind = workspace::PersistedTab::Kind::kSearch;
            saved.label = std::move(label);
            saved.is_compare = search_tab.is_compare;
            saved.compare_filter = static_cast<int>(search_tab.compare_filter);
            for (const search::Source& source : search_tab.sources)
            {
                saved.source_kinds.push_back(static_cast<int>(source.kind));
                saved.source_names.push_back(source.name);
                saved.source_views.push_back(static_cast<int>(source.view));
            }
            if (search_tab.is_compare)
            {
                saved.compare_cache_file = std::move(file_name);
            }
            else
            {
                saved.search_cache_file = std::move(file_name);
            }
            state.tabs.push_back(std::move(saved));
        }
        else if (entry.kind == TabEntry::Kind::kRegFile)
        {
            if (entry.reg_file_path.empty())
            {
                continue;
            }
            workspace::PersistedTab saved;
            saved.kind = workspace::PersistedTab::Kind::kRegFile;
            saved.label = label.empty() ? entry.reg_file_label : std::move(label);
            saved.source_path = entry.reg_file_path;
            saved.selected_path = entry.selected_path;
            saved.selected_values = entry.selected_values;
            saved.value_top_index = entry.value_top_index;
            saved.expanded_paths = entry.expanded_paths;
            state.tabs.push_back(std::move(saved));
        }
        else
        {
            const TabEntry& registry_entry = tabs_[static_cast<size_t>(i)];
            if (label.empty())
            {
                if (registry_entry.registry_mode == RegistryMode::kLocal)
                {
                    label = LocalRegistryTabLabel(i);
                }
                else
                {
                    label = util::Tr(L"Local Registry");
                }
            }
            workspace::PersistedTab saved;
            saved.kind = workspace::PersistedTab::Kind::kRegistry;
            saved.label = std::move(label);
            saved.selected_path = registry_entry.selected_path;
            saved.selected_values = registry_entry.selected_values;
            saved.value_top_index = registry_entry.value_top_index;
            saved.expanded_paths = registry_entry.expanded_paths;
            // stored below the hive so a renamed file or another root name keeps them, restore rebases them
            if (registry_entry.registry_mode == RegistryMode::kOffline && registry_entry.session && !registry_entry.session->offline_roots.empty())
            {
                const std::wstring prefix = OfflineTreePrefix(*registry_entry.session);
                auto relative = [&prefix](std::wstring& path) {
                    if (EqualsInsensitive(path, prefix) || StartsWithInsensitive(path, prefix + L"\\"))
                    {
                        path = path.size() == prefix.size() ? L"\\" : path.substr(prefix.size());
                    }
                };
                relative(saved.selected_path);
                std::for_each(saved.expanded_paths.begin(), saved.expanded_paths.end(), relative);
            }
            saved.registry_mode = static_cast<int>(registry_entry.registry_mode);
            saved.registry_view = static_cast<int>(registry_entry.registry_view);
            saved.source_path = registry_entry.offline_path;
            saved.remote_machine = registry_entry.remote_machine;
            state.tabs.push_back(std::move(saved));
        }
        ++saved_index;
    }
    if (saved_active_index < 0)
    {
        saved_active_index = 0;
    }
    state.active_index = saved_active_index;
    // failed metadata replacement leaves references to old caches
    if (!workspace::SaveTabs(path, state))
    {
        return false;
    }

    for (const auto& search_tab : search_tabs_)
    {
        if (!search_tab.cache_file.empty())
        {
            referenced_files.insert(search_tab.cache_file);
        }
        if (!search_tab.compare_cache_file.empty())
        {
            referenced_files.insert(search_tab.compare_cache_file);
        }
    }
    for (const wchar_t* pattern_name : {L"search_*.tsv", L"compare_*.tsv"})
    {
        util::ForEachFile(util::JoinPath(folder, pattern_name).c_str(), [&](const WIN32_FIND_DATAW& data) {
            if ((data.dwFileAttributes & FILE_ATTRIBUTE_DIRECTORY) == 0 && referenced_files.find(data.cFileName) == referenced_files.end())
            {
                DeleteFileW(util::JoinPath(folder, data.cFileName).c_str());
            }
            return true;
        });
    }
    return saved_all;
}

std::wstring MainWindow::Impl::CommentsPath()
{
    std::wstring folder = util::GetAppDataFolder();
    if (folder.empty())
    {
        return L"";
    }
    return util::JoinPath(folder, L"comments.jsonc");
}

std::wstring MainWindow::Impl::CommentKeyPath(const RegistryNode& node) const
{
    const std::wstring path = registry_path::Build(node);
    return session_->mode == RegistryMode::kRemote && !session_->remote_machine.empty()
               ? L"\\\\" + StripMachinePrefix(session_->remote_machine) + L"\\" + path
               : path;
}

bool MainWindow::Impl::SaveComments() const
{
    if (comments_loaded_)
    {
        return !comments_unreadable_ && value_comments_.Save(CommentsPath());
    }
    // startup has not merged the file yet, append instead of replacing it
    const std::wstring path = CommentsPath();
    changes::ValueComments merged;
    if (!merged.Load(path) && !util::IsMissing(path.c_str()))
    {
        return false;
    }
    merged.Merge(value_comments_.rules());
    return merged.Save(path);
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
    value_comments_.Merge(rules);
    if (!SaveComments())
    {
        ui::ShowError(hwnd_, util::Tr(L"Comments were imported but couldn't be saved."));
    }
    RefreshValueListComments();
    return true;
}

bool MainWindow::Impl::ExportCommentsToFile(const std::wstring& path) const
{
    return value_comments_.Save(path);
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
    // the lookup builds five strings per row
    const bool key_rules = value_comments_.HasKeyRules() || default_comments_.HasKeyRules();
    bool changed = false;
    for (auto& row : *rows)
    {
        std::wstring display;
        if (row.kind == rowkind::kValue)
        {
            display =
                FormatCommentDisplay(changes::ResolveComment(value_comments_, default_comments_, {path, row.extra, row.value_type, row.value_data_size})
                                         .text);
        }
        else if (row.kind == rowkind::kKey && !row.extra.empty() && key_rules)
        {
            display = FormatCommentDisplay(
                changes::ResolveComment(value_comments_, default_comments_, {registry_path::JoinSubkey(path, row.extra), {}, 0, 0, true})
                    .text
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

bool MainWindow::Impl::EditComments(const std::vector<changes::CommentTarget>& targets)
{
    if (targets.empty())
    {
        return false;
    }
    const changes::ValueComments none;
    const changes::CommentTarget& first = targets.front();
    const changes::ResolvedComment shown = changes::ResolveComment(value_comments_, default_comments_, first);
    bool same_text = true;
    bool same_type = true;
    bool same_size = true;
    bool can_restore = false;
    for (const changes::CommentTarget& target : targets)
    {
        const changes::ResolvedComment resolved = changes::ResolveComment(value_comments_, default_comments_, target);
        same_text = same_text && resolved.text == shown.text;
        same_type = same_type && target.type == first.type;
        same_size = same_size && target.data_size == first.data_size;
        can_restore =
            can_restore || (resolved.source == changes::CommentSource::kUser && default_comments_.Match(target));
    }

    const bool edits_rule = same_text && shown.source == changes::CommentSource::kUser;
    const changes::CommentRule value_rule = changes::ValueRule(first);
    const bool broad =
        edits_rule && (shown.rule.key_scope != value_rule.key_scope || shown.rule.type != value_rule.type ||
                       shown.rule.data_size || !util::EqualsInsensitive(shown.rule.key_path, value_rule.key_path));
    editors::CommentRequest request;
    request.key = first.key;
    request.text = same_text ? shown.text : std::wstring();
    request.scope.key_path = first.path;
    if (broad)
    {
        request.scope.rule = true;
        request.scope.same_type = shown.rule.type.has_value();
        request.scope.same_size = shown.rule.data_size.has_value();
        request.scope.in_key = shown.rule.key_scope != changes::CommentKeyScope::kAny;
        request.scope.include_subkeys = shown.rule.key_scope == changes::CommentKeyScope::kRecursive;
        if (request.scope.in_key)
        {
            request.scope.key_path = shown.rule.key_path;
        }
    }
    request.name = L"\"" + (first.name.empty() ? std::wstring(util::Tr(L"(Default)")) : first.name) + L"\"";
    request.type = same_type ? value_format::TypeName(first.type) : util::Tr(L"Different types");
    request.size = same_size ? value_format::ByteCount(static_cast<size_t>(first.data_size))
                             : util::Tr(L"Different lengths");
    request.multiple = targets.size() > 1;
    request.can_restore = can_restore;
    editors::CommentResult result;
    if (!editors::EditComment(hwnd_, request, &result))
    {
        return false;
    }

    const std::wstring text = util::IsBlank(result.text) ? std::wstring() : std::move(result.text);
    for (const changes::CommentTarget& target : targets)
    {
        if (result.restore_default)
        {
            const changes::ResolvedComment user = changes::ResolveComment(value_comments_, none, target);
            if (user.source == changes::CommentSource::kUser)
            {
                value_comments_.Erase(user.rule);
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
            rule.key_path = result.scope.in_key ? util::TrimWhitespace(result.scope.key_path) : std::wstring();
            rule.key_scope = rule.key_path.empty()          ? changes::CommentKeyScope::kAny
                             : result.scope.include_subkeys ? changes::CommentKeyScope::kRecursive
                                                            : changes::CommentKeyScope::kExact;
        }
        rule.text = text;
        if (text.empty() && !default_comments_.Match(target))
        {
            value_comments_.Erase(rule);
        }
        else
        {
            value_comments_.Set(std::move(rule));
        }
    }
    if (!SaveComments())
    {
        ui::ShowError(hwnd_, util::Tr(L"The comment couldn't be saved."));
    }
    RefreshValueListComments();
    return true;
}

void MainWindow::Impl::ReportFileError(const std::wstring& path, const std::wstring& reason, const wchar_t* headline)
{
    std::wstring text = headline ? headline : util::Tr(L"RegKit couldn't read this file and didn't use it.");
    text.append(L"\n").append(path);
    if (!reason.empty())
    {
        text.append(L"\n").append(reason);
    }
    file_errors_.push_back(std::move(text));
    // startup errors wait for RunDeferredStartup to show the window
    if (!file_errors_posted_ && hwnd_ && deferred_startup_complete_)
    {
        file_errors_posted_ = PostMessageW(hwnd_, frame::message_id::kShowFileErrors, 0, 0) != FALSE;
    }
}

void MainWindow::Impl::ShowFileErrors()
{
    // errors reported while a message is open are shown after it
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
    std::wstring error;
    if (!workspace::LoadSettings(SettingsPath(), &settings_, &error))
    {
        if (!error.empty())
        {
            ReportFileError(SettingsPath(), error);
        }
        return;
    }
    util::SetCurrentUserFollowsShell(settings_.hkcu_follows_shell_user);
    win32ui::SetAutoCompleteEnabled(settings_.autocomplete);
    window_placement_loaded_ = settings_.window_placement_present;
    theme_mode_ = win32ui::ThemeMode::kSystem;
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
    browse_.columns().saved_widths = std::move(settings_.value_column_widths);
    browse_.columns().saved_visible = std::move(settings_.value_column_visible);
    browse_.columns().saved = !browse_.columns().saved_widths.empty() || !browse_.columns().saved_visible.empty();
}

workspace::Settings MainWindow::Impl::CurrentSettings() const
{
    workspace::Settings settings = settings_;
    settings.save_tabs = settings.save_tab_kinds != 0;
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

void MainWindow::Impl::SaveSettings() const
{
    const std::wstring path = SettingsPath();
    ui::ReportSaveFailure(hwnd_, path, workspace::SaveSettings(path, CurrentSettings()));
}
std::wstring MainWindow::Impl::SettingsPath()
{
    std::wstring folder = util::GetAppDataFolder();
    if (folder.empty())
    {
        return L"";
    }
    return util::JoinPath(folder, L"settings.ini");
}

std::wstring MainWindow::Impl::TreeStatePath()
{
    std::wstring folder = util::GetCacheFolder();
    if (folder.empty())
    {
        return L"";
    }
    return util::JoinPath(folder, L"tree_state.ini");
}

void MainWindow::Impl::StartTreeStateWorker()
{
    if (!settings_.save_tree_state || tree_state_saver_.running())
    {
        return;
    }
    tree_state_saver_.Start(L"TreeStateSaverThread", std::chrono::seconds(2), [this](const workspace::TreeState& state) {
        workspace::SaveTreeState(TreeStatePath(), state);
    });
}

void MainWindow::Impl::StopTreeStateWorker()
{
    tree_state_saver_.Stop();
    workspace::TreeState state;
    if (CaptureLocalTreeState(&state, false))
    {
        workspace::SaveTreeState(TreeStatePath(), state);
    }
}

}
