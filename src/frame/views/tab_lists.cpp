// Copyright (C) 2026 nohuto
// SPDX-License-Identifier: AGPL-3.0-or-later

#include "frame/window_impl.h"

#include "frame/commands/command_ids.h"
#include "frame/detail/control_detail.h"
#include "frame/detail/draw_detail.h"
#include "registry/registry_path.h"
#include "ui/feedback.h"
#include "win32/file_text.h"
#include "win32/shell_paths.h"
#include "win32/translation.h"
#include "workspace/state_file.h"

#include <win32ui/list_view/sort.h>
#include <win32ui/system/error_text.h>
#include <win32ui/system/strings.h>

#include <algorithm>
#include <ranges>
#include <set>
#include <unordered_set>

namespace regkit
{
using namespace window_detail;

namespace
{

struct StableListSelection
{
    bool all = false;
    std::unordered_set<std::wstring> selected;
    std::wstring focused;
    std::wstring mark;
};

void AppendIdentityPart(std::wstring* key, const std::wstring& part)
{
    key->push_back(L'|');
    key->append(std::to_wstring(part.size()));
    key->push_back(L':');
    key->append(part);
}

std::wstring ValueRowIdentity(const ListRow& row)
{
    std::wstring key = std::to_wstring(static_cast<long long>(row.kind));
    if (row.kind == rowkind::kValue && row.simulated)
    {
        key += L"link";
    }
    AppendIdentityPart(&key, row.extra);
    return key;
}

std::wstring CompareRowIdentity(const search::compare::Row& row)
{
    std::wstring key = row.is_key ? L"1" : L"0";
    AppendIdentityPart(&key, row.first_key_path);
    AppendIdentityPart(&key, row.second_key_path);
    AppendIdentityPart(&key, row.value_name);
    return key;
}

template <typename SearchTab>
std::wstring SearchRowIdentity(const SearchTab& tab, int row)
{
    if (row < 0)
    {
        return std::wstring();
    }
    if (tab.is_compare)
    {
        return static_cast<size_t>(row) < tab.compare_rows.size() ? CompareRowIdentity(tab.compare_rows[static_cast<size_t>(row)]) : std::wstring();
    }
    return static_cast<size_t>(row) < tab.results.size() ? std::to_wstring(tab.results[static_cast<size_t>(row)].row_id) : std::wstring();
}

std::wstring HistoryEntryIdentity(const HistoryEntry& entry)
{
    std::wstring key = std::to_wstring(entry.timestamp);
    AppendIdentityPart(&key, entry.action);
    AppendIdentityPart(&key, entry.key_path);
    AppendIdentityPart(&key, entry.value_name);
    return key;
}

template <typename KeyAt>
StableListSelection CaptureKeyedSelection(HWND list, KeyAt key_at)
{
    StableListSelection state;
    const win32ui::ListSelection rows = win32ui::CaptureListSelection(list);
    state.all = rows.all;
    state.selected.reserve(rows.rows.size());
    for (const int row : rows.rows)
    {
        std::wstring key = key_at(row);
        if (!key.empty())
        {
            state.selected.emplace(std::move(key));
        }
    }
    if (rows.focused >= 0)
    {
        state.focused = key_at(rows.focused);
    }
    if (rows.mark >= 0)
    {
        state.mark = key_at(rows.mark);
    }
    return state;
}

template <typename KeyAt>
void RestoreKeyedSelection(HWND list, const StableListSelection& state, KeyAt key_at)
{
    if (!list || (!state.all && state.selected.empty() && state.focused.empty() && state.mark.empty()))
    {
        return;
    }
    win32ui::ListSelection rows;
    rows.all = state.all;
    const int count = ListView_GetItemCount(list);
    const auto pending = [&] { return !state.selected.empty() || (!state.focused.empty() && rows.focused < 0) || (!state.mark.empty() && rows.mark < 0); };
    for (int index = 0; index < count && pending(); ++index)
    {
        const std::wstring key = key_at(index);
        if (state.selected.contains(key))
        {
            rows.rows.push_back(index);
        }
        if (rows.focused < 0 && !state.focused.empty() && key == state.focused)
        {
            rows.focused = index;
        }
        if (rows.mark < 0 && !state.mark.empty() && key == state.mark)
        {
            rows.mark = index;
        }
    }
    win32ui::ApplyListSelection(list, rows);
    if (rows.focused >= 0)
    {
        ListView_EnsureVisible(list, rows.focused, FALSE);
    }
}

void SortDisplayedValues(browse::Pane& pane, const win32ui::SortKeys& earlier)
{
    auto& values = pane.values();
    const auto key_at = [&](int index) {
        const ListRow* row = values.RowAt(index);
        return row ? ValueRowIdentity(*row) : std::wstring();
    };
    const auto selection = CaptureKeyedSelection(values.hwnd(), key_at);
    SortValueRows(&values.rows(), pane.columns().sort_column, pane.columns().sort_ascending, earlier);
    values.InvalidateFilterCache();
    values.RebuildFilter();
    RestoreKeyedSelection(values.hwnd(), selection, key_at);
}

} // namespace

void MainWindow::Impl::RefreshValueListComments()
{
    auto& values = browse_.values();
    if (!browse_.current_node() || !ApplyValueComments(&values.rows()))
    {
        return;
    }
    if (browse_.columns().SortsBy(kValueColComment))
    {
        ListView_CancelEditLabel(values.hwnd());
        SortDisplayedValues(browse_, browse_.columns().sort_earlier);
        return;
    }
    values.InvalidateFilterCache();
    if (values.HasFilter())
    {
        ListView_CancelEditLabel(values.hwnd());
        values.RebuildFilter();
    }
    else if (values.hwnd())
    {
        RedrawWindow(values.hwnd(), nullptr, nullptr, RDW_INVALIDATE | RDW_NOERASE);
    }
}

void MainWindow::Impl::SortValueList(int column)
{
    if (column < 0 || static_cast<size_t>(column) >= browse_.columns().items.size())
    {
        return;
    }
    win32ui::UpdateListSortState(column, true, &browse_.columns().sort_column, &browse_.columns().sort_ascending, &browse_.columns().sort_earlier);
    auto& earlier = browse_.columns().sort_earlier;
    const auto name = std::find_if(earlier.begin(), earlier.end(), [](const auto& key) { return key.first == kValueColName; });
    earlier.erase(name == earlier.end() ? name : name + 1, earlier.end());

    win32ui::UpdateListViewSort(browse_.values().hwnd(), column, browse_.columns().sort_ascending);
    const auto& rows = browse_.values().rows();
    const auto needs_data = [](const ListRow& row) {
        return row.kind == rowkind::kValue && (!row.data_ready || row.data_preview);
    };
    if (browse_.current_node() && (value_list_loading_ || (column == kValueColData && std::ranges::any_of(rows, needs_data))))
    {
        merge_value_list_ = !rows.empty();
        UpdateValueListForNode(browse_.current_node());
        return;
    }

    const bool was_updating = updating_value_list_;
    updating_value_list_ = true;
    SortDisplayedValues(browse_, {});
    updating_value_list_ = was_updating;
    if (!was_updating)
    {
        UpdateStatus();
    }
}

void MainWindow::Impl::SortHistoryList(int column)
{
    if (!history_list_ || column < 0)
    {
        return;
    }
    win32ui::UpdateListSortState(column, true, &history_sort_column_, &history_sort_ascending_, &history_sort_earlier_);

    auto history_key_at = [this](int index) {
        const auto& entries = change_history_.entries();
        if (index < 0 || static_cast<size_t>(index) >= entries.size())
        {
            return std::wstring();
        }
        return HistoryEntryIdentity(entries[static_cast<size_t>(index)]);
    };
    StableListSelection selection = CaptureKeyedSelection(history_list_, history_key_at);
    change_history_.Sort(history_sort_column_, history_sort_ascending_);
    RebuildHistoryList();
    RestoreKeyedSelection(history_list_, selection, history_key_at);

    win32ui::UpdateListViewSort(history_list_, history_sort_column_, history_sort_ascending_);
}

bool MainWindow::Impl::SearchTab::ApplyChanges(search::ResultBatch& rows, std::span<const SearchValueChange> changes)
{
    if (rows.empty() || changes.empty())
    {
        return false;
    }

    struct Lookup
    {
        uint16_t source;
        search::ResultKind kind;
        std::wstring_view path;
        std::wstring_view name;
        size_t step;
    };

    const auto less = [](const Lookup& a, const Lookup& b) {
        if (a.source != b.source)
        {
            return a.source < b.source;
        }
        if (a.kind != b.kind)
        {
            return a.kind < b.kind;
        }
        if (const int path = win32ui::CompareInsensitive(a.path, b.path))
        {
            return path < 0;
        }
        const int name = win32ui::CompareInsensitive(a.name, b.name);
        return name ? name < 0 : a.step < b.step;
    };
    std::set<Lookup, decltype(less)> index;
    bool keys = false;
    for (size_t i = 0; i < changes.size(); ++i)
    {
        const auto& change = changes[i];
        keys |= change.value.kind == search::ResultKind::kKey;
        index.insert({change.value.source, change.value.kind, change.node.subkey, change.original, i});
    }
    const auto session = changes.front().session.lock();
    const bool queued = changes.data() == pending_changes.data();
    bool changed = false;
    bool removed = false;
    for (auto& row : rows)
    {
        if (row.source >= sources.size() || (row.kind != search::ResultKind::kValue && !(keys && row.kind == search::ResultKind::kKey)))
        {
            continue;
        }
        if (changes.size() == 1 && (row.source != changes.front().value.source || (!keys && !win32ui::EqualsInsensitive(row.value_name, changes.front().original))))
        {
            continue;
        }
        if (queued && (row.source >= source_roots.size() || source_roots[row.source].empty()))
        {
            continue;
        }
        const auto& roots = queued ? source_roots[row.source] : session->roots;
        RegistryNode node;
        if (!ResolveSearchNode(sources[row.source], row, roots, &node))
        {
            continue;
        }
        // each rename changes the lookup for the remaining steps
        size_t next = 0;
        while (next < changes.size())
        {
            size_t hit = changes.size();
            const auto consider = [&](search::ResultKind kind, std::wstring_view path, std::wstring_view name) {
                const auto it = index.lower_bound({row.source, kind, path, name, next});
                if (it != index.end() && it->step < hit && it->source == row.source && it->kind == kind &&
                    win32ui::EqualsInsensitive(it->path, path) && win32ui::EqualsInsensitive(it->name, name))
                {
                    hit = it->step;
                }
            };
            if (row.kind == search::ResultKind::kValue)
            {
                consider(row.kind, node.subkey, row.value_name);
            }
            if (keys)
            {
                std::wstring_view path = node.subkey;
                while (!path.empty())
                {
                    const auto slash = path.rfind(L'\\');
                    const auto parent = path.substr(0, slash == path.npos ? 0 : slash);
                    consider(search::ResultKind::kKey, parent, path.substr(slash + 1));
                    path = parent;
                }
            }
            if (hit == changes.size())
            {
                break;
            }
            next = hit + 1;
            const auto& change = changes[hit];
            auto& binding = source_sessions[row.source];
            if (node.root != change.node.root || !win32ui::EqualsInsensitive(node.root_name, change.node.root_name) ||
                (binding && binding->lock() != change.session.lock()) || (change.revision && row.observed_revision >= change.revision))
            {
                continue;
            }
            changed = true;
            if (!binding)
            {
                binding = change.session;
            }
            if (change.deleted)
            {
                row.key_path.clear();
                removed = true;
                break;
            }
            const auto& value = change.value;
            if (value.kind == search::ResultKind::kKey)
            {
                const size_t offset = change.node.subkey.empty() ? 0 : change.node.subkey.size() + 1;
                row.key_path.replace(row.key_path.size() - node.subkey.size() + offset, change.original.size(), registry_path::DisplayName(value.value_name));
                node.subkey.replace(offset, change.original.size(), value.value_name);
                row.raw_subkey = row.key_path.find(registry_path::kNullSymbol) != std::wstring::npos ? std::make_shared<const std::wstring>(node.subkey) : nullptr;
                if (row.match_field == search::MatchField::kPath || row.match_field == search::MatchField::kDefault)
                {
                    row.match_field = search::MatchField::kNone;
                    row.match_start = 0;
                    row.match_length = 0;
                }
                continue;
            }
            const bool renamed = row.value_name != value.value_name;
            const bool refresh = value.data_state != search::DataState::kNotApplicable;
            const bool metadata_changed = refresh && (row.type != value.type || row.data_size != value.data_size);
            const bool data_changed = refresh && (!renamed || metadata_changed || (row.data_state == search::DataState::kLoaded && row.data_text != value.data_text));
            if ((renamed && (row.match_field == search::MatchField::kName || row.match_field == search::MatchField::kDefault)) ||
                (metadata_changed && row.match_field == search::MatchField::kComment) ||
                (data_changed && row.match_field == search::MatchField::kData))
            {
                row.match_field = search::MatchField::kNone;
                row.match_start = 0;
                row.match_length = 0;
            }
            row.value_name = value.value_name;
            if (value.data_state == search::DataState::kLoaded)
            {
                row.type = value.type;
                row.data_size = value.data_size;
            }
            if (refresh)
            {
                row.data_text = value.data_text;
                row.data_state = value.data_state;
            }
            if (value.modified.dwLowDateTime || value.modified.dwHighDateTime)
            {
                row.modified = value.modified;
            }
        }
    }
    if (removed)
    {
        std::erase_if(rows, [](const search::Result& row) { return row.key_path.empty(); });
    }
    if (changed)
    {
        ++sort_revision;
    }
    return changed;
}

void MainWindow::Impl::ReconcileSearchOperations(const ValueTarget& target, std::span<const changes::UndoOperation> steps, bool redo, std::span<const ReplacePayload::Change> replacements)
{
    if (search_tabs_.empty())
    {
        return;
    }
    using Type = changes::UndoOperation::Type;
    std::vector<SearchValueChange> batch;
    batch.reserve(steps.size());
    for (size_t i = 0; i < steps.size(); ++i)
    {
        const auto& op = steps[redo ? i : steps.size() - 1 - i];
        SearchValueChange change;
        if (!replacements.empty())
        {
            change.revision = replacements[i].revision;
        }
        if (op.type == Type::kRenameKey || op.type == Type::kRenameValue)
        {
            change.original = redo ? op.name : op.new_name;
            change.value.value_name = redo ? op.new_name : op.name;
            change.value.kind = op.type == Type::kRenameKey ? search::ResultKind::kKey : search::ResultKind::kValue;
        }
        else if ((op.type == Type::kCreateValue && !redo) || (op.type == Type::kDeleteValue && redo))
        {
            change.original = redo ? op.old_value.name : op.new_value.name;
            change.deleted = true;
        }
        else if (op.type == Type::kModifyValue || op.type == Type::kCreateValue || op.type == Type::kDeleteValue)
        {
            const auto& value = redo ? op.new_value : op.old_value;
            change.original = value.name;
            change.SetValue(value);
        }
        else
        {
            continue;
        }
        change.node = op.node;
        batch.push_back(std::move(change));
    }
    if (!batch.empty())
    {
        ReconcileSearchValues(target, batch);
    }
}

void MainWindow::Impl::ReconcileSearchValues(const ValueTarget& target, std::span<SearchValueChange> changes, bool append)
{
    const auto session = target.session.lock();
    bool prepared = false;
    bool deleted = false;
    for (auto& tab : search_tabs_)
    {
        if (tab.is_compare)
        {
            continue;
        }
        for (size_t i = 0; i < tab.sources.size(); ++i)
        {
            const auto* owner = SearchSourceTab(tab, i);
            if (!owner || owner->session != session || tab.sources[i].kind != target.source.kind || tab.sources[i].view != changes.front().node.view)
            {
                continue;
            }
            const RegistryNode* previous = nullptr;
            KeyInfo info;
            for (auto& change : changes)
            {
                change.value.source = static_cast<uint16_t>(i);
                if (!prepared)
                {
                    change.session = session;
                    if (!change.revision)
                    {
                        change.revision = ++search_revision_.current;
                    }
                    deleted |= change.deleted;
                    if (change.deleted || change.value.kind == search::ResultKind::kKey)
                    {
                        continue;
                    }
                    if (!previous || !SameNode(*previous, change.node))
                    {
                        previous = &change.node;
                        info = {};
                        RegistryStore::QueryKeyInfo(change.node, &info);
                    }
                    change.value.modified = info.last_write;
                }
            }
            prepared = true;
            if (tab.run || !tab.cache_file.empty())
            {
                tab.source_roots.resize(tab.sources.size());
                if (tab.source_roots[i].empty())
                {
                    tab.source_roots[i] = session->roots;
                }
                tab.pending_changes.insert(tab.pending_changes.end(), changes.begin(), changes.end());
            }
            const bool shown = ShownSearchTab() == &tab;
            const auto key_at = [&](int row) { return SearchRowIdentity(tab, row); };
            const auto selection = shown && deleted ? CaptureKeyedSelection(search_results_list_, key_at) : StableListSelection();
            const bool create = append && !target.tab_id && tab.generation == target.generation;
            if (create)
            {
                const auto hit = std::ranges::find(tab.results, target.values.front().row_id, &search::Result::row_id);
                if (hit == tab.results.end() || hit->source != i)
                {
                    continue;
                }
                ++tab.sort_revision;
                auto& value = changes.front().value;
                value.key_path = hit->key_path;
                value.raw_subkey = hit->raw_subkey;
                value.row_id = tab.next_row_id++;
                tab.results.push_back(value);
                tab.max_results = 0;
                if (shown)
                {
                    value_rename_ = ValueTarget{session, 0, target.node, target.source, target.generation, {{value.value_name, value.type, value.data_size, value.row_id}}};
                    RetryRename(search_results_list_, L"");
                }
            }
            else if (!tab.ApplyChanges(tab.results, changes))
            {
                continue;
            }
            tab.sort_dirty = true;
            if (shown)
            {
                UpdateSearchResultsView();
                RestoreKeyedSelection(search_results_list_, selection, key_at);
                InvalidateRect(search_results_list_, nullptr, FALSE);
                UpdateStatus();
            }
        }
    }
}

void MainWindow::Impl::SortSearchTabResults(SearchTab* tab, bool keep_order)
{
    if (!tab)
    {
        return;
    }
    if (ShownSearchTab() == tab && ListView_GetEditControl(search_results_list_))
    {
        tab->sort_dirty = true;
        return;
    }
    tab->sort_dirty = false;
    if (tab->is_compare && tab->sort_column < 0)
    {
        return;
    }
    const bool shown = ShownSearchTab() == tab;
    const auto key_at = [tab](int row) { return SearchRowIdentity(*tab, row); };
    // a selected row can move past the visible range during sorting
    const auto show_all_rows = [this, tab] {
        const int count = static_cast<int>(std::min<size_t>(tab->is_compare ? tab->compare_rows.size() : tab->results.size(), 100000000));
        return ListView_GetItemCount(search_results_list_) == count ||
               ListView_SetItemCountEx(search_results_list_, count, LVSICF_NOINVALIDATEALL | LVSICF_NOSCROLL);
    };
    if (shown && !show_all_rows())
    {
        search_results_view_tab_index_ = -1;
        return;
    }
    const StableListSelection selection = shown ? CaptureKeyedSelection(search_results_list_, key_at) : StableListSelection();
    const win32ui::SortKeys earlier = keep_order ? win32ui::SortKeys() : tab->sort_earlier;
    if (!tab->is_compare && tab->max_results > 0 && tab->results.size() > tab->max_results)
    {
        search::SortResults(&tab->results, -1, true);
        tab->results.resize(static_cast<size_t>(tab->max_results));
    }
    if (tab->is_compare)
    {
        search::compare::SortRows(&tab->compare_rows, tab->sort_column, tab->sort_ascending, earlier);
    }
    else if (tab->sort_column < 0)
    {
        search::SortResults(&tab->results, -1, true);
    }
    else if (tab->sort_column == 3 && std::any_of(tab->results.begin(), tab->results.end(), [](const search::Result& result) { return result.data_state == search::DataState::kNotLoaded; }))
    {
        QueueSearchSort(tab, earlier);
        return;
    }
    else
    {
        search::SortResults(&tab->results, tab->sort_column, tab->sort_ascending, earlier, tab->sources);
    }
    if (shown)
    {
        if (!show_all_rows())
        {
            search_results_view_tab_index_ = -1;
            return;
        }
        RestoreKeyedSelection(search_results_list_, selection, key_at);
        RedrawWindow(search_results_list_, nullptr, nullptr, RDW_INVALIDATE | RDW_NOERASE);
    }
}

void MainWindow::Impl::ApplySortedSearchRows(SearchTab* tab, std::vector<search::Result> rows, bool shown)
{
    const auto key_at = [tab](int row) { return SearchRowIdentity(*tab, row); };
    const StableListSelection selection = shown ? CaptureKeyedSelection(search_results_list_, key_at) : StableListSelection();
    tab->results = std::move(rows);
    if (shown)
    {
        UpdateSearchResultsView();
        RestoreKeyedSelection(search_results_list_, selection, key_at);
        RedrawWindow(search_results_list_, nullptr, nullptr, RDW_INVALIDATE | RDW_NOERASE);
    }
}

void MainWindow::Impl::SortSearchResults(int column)
{
    if (!search_results_list_ || column < 0)
    {
        return;
    }
    const int index = SearchIndexFromTab(TabCtrl_GetCurSel(tab_));
    if (index < 0)
    {
        return;
    }
    EnsureSearchTabResultsLoaded(index);
    auto& tab = search_tabs_[static_cast<size_t>(index)];
    win32ui::UpdateListSortState(column, true, &tab.sort_column, &tab.sort_ascending, &tab.sort_earlier);
    ++tab.sort_revision;
    SortSearchTabResults(&tab, true);
    win32ui::UpdateListViewSort(search_results_list_, tab.sort_column, tab.sort_ascending);
}

void MainWindow::Impl::ClearHistoryItems(bool delete_cache)
{
    if (!history_list_)
    {
        return;
    }
    if (delete_cache)
    {
        const std::wstring path = HistoryCachePath();
        DWORD error = ERROR_LOCK_VIOLATION;
        {
            const workspace::StateLock lock(util::GetCacheFolder());
            if (lock.owned())
            {
                error = path.empty() || DeleteFileW(path.c_str()) ? ERROR_SUCCESS : GetLastError();
            }
        }
        if (error != ERROR_SUCCESS && error != ERROR_FILE_NOT_FOUND && error != ERROR_PATH_NOT_FOUND)
        {
            ui::ShowError(hwnd_, util::TrDetail(L"RegKit couldn't save this file.", path + L"\n" + win32ui::FormatWin32Error(error)));
            return;
        }
        history_unreadable_ = history_unreadable_ && path.empty();
    }
    history_loaded_ = true;
    pending_history_.clear();
    change_history_.entries().clear();
    ListView_DeleteAllItems(history_list_);
}

void MainWindow::Impl::RemoveSelectedHistoryItems()
{
    if (!history_list_)
    {
        return;
    }
    std::vector<HistoryEntry> remaining = change_history_.entries();
    std::vector<int> selected = win32ui::SelectedListItems(history_list_);
    std::erase_if(selected, [&](int index) { return static_cast<size_t>(index) >= remaining.size(); });
    if (selected.empty())
    {
        return;
    }
    if (!HistoryStaysInMemory() && !history_unreadable_ && history_loaded_)
    {
        std::vector<HistoryEntry> removed;
        for (const int index : selected)
        {
            removed.push_back(std::move(remaining[index]));
        }
        const std::wstring path = HistoryCachePath();
        DWORD error = ERROR_LOCK_VIOLATION;
        {
            const workspace::StateLock lock(util::GetCacheFolder());
            if (lock.owned())
            {
                error = changes::UpdateHistoryFile(path, pending_history_, removed, &remaining);
            }
        }
        if (error != ERROR_SUCCESS)
        {
            ui::ShowError(hwnd_, util::TrDetail(L"RegKit couldn't save this file.", path + L"\n" + win32ui::FormatWin32Error(error)));
            return;
        }
        pending_history_.clear();
        change_history_.Replace(std::move(remaining), static_cast<size_t>(history_max_rows_));
        change_history_.Sort(history_sort_column_, history_sort_ascending_, history_sort_earlier_);
    }
    else
    {
        for (const int index : std::views::reverse(selected))
        {
            remaining.erase(remaining.begin() + index);
        }
        change_history_.entries() = std::move(remaining);
    }
    RebuildHistoryList();
}

void MainWindow::Impl::RebuildHistoryList()
{
    if (!history_list_)
    {
        return;
    }
    const int count = static_cast<int>(change_history_.entries().size());
    win32ui::ApplyListSelection(history_list_, {});
    ListView_SetItemCountEx(history_list_, count, LVSICF_NOINVALIDATEALL | LVSICF_NOSCROLL);
    RedrawWindow(history_list_, nullptr, nullptr, RDW_INVALIDATE | RDW_NOERASE);
}

void MainWindow::Impl::RefreshHistory()
{
    const std::wstring path = HistoryCachePath();
    std::wstring content;
    std::wstring error;
    if (history_loaded_ && pending_history_.empty() && !history_unreadable_ && !HistoryStaysInMemory() && !path.empty() &&
        util::ReadStateFile(path, &content, &error, util::kMaxHistoryFileBytes))
    {
        auto entries = changes::ParseHistory(content, &error);
        if (error.empty())
        {
            change_history_.Replace(std::move(entries), static_cast<size_t>(history_max_rows_));
            change_history_.Sort(history_sort_column_, history_sort_ascending_, history_sort_earlier_);
        }
    }
    if (!error.empty())
    {
        history_unreadable_ = true;
        ReportFileError(path, error);
    }
    RebuildHistoryList();
}

void MainWindow::Impl::ResetNavigationState()
{
    browse_.ResetNavigation();
    UpdateToolbarStates();
}

void MainWindow::Impl::UpdateTabText(const std::wstring& text)
{
    if (!tab_)
    {
        return;
    }
    int index = TabCtrl_GetCurSel(tab_);
    if (IsTabKind(index, TabEntry::Kind::kSearch) || IsTabKind(index, TabEntry::Kind::kRegFile))
    {
        index = FindFirstRegistryTabIndex();
    }
    if (index < 0)
    {
        return;
    }
    TCITEMW item = {};
    item.mask = TCIF_TEXT;
    item.pszText = const_cast<wchar_t*>(text.c_str());
    TabCtrl_SetItem(tab_, index, &item);
    UpdateTabWidth();
    InvalidateRect(tab_, nullptr, FALSE);
}

void MainWindow::Impl::MarkOfflineDirty()
{
    MarkSessionDirty(*session_);
}

// the visible tab can differ from the owner of the change
void MainWindow::Impl::MarkSessionDirty(RegistrySession& session)
{
    for (TabEntry& entry : tabs_)
    {
        if (entry.kind == TabEntry::Kind::kRegFile && entry.session.get() == &session)
        {
            entry.reg_file_dirty = true;
            return;
        }
    }
    if (session.mode == RegistryMode::kOffline)
    {
        session.offline_dirty = true;
    }
}

bool MainWindow::Impl::ConfirmCloseTab(int tab_index)
{
    if (!tab_ || tab_index < 0 || static_cast<size_t>(tab_index) >= tabs_.size())
    {
        return false;
    }
    // a file handoff can move tab entries during a prompt
    const TabEntry& entry = tabs_[static_cast<size_t>(tab_index)];
    if (entry.kind == TabEntry::Kind::kRegFile && entry.reg_file_dirty)
    {
        std::wstring message = util::Tr(L"The registry file has unsaved changes.\nSave "
                                        L"before closing the tab?");
        int result =
            ui::PromptChoice(hwnd_, message, util::Tr(L"Unsaved Changes"), util::Tr(L"Save"), util::Tr(L"Don't Save"), util::Tr(L"Cancel"), {70, 100, 70});
        if (result == IDCANCEL)
        {
            return false;
        }
        if (result == IDNO)
        {
            return true;
        }
        if (SaveRegFileTab(tab_index))
        {
            tabs_[static_cast<size_t>(tab_index)].reg_file_dirty = false;
            return true;
        }
        return false;
    }
    if (entry.kind != TabEntry::Kind::kRegistry || !entry.session)
    {
        return true;
    }
    const std::shared_ptr<RegistrySession> session = entry.session;
    return ConfirmOfflineChanges(*session, util::Tr(L"The offline registry has unsaved changes.\n"
                                                    L"Save before closing the tab?"));
}

bool MainWindow::Impl::ConfirmCloseAllTabs()
{
    if (replace_result_pending_ && replace_target_.lock() != local_session_)
    {
        StopReplace();
    }
    for (int index = 0; index < static_cast<int>(tabs_.size()); ++index)
    {
        if (!ConfirmCloseTab(index))
        {
            return false;
        }
    }
    return true;
}

bool MainWindow::Impl::ConfirmOfflineChanges(RegistrySession& session, const wchar_t* message)
{
    if (session.mode != RegistryMode::kOffline || !session.offline_dirty)
    {
        return true;
    }
    const int result = ui::PromptChoice(hwnd_, message, util::Tr(L"Unsaved Changes"), util::Tr(L"Save"), util::Tr(L"Don't Save"), util::Tr(L"Cancel"), {70, 100, 70});
    return result == IDNO || (result == IDYES && SaveOfflineRegistry(session));
}

bool MainWindow::Impl::CanCloseTab(int tab_index) const
{
    const int count = tab_ ? TabCtrl_GetItemCount(tab_) : 0;
    if (count <= 1 || tab_index < 0 || tab_index >= count)
    {
        return false;
    }
    if (IsTabKind(tab_index, TabEntry::Kind::kSearch) || static_cast<size_t>(tab_index) >= tabs_.size() ||
        tabs_[static_cast<size_t>(tab_index)].kind != TabEntry::Kind::kRegistry)
    {
        return true;
    }
    return std::count_if(tabs_.begin(), tabs_.end(), [](const TabEntry& entry) { return entry.kind == TabEntry::Kind::kRegistry; }) > 1;
}

void MainWindow::Impl::RetireLocalBindings()
{
    if (std::ranges::find(tabs_, local_session_, &TabEntry::session) != tabs_.end())
    {
        return;
    }
    for (auto& tab : search_tabs_)
    {
        for (auto& change : tab.pending_changes)
        {
            if (change.session.lock() == local_session_)
            {
                change.session.reset();
            }
        }
        for (auto& binding : tab.source_sessions)
        {
            if (binding && binding->lock() == local_session_)
            {
                binding->reset();
            }
        }
    }
}

void MainWindow::Impl::CloseTab(int tab_index)
{
    if (!CanCloseTab(tab_index))
    {
        return;
    }
    if (IsTabKind(tab_index, TabEntry::Kind::kSearch))
    {
        CloseSearchTab(tab_index);
        return;
    }
    const std::shared_ptr<RegistrySession> closing = tabs_[static_cast<size_t>(tab_index)].session;
    // the save prompt needs pending replace changes
    if (replace_result_pending_ && closing && closing != local_session_ && replace_target_.lock() == closing)
    {
        StopReplace();
    }
    if (!ConfirmCloseTab(tab_index))
    {
        return;
    }
    if (closing)
    {
        OfferRemoteServiceRestore(*closing);
    }
    if (static_cast<size_t>(tab_index) >= tabs_.size() || tabs_[static_cast<size_t>(tab_index)].session != closing)
    {
        return;
    }

    if (IsTabKind(tab_index, TabEntry::Kind::kRegFile))
    {
        TabEntry& entry = tabs_[static_cast<size_t>(tab_index)];
        if (entry.reg_file_loading && !entry.reg_file_session_key.empty())
        {
            auto it = reg_file_parse_sessions_.find(entry.reg_file_session_key);
            if (it != reg_file_parse_sessions_.end() && it->second)
            {
                it->second->work.CancelAndJoin();
                reg_file_parse_sessions_.erase(it);
            }
        }
    }
    const int previous_index = TabCtrl_GetCurSel(tab_);
    TabEntry closed = std::move(tabs_[static_cast<size_t>(tab_index)]);
    tabs_.erase(tabs_.begin() + tab_index);
    if (closing == local_session_)
    {
        RetireLocalBindings();
    }
    SelectTabAfterClose(tab_index, previous_index);
    if (closed.tree && std::none_of(tabs_.begin(), tabs_.end(), [&](const TabEntry& tab) { return tab.tree == closed.tree; }))
    {
        // keep a tree active for search tabs, registry tabs use their own tree so paths resolve
        if (closed.tree == &browse_.tree())
        {
            const auto owner = std::find_if(tabs_.begin(), tabs_.end(), [](const TabEntry& tab) { return tab.tree != nullptr; });
            if (owner != tabs_.end())
            {
                const auto owner_session = owner->session;
                ActivateTabTree(static_cast<int>(owner - tabs_.begin()));
                if (owner_session)
                {
                    session_ = owner_session;
                }
            }
            else
            {
                closed.tree->Clear();
            }
        }
        browse_.RemoveTree(closed.tree);
    }
    closed.tree = nullptr;
    // release roots only after no tree uses them, released roots would reach the live registry
    ReleaseRegFileRoots(&closed);
    RefreshRegistryTabLabels();
    ApplyViewVisibility();
    UpdateSearchResultsView();
    UpdateStatus();
}

void MainWindow::Impl::SelectTabAfterClose(int closed_index, int previous_index)
{
    TabCtrl_DeleteItem(tab_, closed_index);
    if (active_search_tab_index_ == closed_index)
    {
        active_search_tab_index_ = -1;
    }
    else if (active_search_tab_index_ > closed_index)
    {
        --active_search_tab_index_;
    }
    const int count = tab_ ? TabCtrl_GetItemCount(tab_) : 0;
    if (count <= 0)
    {
        return;
    }
    const bool closed_active = previous_index == closed_index;
    const int next = closed_active                   ? std::min(closed_index, count - 1)
                     : previous_index > closed_index ? previous_index - 1
                                                     : previous_index;
    if (closed_active)
    {
        pending_value_.reset();
        search_results_view_tab_index_ = -1;
    }
    TabCtrl_SetCurSel(tab_, next);
    if (closed_active)
    {
        ApplyTabSelection(next);
    }
}

void MainWindow::Impl::SelectTabIndex(int index)
{
    if (!tab_)
    {
        return;
    }
    const int current = TabCtrl_GetCurSel(tab_);
    if (current != index)
    {
        CaptureRegistryTabState(current, false);
    }
    TabCtrl_SetCurSel(tab_, index);
}

int MainWindow::Impl::AddRegistryTab(RegistryMode mode, const wchar_t* label, const RegistryTree** created)
{
    TCITEMW item = {};
    item.mask = TCIF_TEXT;
    item.pszText = const_cast<wchar_t*>(label);
    const int index = TabCtrl_InsertItem(tab_, TabCtrl_GetItemCount(tab_), &item);
    if (index < 0)
    {
        return -1;
    }
    TabEntry entry;
    entry.kind = TabEntry::Kind::kRegistry;
    entry.registry_mode = mode;
    tabs_.push_back(std::move(entry));
    UpdateTabWidth();
    SelectTabIndex(index);
    ActivateTabTree(index);
    const auto* tree = tabs_[static_cast<size_t>(index)].tree;
    if (!tree)
    {
        tabs_.erase(tabs_.begin() + index);
        TabCtrl_DeleteItem(tab_, index);
        UpdateTabWidth();
        // favorites must finish rollback before an error dialog can dispatch a file handoff
        if (!created)
        {
            ui::ShowError(hwnd_, util::Tr(L"The tab couldn't be opened."));
        }
        return -1;
    }
    if (created)
    {
        *created = tree;
    }
    return index;
}

bool MainWindow::Impl::OpenLocalRegistryTab(REGSAM view, const RegistryTree** created)
{
    if (!tab_)
    {
        return false;
    }
    const int index = AddRegistryTab(RegistryMode::kLocal, util::Tr(L"Local Registry"), created);
    if (index < 0)
    {
        return false;
    }
    tabs_[static_cast<size_t>(index)].registry_view = view;
    RefreshRegistryTabLabels();
    if (view)
    {
        ShowSession(LocalViewSession(view));
    }
    else
    {
        SwitchToLocalRegistry();
    }
    RestoreRegistryTabState(index);
    ApplyViewVisibility();
    UpdateSearchResultsView();
    UpdateStatus();
    return TabCtrl_GetCurSel(tab_) == index;
}

int MainWindow::Impl::CurrentRegistryTabIndex() const
{
    if (!tab_)
    {
        return -1;
    }
    int index = TabCtrl_GetCurSel(tab_);
    if (index < 0)
    {
        return -1;
    }
    if (!IsTabKind(index, TabEntry::Kind::kSearch) && !IsTabKind(index, TabEntry::Kind::kRegFile))
    {
        return index;
    }
    return FindFirstRegistryTabIndex();
}

void MainWindow::Impl::UpdateRegistryTabEntry(RegistryMode mode, const std::wstring& offline_path, const std::wstring& remote_machine)
{
    int index = CurrentRegistryTabIndex();
    if (index < 0 || static_cast<size_t>(index) >= tabs_.size())
    {
        return;
    }
    TabEntry& entry = tabs_[static_cast<size_t>(index)];
    if (entry.kind != TabEntry::Kind::kRegistry)
    {
        return;
    }
    entry.registry_mode = mode;
    entry.offline_path = offline_path;
    entry.remote_machine = remote_machine;
}

void MainWindow::Impl::UpdateTabWidth()
{
    if (!tab_)
    {
        return;
    }
    int count = TabCtrl_GetItemCount(tab_);
    if (count <= 0)
    {
        return;
    }
    win32ui::RefreshTabStrip(tab_);
    tab_height_ = win32ui::TabStripRowHeight(tab_);
    if (hwnd_)
    {
        RECT rect = {};
        GetClientRect(hwnd_, &rect);
        if (rect.right > 0 && rect.bottom > 0)
        {
            LayoutControls(rect.right, rect.bottom);
        }
    }
}

bool MainWindow::Impl::ActivateTabIndex(int index)
{
    if (!tab_ || index < 0 || index >= TabCtrl_GetItemCount(tab_))
    {
        return false;
    }
    if (index == TabCtrl_GetCurSel(tab_))
    {
        return true;
    }
    SelectTabIndex(index);
    ApplyTabSelection(index);
    ApplyViewVisibility();
    UpdateSearchResultsView();
    UpdateStatus();
    return TabCtrl_GetCurSel(tab_) == index;
}

bool MainWindow::Impl::HandleTabCommand(int command_id)
{
    if (!tab_)
    {
        return true;
    }
    if (command_id >= cmd::kTabSelectBase && command_id <= cmd::kTabSelectMax)
    {
        ActivateTabIndex(command_id - cmd::kTabSelectBase);
        return true;
    }
    const int count = TabCtrl_GetItemCount(tab_);
    switch (command_id)
    {
    case cmd::kTabClose:
        CloseTab(TabCtrl_GetCurSel(tab_));
        return true;
    case cmd::kTabNext:
    case cmd::kTabPrevious:
        if (count > 1)
        {
            const int step = command_id == cmd::kTabNext ? 1 : count - 1;
            ActivateTabIndex((TabCtrl_GetCurSel(tab_) + step) % count);
        }
        return true;
    default:
        return false;
    }
}

bool MainWindow::Impl::SelectInFocusedList(bool invert)
{
    HWND focus = GetFocus();
    if (!focus)
    {
        return false;
    }
    if (focus != browse_.values().hwnd() && focus != history_list_ && focus != search_results_list_)
    {
        return false;
    }
    int count = ListView_GetItemCount(focus);
    if (count <= 0)
    {
        return true;
    }
    const bool value_list = focus == browse_.values().hwnd();
    const bool was_updating = updating_value_list_;
    if (value_list)
    {
        updating_value_list_ = true;
    }
    if (invert)
    {
        win32ui::InvertListSelection(focus);
    }
    else
    {
        win32ui::SelectAllListItems(focus);
    }
    if (value_list)
    {
        updating_value_list_ = was_updating;
        if (!was_updating)
        {
            UpdateStatus();
        }
    }
    return true;
}

} // namespace regkit
