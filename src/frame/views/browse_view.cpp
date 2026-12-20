// Copyright (C) 2026 nohuto
// SPDX-License-Identifier: AGPL-3.0-or-later

#include "frame/window_impl.h"

#include "frame/detail/draw_detail.h"
#include "registry/registry_path.h"
#include "trace/trace_paths.h"
#include "ui/feedback.h"
#include "win32/translation.h"

#include <win32ui/list_view/list_view.h>
#include <win32ui/list_view/sort.h>
#include <win32ui/window.h>

#include <algorithm>
#include <functional>
#include <iterator>

namespace regkit
{
using namespace window_detail;

void MainWindow::Impl::CreateValueColumns()
{
    browse_.columns().Reset({
        {.title = util::Tr(L"Name"), .width_dip = 260},
        {.title = util::Tr(L"Type"), .width_dip = 120},
        {.title = util::Tr(L"Data"), .width_dip = 160},
        {.title = util::Tr(L"Default"), .width_dip = 200},
        {.title = util::Tr(L"Read on boot"), .width_dip = 110},
        {.title = util::Tr(L"Size"), .width_dip = 70, .format = LVCFMT_RIGHT},
        {.title = util::Tr(L"Date Modified"), .width_dip = 140},
        {.title = util::Tr(L"Details"), .width_dip = 160},
        {.title = util::Tr(L"Comment"), .width_dip = 220},
    });
    const auto widths = std::move(settings_.value_column_widths);
    const auto visible = std::move(settings_.value_column_visible);
    auto& columns = browse_.columns().items;
    for (size_t i = 0; i < columns.size(); ++i)
    {
        if (i < widths.size() && widths[i] > 0)
        {
            columns[i].width_dip = widths[i];
        }
        if (i < visible.size())
        {
            columns[i].visible = visible[i];
        }
    }
    ApplyValueColumns();
}

void MainWindow::Impl::CreateHistoryColumns()
{
    history_columns_.Reset({
        {.title = util::Tr(L"Time"), .width_dip = 140},
        {.title = util::Tr(L"Action"), .width_dip = 280},
        {.title = util::Tr(L"Old Data"), .width_dip = 220},
        {.title = util::Tr(L"New Data"), .width_dip = 220},
    });
    ApplyHistoryColumns();
}

namespace
{

constexpr const wchar_t* kCompareTitles[] = {util::TrNoop(L"First Entry"), util::TrNoop(L"Second Entry")};

// hidden and unavailable columns stay at width 0, unavailable ones also leave the header menu
void ApplyListColumns(HWND list, const ui::ColumnSet& set, const std::function<bool(size_t)>& unavailable = nullptr)
{
    std::vector<win32ui::ListColumn> columns = set.items;
    for (size_t i = 0; i < columns.size(); ++i)
    {
        columns[i].available = !unavailable || !unavailable(i);
    }
    const win32ui::RedrawScope list_redraw(list, RDW_INVALIDATE | RDW_NOERASE | RDW_ALLCHILDREN);
    const win32ui::RedrawScope header_redraw(ListView_GetHeader(list), 0);
    win32ui::SetListColumns(list, columns);
}

} // namespace

void MainWindow::Impl::ApplyValueColumns()
{
    HWND list = browse_.values().hwnd();
    if (!list)
    {
        return;
    }
    ApplyListColumns(list, browse_.columns(), [this](size_t index) { return settings_.simple_mode && index > kValueColData; });
    win32ui::UpdateListViewSort(list, browse_.columns().sort_column, browse_.columns().sort_ascending);
}

void MainWindow::Impl::ApplyHistoryColumns()
{
    if (!history_list_)
    {
        return;
    }
    ApplyListColumns(history_list_, history_columns_);
    win32ui::UpdateListViewSort(history_list_, history_sort_column_, history_sort_ascending_);
}

void MainWindow::Impl::CreateSearchColumns()
{
    if (!search_results_list_)
    {
        return;
    }
    search_columns_.Reset({
        {.title = util::Tr(L"Path"), .width_dip = 320},
        {.title = util::Tr(L"Value"), .width_dip = 180},
        {.title = util::Tr(L"Type"), .width_dip = 110},
        {.title = util::Tr(L"Data"), .width_dip = 360},
        {.title = util::Tr(L"Size"), .width_dip = 80, .format = LVCFMT_RIGHT},
        {.title = util::Tr(L"Date Modified"), .width_dip = 150},
        {.title = util::Tr(L"Source"), .width_dip = 190},
    });
    compare_columns_.Reset({
        {.title = util::Tr(L"Path"), .width_dip = 320},
        {.title = util::Tr(L"Value"), .width_dip = 180},
        {.title = util::Tr(kCompareTitles[0]), .width_dip = 320},
        {.title = util::Tr(kCompareTitles[1]), .width_dip = 320},
        {.title = util::Tr(L"Result"), .width_dip = 90},
    });
    ApplySearchColumns(nullptr, false);
}

void MainWindow::Impl::ApplySearchColumns(const SearchTab* compare_tab, bool show_result)
{
    if (compare_tab && compare_columns_.items.size() >= 4)
    {
        for (size_t side = 0; side < std::size(kCompareTitles); ++side)
        {
            std::wstring& title = compare_columns_.items[side + 2].title;
            title = util::Tr(kCompareTitles[side]);
            if (side < compare_tab->sources.size())
            {
                title += L" (" + search::SourceLabel(compare_tab->sources[side]) + L")";
            }
        }
    }
    ApplyListColumns(search_results_list_, compare_tab ? compare_columns_ : search_columns_, [&](size_t index) { return compare_tab && index == 4 && !show_result; });
    compare_columns_active_ = compare_tab != nullptr;
    compare_result_column_active_ = show_result;
}

void MainWindow::Impl::WatchCurrentKey()
{
    const RegistryNode* node = browse_.current_node();
    const bool live = node && session_->mode == RegistryMode::kLocal && !node->simulated && !RegistryStore::IsVirtualRoot(node->root) &&
                      !RegistryStore::IsOfflineRoot(node->root) && node->root != HKEY_PERFORMANCE_DATA && node->root != HKEY_PERFORMANCE_TEXT &&
                      node->root != HKEY_PERFORMANCE_NLSTEXT;
    const uint64_t watched = key_watcher_.generation();
    if (settings_.auto_refresh && live)
    {
        key_watcher_.Watch(hwnd_, frame::message_id::kRegistryChanged, node->root, node->subkey, ViewOf(*node));
    }
    else
    {
        key_watcher_.Stop();
    }
    if (key_watcher_.generation() != watched && auto_refresh_timer_)
    {
        KillTimer(hwnd_, auto_refresh_timer_);
        auto_refresh_timer_ = 0;
        auto_refresh_pending_ = false;
    }
}

void MainWindow::Impl::ApplyAutoRefresh()
{
    RegistryNode* node = browse_.current_node();
    HWND tree = browse_.tree().hwnd();
    auto_refresh_pending_ = node && (TreeView_GetEditControl(tree) || ListView_GetEditControl(browse_.values().hwnd()) || !pending_value_list_name_.empty());
    if (auto_refresh_pending_ || value_list_loading_)
    {
        return;
    }
    KillTimer(hwnd_, auto_refresh_timer_);
    auto_refresh_timer_ = 0;
    if (!node)
    {
        return;
    }
    key_watcher_.Rearm();
    auto_refresh_tick_ = GetTickCount64();
    HTREEITEM item = TreeView_GetSelection(tree);
    if (item && (node->children_loaded || node->has_children == 0 || TreeView_GetItemState(tree, item, TVIS_EXPANDED)))
    {
        std::vector<std::wstring> shown;
        for (HTREEITEM child = TreeView_GetChild(tree, item); child; child = TreeView_GetNextSibling(tree, child))
        {
            const RegistryNode* entry = browse_.tree().NodeFromItem(child);
            if (entry && !entry->simulated)
            {
                shown.push_back(registry_path::Leaf(entry->subkey));
            }
        }
        std::vector<std::wstring> current = RegistryStore::EnumSubKeyNames(*node, false);
        registry_path::SortNames(&shown);
        registry_path::SortNames(&current);
        if (shown != current)
        {
            RefreshTreeSelection();
        }
    }
    merge_value_list_ = true;
    UpdateValueListForNode(browse_.current_node());
}

void MainWindow::Impl::FinishValueListLoad(bool success)
{
    value_list_loading_ = false;
    if (!success)
    {
        pending_value_.reset();
        if (auto_refresh_pending_ && !pending_value_list_name_.empty())
        {
            PostMessageW(hwnd_, WM_TIMER, auto_refresh_timer_, 0);
        }
        pending_value_list_kind_ = 0;
        pending_value_list_name_.clear();
    }
}

void MainWindow::Impl::UpdateValueListForNode(RegistryNode* node)
{
    if (updating_value_list_)
    {
        return;
    }
    const bool merge = merge_value_list_ && node;
    merge_value_list_ = false;
    WatchCurrentKey();
    updating_value_list_ = true;
    appended_value_name_.clear();
    retained_value_name_.clear();
    retained_value_link_ = false;
    retained_value_key_path_.clear();
    retained_value_index_ = -1;
    if (browse_.current_node())
    {
        int selected = ListView_GetNextItem(browse_.values().hwnd(), -1, LVNI_SELECTED);
        if (selected >= 0 && ListView_GetNextItem(browse_.values().hwnd(), selected, LVNI_SELECTED) < 0)
        {
            if (const ListRow* row = browse_.values().RowAt(selected); row && row->kind == rowkind::kValue)
            {
                retained_value_index_ = selected;
                retained_value_key_path_ = registry_path::Build(*browse_.current_node());
                retained_value_name_ = row->extra;
                retained_value_link_ = row->simulated;
            }
        }
    }
    uint64_t generation = value_list_generation_.fetch_add(1) + 1;
    merge_value_list_generation_ = merge ? generation : 0;
    HWND list_hwnd = IsSearchTabSelected() ? nullptr : browse_.values().hwnd();
    if (!merge)
    {
        if (list_hwnd)
        {
            SendMessageW(list_hwnd, WM_SETREDRAW, FALSE, 0);
        }
        browse_.values().Clear();
        current_key_count_ = 0;
        current_value_count_ = 0;
    }
    if (!node)
    {
        if (list_hwnd && !jump_ui_batch_active_)
        {
            SendMessageW(list_hwnd, WM_SETREDRAW, TRUE, 0);
            RedrawWindow(list_hwnd, nullptr, nullptr, RDW_INVALIDATE | RDW_NOERASE);
        }
        UpdateStatus();
        updating_value_list_ = false;
        FinishValueListLoad(false);
        return;
    }

    RegistryNode snapshot = *node;
    RecordNavigation(registry_path::Build(snapshot));
    const std::wstring lookup_path = frame::SourceLists::SourceLookupPath(snapshot);
    std::wstring trace_path_lower = trace::LookupPathLower(lookup_path, true);
    std::wstring default_path_lower = trace::LookupPathLower(lookup_path, false);
    const bool is_reg_file = ShowsRegFile();
    auto trace_data_list = is_reg_file ? std::vector<frame::SourceLists::ActiveTrace>() : sources_.traces();
    auto default_data_list = is_reg_file ? std::vector<frame::SourceLists::ActiveDefault>() : sources_.defaults();
    bool show_simulated_keys = settings_.show_simulated_keys && !is_reg_file;
    constexpr size_t kDateColumn = static_cast<size_t>(kValueColDate);
    bool include_dates = browse_.columns().SortsBy(static_cast<int>(kDateColumn));
    if (kDateColumn < browse_.columns().items.size() && browse_.columns().items[kDateColumn].visible)
    {
        include_dates = true;
    }
    constexpr size_t kDetailsColumn = static_cast<size_t>(kValueColDetails);
    bool include_details = browse_.columns().SortsBy(static_cast<int>(kDetailsColumn));
    if (kDetailsColumn < browse_.columns().items.size() && browse_.columns().items[kDetailsColumn].visible)
    {
        include_details = true;
    }

    if (!merge)
    {
        if (list_hwnd && !jump_ui_batch_active_)
        {
            SendMessageW(list_hwnd, WM_SETREDRAW, TRUE, 0);
            RedrawWindow(list_hwnd, nullptr, nullptr, RDW_INVALIDATE | RDW_NOERASE);
        }
        value_list_error_ = ERROR_SUCCESS;
        UpdateStatus();
    }
    updating_value_list_ = false;
    value_list_loading_ = true;

    int sort_column = browse_.columns().sort_column;
    bool sort_ascending = browse_.columns().sort_ascending;
    bool show_keys_in_list = settings_.show_keys_in_list;
    if (show_keys_in_list)
    {
        EnsureHiveListLoaded();
    }
    if (!value_loader_.running())
    {
        StartValueListWorker();
    }
    auto task = std::make_unique<ValueListTask>();
    task->generation = generation;
    task->snapshot = snapshot;
    task->hold.sessions.push_back(session_);
    task->snapshot.root = task->hold.Hold(snapshot.root);
    task->trace_path_lower = std::move(trace_path_lower);
    task->default_path_lower = std::move(default_path_lower);
    task->include_dates = include_dates;
    task->sort_column = sort_column;
    task->sort_ascending = sort_ascending;
    task->sort_earlier = browse_.columns().sort_earlier;
    task->show_keys_in_list = show_keys_in_list;
    task->include_details = include_details;
    task->show_simulated_keys = show_simulated_keys;
    task->include_all_value_data = browse_.columns().SortsBy(kValueColData) || browse_.values().HasFilter();
    task->hwnd = hwnd_;
    task->trace_data_list = std::move(trace_data_list);
    task->default_data_list = std::move(default_data_list);
    task->hive_list = show_keys_in_list ? hive_list_ : nullptr;
    bool accepted = false;
    task->payload.reset(new (std::nothrow) ValueListPayload);
    if (task->payload)
    {
        value_loader_.Submit(std::move(task), &accepted);
    }
    if (!accepted)
    {
        FinishValueListLoad(false);
        value_list_error_ = ERROR_NOT_ENOUGH_MEMORY;
        UpdateStatus();
    }
}

void MainWindow::Impl::ScheduleValueListRename(LPARAM kind, std::wstring_view name)
{
    pending_value_list_kind_ = kind;
    pending_value_list_name_ = name;
    if (pending_value_ && pending_value_->command == 0)
    {
        pending_value_.reset();
    }
}

void MainWindow::Impl::RetryRename(HWND control, const wchar_t* text)
{
    // a rejected edit stays open until the notification returns
    retry_rename_text_ = text;
    PostMessageW(hwnd_, frame::message_id::kRetryRename, reinterpret_cast<WPARAM>(control), 0);
}

namespace
{

bool RevealValueCell(HWND list, RECT* cell)
{
    RECT client;
    if (!GetClientRect(list, &client) || !win32ui::ListColumnRect(list, 1, cell) || cell->right <= cell->left)
    {
        return false;
    }
    if (cell->left < 0 || (cell->left > 0 && cell->right > client.right))
    {
        const int scroll = cell->left < 0 ? cell->left : std::min(cell->left, cell->right - client.right);
        ListView_Scroll(list, scroll, 0);
        if (!win32ui::ListColumnRect(list, 1, cell))
        {
            return false;
        }
    }
    return IntersectRect(cell, cell, &client) != FALSE;
}

LRESULT CALLBACK ValueEditProc(HWND edit, UINT message, WPARAM wparam, LPARAM lparam, UINT_PTR id, DWORD_PTR)
{
    if (message == WM_WINDOWPOSCHANGING)
    {
        HWND list = GetParent(edit);
        RECT cell;
        RECT row;
        if (RevealValueCell(list, &cell) && ListView_GetItemRect(list, static_cast<int>(id), &row, LVIR_BOUNDS))
        {
            auto* pos = reinterpret_cast<WINDOWPOS*>(lparam);
            pos->flags &= ~(SWP_NOMOVE | SWP_NOSIZE);
            pos->x = cell.left;
            pos->y = row.top;
            pos->cx = cell.right - cell.left;
            pos->cy = row.bottom - row.top;
        }
    }
    return DefSubclassProc(edit, message, wparam, lparam);
}

} // namespace

void MainWindow::Impl::StartPendingValueListRename(const ValueTarget* target)
{
    if (target)
    {
        const auto& rows = ShownSearchTab()->results;
        const auto& value = target->values.front();
        const auto hit = std::ranges::find(rows, value.row_id, &search::Result::row_id);
        if (hit == rows.end() || !RegistryStore::QueryValue(target->node, value.name, nullptr))
        {
            ui::ShowError(hwnd_, util::Tr(L"Failed to read value."));
            return;
        }
        const int index = static_cast<int>(hit - rows.begin());
        const HWND list = search_results_list_;
        if (!search_columns_.items[1].visible)
        {
            auto columns = search_columns_;
            columns.items[1].visible = true;
            ApplyListColumns(list, columns);
        }
        SetFocus(list);
        win32ui::SelectOnlyListRow(list, index);
        RECT cell;
        value_rename_ = *target;
        const HWND edit = RevealValueCell(list, &cell) ? ListView_EditLabel(list, index) : nullptr;
        if (!edit || !SetWindowSubclass(edit, ValueEditProc, index, 0))
        {
            value_rename_.reset();
            ListView_CancelEditLabel(list);
            if (!search_columns_.items[1].visible)
            {
                ApplySearchColumns(nullptr, false);
            }
            return;
        }
        SetWindowTextW(edit, ValueEditName(value.name).c_str());
        SendMessageW(edit, EM_SETSEL, 0, -1);
        SetWindowPos(edit, nullptr, 0, 0, 0, 0, SWP_NOZORDER | SWP_NOACTIVATE | SWP_NOMOVE | SWP_NOSIZE);
        return;
    }
    if (pending_value_list_name_.empty() || !browse_.values().hwnd())
    {
        return;
    }
    if (auto_refresh_pending_)
    {
        PostMessageW(hwnd_, WM_TIMER, auto_refresh_timer_, 0);
    }
    if (pending_value_list_kind_ == rowkind::kKey && !settings_.show_keys_in_list)
    {
        pending_value_list_kind_ = 0;
        pending_value_list_name_.clear();
        return;
    }
    int index = -1;
    for (size_t i = 0; i < browse_.values().RowCount(); ++i)
    {
        const ListRow* row = browse_.values().RowAt(static_cast<int>(i));
        if (!row || row->kind != pending_value_list_kind_)
        {
            continue;
        }
        if (row->extra == pending_value_list_name_)
        {
            index = static_cast<int>(i);
            break;
        }
    }
    if (index >= 0 && IsWindowVisible(browse_.values().hwnd()))
    {
        SetFocus(browse_.values().hwnd());
        SelectListRowAtIndex(browse_.values().hwnd(), index);
        ListView_EditLabel(browse_.values().hwnd(), index);
    }
    pending_value_list_kind_ = 0;
    pending_value_list_name_.clear();
}

void MainWindow::Impl::ResetValueFilter()
{
    HWND filter = browse_.filter();
    if (!filter || GetWindowTextLengthW(filter) == 0)
    {
        return;
    }
    SetWindowTextW(filter, L"");
    browse_.values().SetFilter(std::wstring());
}

void MainWindow::Impl::FocusFirstValue()
{
    HWND list = browse_.values().hwnd();
    if (!list || ListView_GetItemCount(list) <= 0)
    {
        return;
    }
    SetFocus(list);
    SelectListRowAtIndex(list, 0);
}

void MainWindow::Impl::UpdateAddressBar(RegistryNode* node)
{
    HWND address = browse_.address();
    if (!address)
    {
        return;
    }
    const std::wstring path = node ? registry_path::Build(*node) : std::wstring();
    if (!win32ui::SetTextIfChanged(address, path.c_str()))
    {
        return;
    }
    const int end = static_cast<int>(path.size());
    SendMessageW(address, EM_SETSEL, end, end);
    SendMessageW(address, EM_SCROLLCARET, 0, 0);
    UpdateGoButtonState();
}

void MainWindow::Impl::UpdateGoButtonState()
{
    HWND go = browse_.go_button();
    if (go && win32ui::SetEnabled(go, GetWindowTextLengthW(browse_.address()) > 0))
    {
        InvalidateRect(go, nullptr, TRUE);
    }
}

} // namespace regkit
