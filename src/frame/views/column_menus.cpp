// Copyright (C) 2026 nohuto
// SPDX-License-Identifier: AGPL-3.0-or-later

#include "frame/window_impl.h"

#include "frame/detail/draw_detail.h"
#include "ui/column_set.h"

#include <win32ui/list_view/list_view.h>

namespace regkit
{

ui::ColumnSet* MainWindow::Impl::ColumnSetFor(HWND list)
{
    if (list == browse_.values().hwnd())
    {
        return &browse_.columns();
    }
    if (list == history_list_)
    {
        return &history_columns_;
    }
    if (list == search_results_list_)
    {
        return compare_columns_active_ ? &compare_columns_ : &search_columns_;
    }
    return nullptr;
}

void MainWindow::Impl::OnListColumnsChanged(HWND list)
{
    ui::ColumnSet* set = ColumnSetFor(list);
    if (!set)
    {
        return;
    }
    const std::vector<win32ui::ListColumn> columns = win32ui::ListColumns(list);
    bool load_metadata = false;
    for (size_t i = 0; i < columns.size() && i < set->items.size(); ++i)
    {
        // unavailable columns retain user visibility choices for other views
        if (!columns[i].available)
        {
            continue;
        }
        if (columns[i].visible && !set->items[i].visible && (i == window_detail::kValueColDate || i == window_detail::kValueColDetails))
        {
            load_metadata = true;
        }
        set->items[i].visible = columns[i].visible;
        // saved widths use DIPs, hidden columns report their last visible width
        set->items[i].width_dip = columns[i].width_dip > 0 ? columns[i].width_dip : set->items[i].width_dip;
    }
    if (list == browse_.values().hwnd())
    {
        if (load_metadata && settings_.show_keys_in_list && browse_.current_node())
        {
            merge_value_list_ = true;
            UpdateValueListForNode(browse_.current_node());
        }
        SaveSettings();
    }
}

bool MainWindow::Impl::AttachMainList(HWND list)
{
    if (!main_list_hooks_.cell_text)
    {
        main_list_hooks_.context = this;
        main_list_hooks_.cell_text = [](void* context, HWND target, int row, int subitem, std::wstring* buffer) { return static_cast<MainWindow::Impl*>(context)->ListCellText(target, row, subitem, buffer); };
        main_list_hooks_.columns_changed = [](void* context, HWND target) { static_cast<MainWindow::Impl*>(context)->OnListColumnsChanged(target); };
        main_list_hooks_.selection_changed = [](void* context, HWND) { SendMessageW(static_cast<MainWindow::Impl*>(context)->hwnd_, frame::message_id::kStatusUpdate, 0, 0); };
        main_list_hooks_.row_matches = [](void* context, HWND target, int row, std::vector<win32ui::ListMatch>* matches) { static_cast<MainWindow::Impl*>(context)->ListRowMatches(target, row, matches); };
    }
    if (!win32ui::AttachListView(list, &main_list_hooks_))
    {
        return false;
    }
    win32ui::ShowListGridButton(list);
    return true;
}

} // namespace regkit
