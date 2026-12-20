// Copyright (C) 2026 nohuto
// SPDX-License-Identifier: AGPL-3.0-or-later

#include "frame/window_impl.h"

#include "registry/registry_path.h"

#include <win32ui/list_view/list_view.h>
#include <win32ui/system/strings.h>

#include <utility>

namespace regkit
{

void MainWindow::Impl::ClearValueFilter(bool focus_values)
{
    if (!browse_.filter())
    {
        return;
    }
    if (GetWindowTextLengthW(browse_.filter()) > 0)
    {
        SetWindowTextW(browse_.filter(), L"");
    }
    browse_.values().SetFilter(std::wstring());
    UpdateStatus();
    if (focus_values)
    {
        FocusPane(browse_.values().hwnd());
    }
}

bool MainWindow::Impl::SelectChildKey(const RegistryNode& parent, std::wstring_view name)
{
    if (name.empty())
    {
        return false;
    }
    std::wstring path = registry_path::Build(parent);
    if (path.empty())
    {
        return false;
    }
    path.append(L"\\");
    path.append(name);
    return SelectTreePath(path);
}

std::wstring MainWindow::Impl::TreeNeighbourPath(HTREEITEM item)
{
    HWND tree = browse_.tree().hwnd();
    if (!tree || !item)
    {
        return std::wstring();
    }
    HTREEITEM next = TreeView_GetNextSibling(tree, item);
    if (!next)
    {
        next = TreeView_GetPrevSibling(tree, item);
    }
    if (!next)
    {
        next = TreeView_GetParent(tree, item);
    }
    RegistryNode* node = next ? browse_.tree().NodeFromItem(next) : nullptr;
    return node ? registry_path::Build(*node) : std::wstring();
}

bool MainWindow::Impl::SelectTreePath(const std::wstring& path, const std::wstring* raw_subkey)
{
    const HTREEITEM item = FindTreeItem(path, true, raw_subkey);
    if (!item)
    {
        return false;
    }
    if (raw_subkey)
    {
        const auto* node = browse_.tree().NodeFromItem(item);
        if (!node || !win32ui::EqualsInsensitive(node->subkey, *raw_subkey) || !RegistryStore::KeyExists(*node))
        {
            return false;
        }
    }
    TreeView_SelectItem(browse_.tree().hwnd(), item);
    TreeView_EnsureVisible(browse_.tree().hwnd(), item);
    return true;
}

void MainWindow::Impl::SelectValueWhenReady(std::wstring_view name)
{
    // a tab's restored filter must not hide an explicit target
    ClearValueFilter(false);
    pending_value_ = PendingValue{std::wstring(name)};
    FocusPane(browse_.values().hwnd());
    if (!value_list_loading_ && browse_.SelectValue(name))
    {
        pending_value_.reset();
    }
}

void MainWindow::Impl::RestoreValueSelection()
{
    HWND list = browse_.values().hwnd();
    std::vector<std::wstring> names;
    names.swap(pending_value_selection_);
    const bool select_link = std::exchange(pending_link_selection_, false);
    const int top = pending_value_top_index_;
    pending_value_top_index_ = 0;
    pending_value_selection_key_.clear();
    if (!list)
    {
        return;
    }
    std::unordered_multiset<std::wstring> wanted(names.begin(), names.end());
    if (select_link)
    {
        wanted.extract(L"SymbolicLinkValue");
    }
    win32ui::ListSelection selection;
    int link = -1;
    const int rows = static_cast<int>(browse_.values().RowCount());
    for (int row_index = 0; row_index < rows && (!wanted.empty() || (select_link && link < 0)); ++row_index)
    {
        const ListRow* row = browse_.values().RowAt(row_index);
        if (!row || row->kind != rowkind::kValue)
        {
            continue;
        }
        if (row->simulated)
        {
            link = row_index;
            continue;
        }
        if (const auto match = wanted.find(row->extra); match != wanted.end())
        {
            selection.rows.push_back(row_index);
            wanted.erase(match);
        }
    }
    if (link >= 0 && (select_link || wanted.contains(browse_.values().RowAt(link)->extra)))
    {
        selection.rows.insert(std::lower_bound(selection.rows.begin(), selection.rows.end(), link), link);
    }
    selection.focused = selection.rows.empty() ? -1 : selection.rows.front();
    selection.mark = selection.focused;
    win32ui::ApplyListSelection(list, selection);
    // the saved index comes from a file, the pixel offset must stay in range
    const long long rows_to_scroll = static_cast<long long>(std::min(top, rows)) - ListView_GetTopIndex(list);
    if (top > 0 && rows_to_scroll != 0)
    {
        RECT bounds = {};
        if (ListView_GetItemRect(list, 0, &bounds, LVIR_BOUNDS))
        {
            const int height = bounds.bottom - bounds.top;
            if (height > 0)
            {
                ListView_Scroll(list, 0, static_cast<int>(std::clamp<long long>(rows_to_scroll * height, INT_MIN, INT_MAX)));
            }
        }
    }
}

void MainWindow::Impl::SelectValueAfterRefresh(std::wstring_view name)
{
    if (!browse_.current_node())
    {
        return;
    }
    retained_value_name_ = name;
    retained_value_link_ = false;
    retained_value_key_path_ = registry_path::Build(*browse_.current_node());
}

void MainWindow::Impl::SelectListRowAtIndex(HWND list, int index)
{
    if (!list || index < 0)
    {
        return;
    }
    const int count = ListView_GetItemCount(list);
    if (count <= 0)
    {
        return;
    }
    win32ui::SelectOnlyListRow(list, std::min(index, count - 1));
}

} // namespace regkit
