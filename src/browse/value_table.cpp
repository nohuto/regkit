// Copyright (C) 2026 nohuto
// SPDX-License-Identifier: AGPL-3.0-or-later

#include "browse/value_table.h"

#include "win32/translation.h"

#include <win32ui/dialog/dialog_layout.h>
#include <win32ui/list_view/keyed_selection.h>
#include <win32ui/list_view/list_view.h>
#include <win32ui/system/strings.h>

#include <algorithm>
#include <iterator>
#include <numeric>
#include <string_view>

namespace regkit
{

namespace
{

std::wstring BuildSearchText(const ListRow& row)
{
    const std::wstring_view fields[] = {row.name, row.type, row.data, row.default_data, row.read_on_boot, row.extra, row.size, row.date, row.details, row.comment};
    size_t reserve = std::size(fields);
    for (const auto field : fields)
    {
        reserve += field.size();
    }
    std::wstring text;
    text.reserve(reserve);
    for (const auto field : fields)
    {
        if (field.empty())
        {
            continue;
        }
        if (!text.empty())
        {
            text.push_back(L'\x1f');
        }
        text.append(win32ui::ToLowerText(field));
    }
    return text;
}

} // namespace

void ValueList::Create(HWND parent, int control_id)
{
    hwnd_ = win32ui::CreateControl(parent, WC_LISTVIEWW, util::Tr(L"Value List"), WS_CLIPSIBLINGS | LVS_REPORT | LVS_SHOWSELALWAYS | LVS_OWNERDATA | LVS_EDITLABELS | LVS_SHAREIMAGELISTS, control_id);
}

HWND ValueList::hwnd() const
{
    return hwnd_;
}

void ValueList::SetRows(std::vector<ListRow> rows)
{
    rows_ = std::move(rows);
    filter_cache_.clear();
    filter_cache_.resize(rows_.size());
    visible_indices_.clear();
    RebuildFilter();
}

bool ValueList::MergeRows(std::vector<ListRow> rows)
{
    const auto same = [](const ListRow& left, const ListRow& right) {
        return left.kind == right.kind && left.extra == right.extra && (left.kind != rowkind::kValue || left.simulated == right.simulated);
    };
    if (HasFilter() || !std::equal(rows.begin(), rows.end(), rows_.begin(), rows_.end(), same))
    {
        ListView_CancelEditLabel(hwnd_);
        const auto key_at = [this](int row) { return RowKey(row); };
        const auto selection = win32ui::CaptureKeyedSelection(hwnd_, key_at);
        SetRows(std::move(rows));
        win32ui::RestoreKeyedSelection(hwnd_, selection, key_at);
        return false;
    }
    for (size_t i = 0; i < rows.size(); ++i)
    {
        if (!(rows[i] == rows_[i]))
        {
            rows_[i] = std::move(rows[i]);
            filter_cache_[i].clear();
            ListView_RedrawItems(hwnd_, static_cast<int>(i), static_cast<int>(i));
        }
    }
    return true;
}

void ValueList::AppendRow(ListRow row)
{
    const int row_index = static_cast<int>(rows_.size());
    rows_.emplace_back(std::move(row));
    filter_cache_.emplace_back();
    visible_indices_.push_back(row_index);
    const int visible_index = static_cast<int>(visible_indices_.size() - 1);
    ListView_SetItemCountEx(hwnd_, static_cast<int>(visible_indices_.size()), LVSICF_NOINVALIDATEALL | LVSICF_NOSCROLL);
    ListView_RedrawItems(hwnd_, visible_index, visible_index);
}

void ValueList::SetImageList(HIMAGELIST image_list)
{
    ListView_SetImageList(hwnd_, image_list, LVSIL_SMALL);
}

void ValueList::Clear()
{
    rows_.clear();
    visible_indices_.clear();
    filter_cache_.clear();
    ListView_SetItemCountEx(hwnd_, 0, LVSICF_NOINVALIDATEALL | LVSICF_NOSCROLL);
    RedrawWindow(hwnd_, nullptr, nullptr, RDW_INVALIDATE | RDW_NOERASE);
}

void ValueList::SetFilter(std::wstring_view text)
{
    std::wstring filter = win32ui::ToLowerText(text);
    if (filter_ == filter)
    {
        return;
    }
    filter_ = std::move(filter);
    RebuildFilter();
}

void ValueList::RebuildFilter()
{
    const std::vector<int> previous = std::move(visible_indices_);
    const int count = static_cast<int>(previous.size());
    win32ui::ListSelection selection = win32ui::CaptureListSelection(hwnd_);
    if (selection.all)
    {
        selection.all = false;
        selection.rows.resize(previous.size());
        std::iota(selection.rows.begin(), selection.rows.end(), 0);
    }
    visible_indices_.clear();
    visible_indices_.reserve(rows_.size());
    if (filter_.empty())
    {
        for (size_t i = 0; i < rows_.size(); ++i)
        {
            visible_indices_.push_back(static_cast<int>(i));
        }
    }
    else
    {
        for (size_t i = 0; i < rows_.size(); ++i)
        {
            if (filter_cache_[i].empty())
            {
                filter_cache_[i] = BuildSearchText(rows_[i]);
            }
            if (filter_cache_[i].find(filter_) != std::wstring::npos)
            {
                visible_indices_.push_back(static_cast<int>(i));
            }
        }
    }
    ListView_SetItemCountEx(hwnd_, static_cast<int>(visible_indices_.size()), LVSICF_NOINVALIDATEALL | LVSICF_NOSCROLL);
    bool moved = false;
    const auto remap = [&](int* index) {
        if (*index < 0)
        {
            return;
        }
        const int old_row = *index < count ? previous[static_cast<size_t>(*index)] : -1;
        const auto it = std::lower_bound(visible_indices_.begin(), visible_indices_.end(), old_row);
        const int next = old_row >= 0 && it != visible_indices_.end() && *it == old_row ? static_cast<int>(it - visible_indices_.begin()) : -1;
        moved |= next != *index;
        *index = next;
    };
    remap(&selection.focused);
    remap(&selection.mark);
    for (int& index : selection.rows)
    {
        remap(&index);
    }
    if (moved)
    {
        win32ui::ApplyListSelection(hwnd_, selection);
    }
    RedrawWindow(hwnd_, nullptr, nullptr, RDW_INVALIDATE | RDW_NOERASE);
}

void ValueList::RefreshFilter()
{
    if (HasFilter())
    {
        RebuildFilter();
    }
}

void ValueList::InvalidateFilterCache()
{
    std::ranges::fill(filter_cache_, std::wstring());
}

void ValueList::InvalidateFilterCache(const ListRow* row)
{
    filter_cache_[static_cast<size_t>(row - rows_.data())].clear();
}

bool ValueList::HasFilter() const
{
    return !filter_.empty();
}

const std::wstring& ValueList::filter() const
{
    return filter_;
}

size_t ValueList::RowCount() const
{
    return visible_indices_.size();
}

const ListRow* ValueList::RowAt(int index) const
{
    if (index < 0 || static_cast<size_t>(index) >= visible_indices_.size())
    {
        return nullptr;
    }
    return &rows_[static_cast<size_t>(visible_indices_[static_cast<size_t>(index)])];
}

std::wstring ValueList::RowKey(int index) const
{
    const ListRow* row = RowAt(index);
    if (!row)
    {
        return {};
    }
    return std::to_wstring(static_cast<long long>(row->kind)) + (row->kind == rowkind::kValue && row->simulated ? L"link|" : L"|") + row->extra;
}

ListRow* ValueList::MutableRowAt(int index)
{
    return const_cast<ListRow*>(RowAt(index));
}

std::vector<ListRow>& ValueList::rows()
{
    return rows_;
}

} // namespace regkit
