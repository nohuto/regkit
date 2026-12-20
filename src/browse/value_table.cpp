// Copyright (C) 2026 nohuto
// SPDX-License-Identifier: AGPL-3.0-or-later

#include "browse/value_table.h"

#include <win32ui/list_view/list_view.h>
#include <win32ui/system/strings.h>

#include <algorithm>
#include <iterator>
#include <numeric>
#include <set>
#include <string_view>
#include <tuple>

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

void ValueList::Create(HWND parent, HINSTANCE instance, int control_id)
{
    hwnd_ = CreateWindowExW(
        0,
        WC_LISTVIEWW,
        L"",
        WS_CHILD | WS_VISIBLE | WS_CLIPSIBLINGS | LVS_REPORT | LVS_SHOWSELALWAYS | LVS_OWNERDATA | LVS_EDITLABELS | LVS_SHAREIMAGELISTS,
        0,
        0,
        100,
        100,
        parent,
        reinterpret_cast<HMENU>(static_cast<INT_PTR>(control_id)),
        instance,
        nullptr
    );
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
        using Identity = std::tuple<LPARAM, std::wstring, bool>;
        const win32ui::ListSelection before = win32ui::CaptureListSelection(hwnd_);
        const auto identity_at = [this](int index) {
            const ListRow* row = RowAt(index);
            return row ? Identity(row->kind, row->extra, row->kind == rowkind::kValue && row->simulated) : Identity(-1, L"", false);
        };
        std::set<Identity> selected;
        for (int i = 0, count = before.all ? static_cast<int>(visible_indices_.size()) : 0; i < count; ++i)
        {
            selected.insert(identity_at(i));
        }
        for (const int i : before.rows)
        {
            selected.insert(identity_at(i));
        }
        const Identity focused = identity_at(before.focused);
        const Identity mark = identity_at(before.mark);
        SetRows(std::move(rows));
        win32ui::ListSelection after;
        for (int i = 0; i < static_cast<int>(visible_indices_.size()); ++i)
        {
            const Identity identity = identity_at(i);
            if (selected.contains(identity))
            {
                after.rows.push_back(i);
            }
            after.focused = focused == identity ? i : after.focused;
            after.mark = mark == identity ? i : after.mark;
        }
        win32ui::ApplyListSelection(hwnd_, after);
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
    if (hwnd_)
    {
        ListView_SetItemCountEx(hwnd_, static_cast<int>(visible_indices_.size()), LVSICF_NOINVALIDATEALL | LVSICF_NOSCROLL);
        ListView_RedrawItems(hwnd_, visible_index, visible_index);
    }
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
    if (filter_text_ == text)
    {
        return;
    }
    filter_text_ = text;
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
    if (filter_text_.empty())
    {
        for (size_t i = 0; i < rows_.size(); ++i)
        {
            visible_indices_.push_back(static_cast<int>(i));
        }
    }
    else
    {
        std::wstring filter = win32ui::ToLowerText(filter_text_);
        for (size_t i = 0; i < rows_.size(); ++i)
        {
            if (filter_cache_[i].empty())
            {
                filter_cache_[i] = BuildSearchText(rows_[i]);
            }
            if (filter_cache_[i].find(filter) != std::wstring::npos)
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
    if (!row || rows_.empty())
    {
        return;
    }
    const ListRow* first = rows_.data();
    const ListRow* last = first + rows_.size();
    if (row < first || row >= last)
    {
        return;
    }
    size_t index = static_cast<size_t>(row - first);
    if (index < filter_cache_.size())
    {
        filter_cache_[index].clear();
    }
}

bool ValueList::HasFilter() const
{
    return !filter_text_.empty();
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
    int mapped = visible_indices_[static_cast<size_t>(index)];
    if (mapped < 0 || static_cast<size_t>(mapped) >= rows_.size())
    {
        return nullptr;
    }
    return &rows_[static_cast<size_t>(mapped)];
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
