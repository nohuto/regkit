// Copyright (C) 2026 nohuto
// SPDX-License-Identifier: AGPL-3.0-or-later

#include "frame/detail/control_detail.h"

#include "browse/value_table.h"
#include "frame/detail/draw_detail.h"
#include "registry/registry_path.h"
#include "registry/registry_store.h"
#include "registry/value_format.h"
#include "win32/translation.h"

#include <win32ui/list_view/sort.h>
#include <win32ui/system/date_time.h>
#include <win32ui/system/strings.h>
#include <win32ui/tree_view/tree_view.h>

#include <algorithm>
#include <cstdint>

namespace regkit::window_detail
{

std::wstring LeafName(const RegistryNode& node)
{
    if (node.subkey.empty())
    {
        return node.root_name.empty() ? registry_path::RootName(node.root) : node.root_name;
    }
    return registry_path::Leaf(node.subkey);
}

bool UseBinaryValueIcon(DWORD type)
{
    switch (type)
    {
    case REG_NONE:
    case REG_BINARY:
    case REG_DWORD:
    case REG_DWORD_BIG_ENDIAN:
    case REG_QWORD:
    case REG_RESOURCE_LIST:
    case REG_FULL_RESOURCE_DESCRIPTOR:
    case REG_RESOURCE_REQUIREMENTS_LIST:
    case REG_LINK:
        return true;
    default:
        return false;
    }
}

std::wstring FormatValuePreview(DWORD display_type, const BYTE* data, DWORD size)
{
    std::wstring text = value_format::DisplayData(display_type, data, std::min(size, kValuePreviewBytes));
    if (text.size() > kValuePreviewLimit)
    {
        text.resize(kValuePreviewLimit);
    }
    return text;
}

ListRow MakeValueListRow(const std::wstring& name, DWORD type, const BYTE* data, DWORD data_size, bool preview)
{
    ListRow row;
    row.name = name.empty() ? util::Tr(L"(Default)") : registry_path::DisplayName(name);
    row.type = value_format::TypeName(type);
    row.data_ready = data_size == 0 || data != nullptr;
    if (row.data_ready && data_size > 0)
    {
        row.data_preview = preview && data_size > kValuePreviewBytes;
        const DWORD display_type = row.data_preview && !value_format::HasTypedForm(value_format::NormalizeType(type), {data, data_size}) ? REG_BINARY : type;
        row.data = row.data_preview ? FormatValuePreview(display_type, data, data_size) : value_format::DisplayData(type, data, data_size);
    }
    row.image_index = UseBinaryValueIcon(type) ? kBinaryIconIndex : kValueIconIndex;
    row.kind = rowkind::kValue;
    row.extra = name;
    row.size = std::to_wstring(data_size);
    row.value_type = type;
    row.value_data_size = data_size;
    return row;
}

void UpdateLeafName(RegistryNode* node, const std::wstring& new_name)
{
    if (!node || node->subkey.empty())
    {
        return;
    }
    size_t pos = node->subkey.rfind(L'\\');
    if (pos == std::wstring::npos)
    {
        node->subkey = new_name;
    }
    else
    {
        node->subkey = node->subkey.substr(0, pos + 1) + new_name;
    }
}

std::wstring FormatFileTime(const FILETIME& filetime)
{
    if (filetime.dwLowDateTime == 0 && filetime.dwHighDateTime == 0)
    {
        return L"";
    }
    return win32ui::FormatFileTime(filetime);
}

std::wstring FormatCommentDisplay(const std::wstring& text)
{
    std::wstring out = win32ui::SingleLineText(text);
    out.erase(std::unique(out.begin(), out.end(), [](wchar_t left, wchar_t right) { return left == L' ' && right == L' '; }), out.end());
    return out;
}

const std::wstring& ValueRowFieldText(const ListRow& row, int subitem)
{
    switch (subitem)
    {
    case kValueColName:
        return row.name;
    case kValueColType:
        return row.type;
    case kValueColData:
        return row.data;
    case kValueColDefault:
        return row.default_data;
    case kValueColReadOnBoot:
        return row.read_on_boot;
    case kValueColSize:
        return row.size;
    case kValueColDate:
        return row.date;
    case kValueColDetails:
        return row.details;
    case kValueColComment:
        return row.comment;
    default:
        return row.extra;
    }
}

namespace
{

int CompareUint64(uint64_t left, uint64_t right)
{
    return (left > right) - (left < right);
}

int CompareValueRow(const ListRow& left, const ListRow& right, int column)
{
    switch (column)
    {
    case kValueColSize:
        if (left.size.empty() != right.size.empty())
        {
            return left.size.empty() ? 1 : -1;
        }
        return CompareUint64(left.value_data_size, right.value_data_size);
    case kValueColDate:
        if ((left.date_value == 0) != (right.date_value == 0))
        {
            return left.date_value == 0 ? 1 : -1;
        }
        return CompareUint64(left.date_value, right.date_value);
    case kValueColDetails:
        if (left.details.empty() != right.details.empty())
        {
            return left.details.empty() ? 1 : -1;
        }
        if (left.detail_key_count != right.detail_key_count)
        {
            return CompareUint64(left.detail_key_count, right.detail_key_count);
        }
        return CompareUint64(left.detail_value_count, right.detail_value_count);
    default:
        if (column < kValueColName || column > kValueColComment)
        {
            column = kValueColName;
        }
        return win32ui::CompareListText(ValueRowFieldText(left, column), ValueRowFieldText(right, column));
    }
}

} // namespace

void SortValueRows(std::vector<ListRow>* rows, int column, bool ascending, const win32ui::SortKeys& earlier)
{
    if (!rows || rows->size() < 2)
    {
        return;
    }
    std::stable_sort(rows->begin(), rows->end(), [&](const ListRow& left, const ListRow& right) {
        if (left.kind != right.kind)
        {
            return left.kind == rowkind::kKey;
        }
        return win32ui::CompareSorted(column, ascending, earlier, [&](int key) { return CompareValueRow(left, right, key); }) < 0;
    });
}

void ApplyFont(HWND hwnd, HFONT font)
{
    if (hwnd && font)
    {
        SendMessageW(hwnd, WM_SETFONT, reinterpret_cast<WPARAM>(font), TRUE);
    }
}

HTREEITEM FindChildByText(HWND tree, HTREEITEM parent, const std::wstring& text)
{
    return win32ui::FindTreeChild(tree, parent, registry_path::DisplayName(text));
}

} // namespace regkit::window_detail
