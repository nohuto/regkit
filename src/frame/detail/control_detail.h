// Copyright (C) 2026 nohuto
// SPDX-License-Identifier: AGPL-3.0-or-later

#pragma once

#include "registry/registry_path.h"

#include <win32ui/list_view/sort.h>

#include <windows.h>
#include <commctrl.h>

#include <string>
#include <vector>

namespace regkit
{
struct ListRow;
struct RegistryNode;
} // namespace regkit

namespace regkit::window_detail
{

using registry_path::ChildNode;

std::wstring LeafName(const RegistryNode& node);

bool UseBinaryValueIcon(DWORD type);

std::wstring FormatValuePreview(DWORD display_type, const BYTE* data, DWORD size);

ListRow MakeValueListRow(const std::wstring& name, DWORD type, const BYTE* data, DWORD data_size, bool preview = false);

void UpdateLeafName(RegistryNode* node, const std::wstring& new_name);

std::wstring FormatFileTime(const FILETIME& filetime);

std::wstring FormatCommentDisplay(const std::wstring& text);

constexpr size_t kCellTextDrawLimit = 512;
constexpr size_t kValuePreviewLimit = 4096;
constexpr DWORD kValuePreviewBytes = 4096;

const std::wstring& ValueRowFieldText(const ListRow& row, int subitem);

void SortValueRows(std::vector<ListRow>* rows, int column, bool ascending, const win32ui::SortKeys& earlier);

void ApplyFont(HWND hwnd, HFONT font);

HTREEITEM FindChildByText(HWND tree, HTREEITEM parent, const std::wstring& text);

} // namespace regkit::window_detail
