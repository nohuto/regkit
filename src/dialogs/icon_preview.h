// Copyright (C) 2026 nohuto
// SPDX-License-Identifier: AGPL-3.0-or-later

#pragma once

#include <win32ui/handle_owner.h>

#include <windows.h>

#include <optional>
#include <span>
#include <string>
#include <string_view>

namespace regkit::editors
{

struct IconLocation
{
    std::wstring path;
    int selector = 0;
};

std::optional<IconLocation> ParseIconLocation(std::wstring_view text);
std::wstring ResolveIconPath(const wchar_t* path, REGSAM view);
bool IsPreviewFile(const std::wstring& file);
win32ui::UniqueIcon LoadPreviewIcon(const IconLocation& location, int pixels, std::wstring* file);
std::optional<COLORREF> PreviewColor(DWORD type, std::span<const BYTE> data, bool argb);

} // namespace regkit::editors
