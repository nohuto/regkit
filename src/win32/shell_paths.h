// Copyright (C) 2026 nohuto
// SPDX-License-Identifier: AGPL-3.0-or-later

#pragma once

#include <string>
#include <string_view>

namespace regkit::util
{

std::wstring GetAppDataFolder(std::wstring_view leaf = {});
std::wstring GetCacheFolder(std::wstring_view leaf = {});
std::wstring ThemePresetPath();

} // namespace regkit::util
