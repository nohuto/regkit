// Copyright (C) 2026 nohuto
// SPDX-License-Identifier: AGPL-3.0-or-later

#pragma once

#include <string>
#include <string_view>

namespace regkit::util
{

inline constexpr wchar_t kUninstallKey[] = L"Software\\Microsoft\\Windows\\CurrentVersion\\Uninstall\\4678f42c-c6a2-4df9-bc2a-dddbd2613045_is1";

std::wstring LocalDataFolder();
// next to the exe, empty for an installed copy
const std::wstring& PortableDataFolder();
bool UsesPortableData();
// the one a portable copy can switch to
std::wstring OtherDataFolder();
// used without REGKIT_DATA_DIR, the local one by default
void SetDataFolder(std::wstring folder);
std::wstring GetAppDataFolder(std::wstring_view leaf = {});
std::wstring GetCacheFolder(std::wstring_view leaf = {});
std::wstring ThemePresetPath();

} // namespace regkit::util
