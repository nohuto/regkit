// Copyright (C) 2026 nohuto
// SPDX-License-Identifier: AGPL-3.0-or-later

#include "win32/shell_paths.h"

#include <win32ui/system/paths.h>
#include <win32ui/system/strings.h>
#include <win32ui/system/update_checker.h>

#include <windows.h>
#include <knownfolders.h>

#include <utility>

namespace regkit::util
{

namespace
{

std::wstring g_data_folder;

} // namespace

std::wstring LocalDataFolder()
{
    const std::wstring base = win32ui::KnownFolderPath(FOLDERID_LocalAppData);
    return base.empty() ? base : win32ui::JoinPath(base, L"Noverse\\RegKit");
}

const std::wstring& PortableDataFolder()
{
    static const std::wstring folder = win32ui::PortableDataDirectory(kUninstallKey);
    return folder;
}

bool UsesPortableData()
{
    return win32ui::EqualsInsensitive(GetAppDataFolder(), PortableDataFolder());
}

std::wstring OtherDataFolder()
{
    return UsesPortableData() ? LocalDataFolder() : PortableDataFolder();
}

void SetDataFolder(std::wstring folder)
{
    g_data_folder = std::move(folder);
}

std::wstring GetAppDataFolder(std::wstring_view leaf)
{
    std::wstring folder;
    const DWORD override_size = GetEnvironmentVariableW(L"REGKIT_DATA_DIR", nullptr, 0);
    if (override_size > 1)
    {
        folder.resize(override_size);
        const DWORD written = GetEnvironmentVariableW(L"REGKIT_DATA_DIR", folder.data(), override_size);
        folder.resize(written < override_size ? written : 0);
    }

    if (folder.empty())
    {
        folder = g_data_folder.empty() ? LocalDataFolder() : g_data_folder;
        if (folder.empty())
        {
            return {};
        }
    }
    win32ui::EnsureDirectory(folder.c_str());
    if (leaf.empty())
    {
        return folder;
    }
    return win32ui::JoinPath(folder, leaf);
}

std::wstring GetCacheFolder(std::wstring_view leaf)
{
    const std::wstring folder = GetAppDataFolder(L"cache");
    if (folder.empty())
    {
        return {};
    }
    win32ui::EnsureDirectory(folder.c_str());
    if (leaf.empty())
    {
        return folder;
    }
    return win32ui::JoinPath(folder, leaf);
}

std::wstring ThemePresetPath()
{
    return GetAppDataFolder(L"theme_presets.rktheme");
}

} // namespace regkit::util
