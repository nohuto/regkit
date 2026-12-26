// Copyright (C) 2026 nohuto
// SPDX-License-Identifier: AGPL-3.0-or-later

#include "win32/shell_paths.h"

#include <win32ui/system/paths.h>

#include <windows.h>
#include <knownfolders.h>

namespace regkit::util
{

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
        const std::wstring base = win32ui::KnownFolderPath(FOLDERID_LocalAppData);
        if (base.empty())
        {
            return {};
        }
        folder = win32ui::JoinPath(base, L"Noverse\\RegKit");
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
