// Copyright (C) 2026 nohuto
// SPDX-License-Identifier: AGPL-3.0-or-later

#pragma once

#include "win32/registry_view.h"

#include <win32ui/gdi/icon_loader.h>
#include <win32ui/system/paths.h>
#include <win32ui/system/strings.h>

#include <windows.h>

#include <climits>
#include <filesystem>
#include <optional>
#include <string>
#include <string_view>

namespace regkit::editors
{

struct IconLocation
{
    std::wstring path;
    int selector = 0;
};

inline std::optional<IconLocation> ParseIconLocation(std::wstring_view text)
{
    text = win32ui::TrimView(text);
    int selector = 0;
    const size_t comma = text.rfind(L',');
    if (comma != text.npos && !text.ends_with(L'"'))
    {
        const auto suffix = win32ui::TrimView(text.substr(comma + 1));
        if (suffix.find_first_of(L"\\/.") == suffix.npos || suffix.find_first_not_of(L"+-0123456789.") == suffix.npos)
        {
            const bool id = suffix.starts_with(L'-');
            const auto digits = suffix.substr(id ? 1 : 0);
            const auto number = win32ui::ParseUnsigned(digits);
            if (!number || digits.find_first_not_of(L"0123456789") != digits.npos || *number > INT_MAX || (id && (*number == 0 || *number > 65535)))
            {
                return {};
            }
            selector = static_cast<int>(*number);
            if (id)
            {
                selector = -selector;
            }
            text = win32ui::TrimView(text.substr(0, comma));
        }
    }
    if (text.size() >= 2 && text.starts_with(L'"') && text.ends_with(L'"'))
    {
        text = text.substr(1, text.size() - 2);
    }
    if (text.empty() || text.starts_with(L'@') || text.find_first_of(L"\"\0", 0, 2) != text.npos)
    {
        return {};
    }
    return IconLocation{std::wstring(text), selector};
}

inline std::wstring ResolveIconPath(const wchar_t* path, REGSAM view)
{
    std::wstring file = win32ui::ExpandEnvironment(path);
    const size_t percent = file.find(L'%');
    if (!win32ui::IsDriveAbsolute(file) || file.find_first_of(L":\"<>|?*", 2) != file.npos)
    {
        return {};
    }
    if (percent != file.npos && file.find(L'%', percent + 1) != file.npos)
    {
        return {};
    }
    file = std::filesystem::path(file).lexically_normal().native();
    wchar_t system[MAX_PATH];
    const UINT length = GetSystemDirectoryW(system, MAX_PATH);
    if (!length || length >= MAX_PATH)
    {
        return {};
    }
    if (win32::HasAlternateView() && win32ui::StartsWithInsensitive(file, std::wstring(system) + L'\\'))
    {
        if (view == win32::kAlternateRegistryView)
        {
            const UINT count = GetSystemWow64DirectoryW(system, MAX_PATH);
            if (!count || count >= MAX_PATH)
            {
                return {};
            }
            file.replace(0, length, system);
        }
        else if constexpr (sizeof(void*) == 4)
        {
            file.replace(0, length, win32ui::ParentDirectory(system) + L"\\Sysnative");
        }
    }
    return file;
}

inline bool IsPreviewFile(const std::wstring& file)
{
    if (!win32ui::IsDriveAbsolute(file) || GetDriveTypeW(file.substr(0, 3).c_str()) != DRIVE_FIXED)
    {
        return false;
    }
    for (size_t end = 3;; end = file.find(L'\\', end + 1))
    {
        const DWORD attributes = GetFileAttributesW(file.substr(0, end).c_str());
        if (attributes == INVALID_FILE_ATTRIBUTES || (attributes & (FILE_ATTRIBUTE_REPARSE_POINT | FILE_ATTRIBUTE_OFFLINE)))
        {
            return false;
        }
        if (end == file.npos)
        {
            return !(attributes & FILE_ATTRIBUTE_DIRECTORY);
        }
    }
}

inline win32ui::UniqueIcon LoadPreviewIcon(const IconLocation& location, int pixels, std::wstring* file)
{
    if (!IsPreviewFile(location.path))
    {
        file->clear();
        return {};
    }
    *file = location.path;
    auto icon = win32ui::LoadIconLocation(file->c_str(), location.selector, pixels);
    const DWORD error = GetLastError();
    if (icon || error < ERROR_RESOURCE_DATA_NOT_FOUND || error > ERROR_RESOURCE_LANG_NOT_FOUND)
    {
        return icon;
    }
    const std::wstring name = win32ui::FileName(*file);
    if (!win32ui::EqualsInsensitive(name, L"imageres.dll") && !win32ui::EqualsInsensitive(name, L"shell32.dll"))
    {
        return {};
    }
    wchar_t windows[MAX_PATH];
    const UINT length = GetSystemWindowsDirectoryW(windows, MAX_PATH);
    if (!length || length >= MAX_PATH)
    {
        return {};
    }
    const auto directory = win32ui::ParentDirectory(*file);
    const std::wstring root(windows);
    const bool native_alias = sizeof(void*) == 4 && win32::HasAlternateView() && win32ui::EqualsInsensitive(directory, root + L"\\Sysnative");
    if (!native_alias && !win32ui::EqualsInsensitive(directory, root + L"\\System32") && !win32ui::EqualsInsensitive(directory, root + L"\\SysWOW64"))
    {
        return {};
    }
    const auto companion = root + L"\\SystemResources\\" + name + L".mun";
    if (!IsPreviewFile(companion))
    {
        return {};
    }
    *file = companion;
    return win32ui::LoadIconLocation(file->c_str(), location.selector, pixels);
}

}
