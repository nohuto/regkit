// Copyright (C) 2026 nohuto
// SPDX-License-Identifier: AGPL-3.0-or-later

#include "dialogs/icon_preview.h"

#include "registry/registry_path.h"
#include "registry/value_format.h"
#include "win32/registry_view.h"

#include <win32ui/gdi/icon_loader.h>
#include <win32ui/system/paths.h>
#include <win32ui/system/strings.h>

#include <climits>

namespace regkit::editors
{

std::optional<IconLocation> ParseIconLocation(std::wstring_view text)
{
    text = win32ui::TrimView(text);
    int selector = 0;
    const size_t comma = text.rfind(L',');
    if (comma != text.npos && !text.ends_with(L'"'))
    {
        const auto suffix = win32ui::TrimView(text.substr(comma + 1));
        const auto prefix = win32ui::TrimView(text.substr(0, comma));
        const auto name = prefix.substr(prefix.find_last_of(L"\\/") + 1);
        const bool filename = win32ui::HasFileExtension(suffix, L".ico") || win32ui::HasFileExtension(suffix, L".dll") ||
                              win32ui::HasFileExtension(suffix, L".exe") || win32ui::HasFileExtension(suffix, L".icl") ||
                              win32ui::HasFileExtension(suffix, L".mun");
        if (suffix.find_first_of(L"\\/") == suffix.npos &&
            (prefix.ends_with(L'"') || (name.find(L'.') != name.npos && !filename) || suffix.empty() || suffix.find_first_of(L"+-0123456789") == 0))
        {
            const bool id = suffix.starts_with(L'-');
            const auto digits = suffix.substr(id ? 1 : 0);
            const auto number = win32ui::ParseUnsigned(digits);
            if (!number || digits.find_first_not_of(L"0123456789") != digits.npos || *number > INT_MAX || (id && (*number == 0 || *number > 65535)))
            {
                return {};
            }
            const int value = static_cast<int>(*number);
            selector = id ? -value : value;
            text = prefix;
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

std::wstring ResolveIconPath(const wchar_t* path, REGSAM view)
{
    std::wstring file = win32ui::ExpandEnvironment(path);
    if (!win32ui::IsDriveAbsolute(file) || file.find_first_of(L":\"<>|?*", 2) != file.npos || file.find(L'%') != file.rfind(L'%'))
    {
        return {};
    }
    file = win32ui::FullPath(file.c_str());
    if (!win32ui::IsDriveAbsolute(file) || file.find_first_of(L"/:", 2) != file.npos || file.find(L" \\") != file.npos || file.find(L".\\") != file.npos)
    {
        return {};
    }
    wchar_t system[MAX_PATH];
    const UINT length = GetSystemDirectoryW(system, MAX_PATH);
    if (!length || length >= MAX_PATH)
    {
        return {};
    }
    if (win32::HasAlternateView() && registry_path::HasComponentPrefix(file, system))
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

bool IsPreviewFile(const std::wstring& file)
{
    if (!win32ui::IsDriveAbsolute(file))
    {
        return false;
    }
    wchar_t target[MAX_PATH];
    if (!QueryDosDeviceW(file.substr(0, 2).c_str(), target, MAX_PATH))
    {
        return false;
    }
    constexpr std::wstring_view kDevice = L"\\Device\\";
    const std::wstring_view root(target);
    if (!root.starts_with(kDevice) || root.find(L'\\', kDevice.size()) != root.npos || GetDriveTypeW(file.substr(0, 3).c_str()) != DRIVE_FIXED)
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

win32ui::UniqueIcon LoadPreviewIcon(const IconLocation& location, int pixels, std::wstring* file)
{
    if (!IsPreviewFile(location.path))
    {
        file->clear();
        return {};
    }
    *file = location.path;
    auto icon = win32ui::LoadIconLocation(file->c_str(), location.selector, pixels);
    if (icon || GetLastError() != ERROR_RESOURCE_NAME_NOT_FOUND)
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

std::optional<COLORREF> PreviewColor(DWORD type, std::span<const BYTE> data, bool argb)
{
    if (!value_format::HasTypedForm(type, data))
    {
        return {};
    }
    // the top byte is alpha, colorref order is abgr
    if (type == REG_DWORD)
    {
        return argb ? RGB(data[2], data[1], data[0]) : RGB(data[0], data[1], data[2]);
    }
    if (type != REG_SZ)
    {
        return {};
    }
    auto text = value_format::StringView(data);
    BYTE rgb[3];
    for (BYTE& channel : rgb)
    {
        const size_t start = text.find_first_not_of(L" \t");
        if (start == text.npos)
        {
            return {};
        }
        text.remove_prefix(start);
        const auto digits = text.substr(0, text.find_first_of(L" \t"));
        const auto number = win32ui::ParseUnsigned(digits);
        if (!number || *number > 255 || digits.find_first_not_of(L"0123456789") != digits.npos)
        {
            return {};
        }
        channel = static_cast<BYTE>(*number);
        text.remove_prefix(digits.size());
    }
    if (text.find_first_not_of(L" \t") != text.npos)
    {
        return {};
    }
    return RGB(rgb[0], rgb[1], rgb[2]);
}

} // namespace regkit::editors
