// Copyright (C) 2026 nohuto
// SPDX-License-Identifier: AGPL-3.0-or-later

#include "dialogs/icon_preview.h"

#include "registry/registry_path.h"
#include "registry/value_format.h"
#include "win32/registry_view.h"

#include <win32ui/gdi/icon_loader.h>
#include <win32ui/system/error_text.h>
#include <win32ui/system/paths.h>
#include <win32ui/system/strings.h>
#include <win32ui/system_api.h>

#include <climits>
#include <vector>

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
        if (suffix.find_first_of(L"\\/") == suffix.npos &&
            (prefix.ends_with(L'"') || name.find(L'.') != name.npos || suffix.empty() || suffix.find_first_of(L"+-0123456789") == 0))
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

namespace
{

struct Resource
{
    ULONG_PTR type;
    ULONG_PTR name;
    ULONG_PTR language;
    BYTE* data;
    ULONG size;
    ULONG reserved;
};

// shell resource lookup can silently redirect to unchecked satellite files
win32ui::UniqueIcon LoadModuleIcon(const std::wstring& file, int selector, int pixels, bool* missing)
{
    static const auto enumerate = win32ui::ImportProc<LONG(NTAPI*)(void*, ULONG_PTR*, ULONG, ULONG*, Resource*)>(L"ntdll.dll", "LdrEnumResources");
    win32ui::UniqueFile input(CreateFileW(file.c_str(), GENERIC_READ, FILE_SHARE_READ, nullptr, OPEN_EXISTING, 0, nullptr));
    if (!input || !enumerate)
    {
        return {};
    }
    win32ui::UniqueHandle mapping(CreateFileMappingW(input.get(), nullptr, PAGE_READONLY | SEC_IMAGE, 0, 0, nullptr));
    win32ui::UniqueNative<void*, UnmapViewOfFile> module(mapping ? MapViewOfFile(mapping.get(), FILE_MAP_READ, 0, 0, 0) : nullptr);
    if (!module)
    {
        return {};
    }
    ULONG_PTR type = reinterpret_cast<ULONG_PTR>(RT_GROUP_ICON);
    ULONG count = 0;
    const LONG status = enumerate(module.get(), &type, 1, &count, nullptr);
    if (!count)
    {
        *missing = status == 0 || win32ui::Win32FromNtStatus(status) == ERROR_RESOURCE_DATA_NOT_FOUND;
        return {};
    }
    std::vector<Resource> groups(count);
    if (enumerate(module.get(), &type, 1, &count, groups.data()) < 0)
    {
        return {};
    }
    const auto mapped = [&](const Resource& resource) {
        MEMORY_BASIC_INFORMATION region{};
        return VirtualQuery(resource.data, &region, sizeof(region)) && region.AllocationBase == module.get() &&
               region.State == MEM_COMMIT && !(region.Protect & (PAGE_NOACCESS | PAGE_GUARD)) &&
               resource.size <= region.RegionSize - (resource.data - static_cast<BYTE*>(region.BaseAddress));
    };
    ULONG_PTR previous = ~ULONG_PTR{};
    for (const auto& group : groups)
    {
        if (group.name == previous)
        {
            continue;
        }
        previous = group.name;
        if (selector < 0 ? group.name != static_cast<ULONG_PTR>(-selector) : selector-- != 0)
        {
            continue;
        }
        // lookup takes no size, the directory has a six byte header and fourteen bytes per image
        const auto* header = reinterpret_cast<const WORD*>(group.data);
        if (!mapped(group) || group.size < 6 || header[0] || header[1] != 1 || !header[2] || header[2] > (group.size - 6) / 14)
        {
            return {};
        }
        const int id = LookupIconIdFromDirectoryEx(group.data, TRUE, pixels, pixels, LR_DEFAULTCOLOR);
        ULONG_PTR path[] = {reinterpret_cast<ULONG_PTR>(RT_ICON), static_cast<ULONG_PTR>(id), group.language};
        Resource image{};
        count = 1;
        if (!id || enumerate(module.get(), path, 3, &count, &image) < 0 || !count || !mapped(image))
        {
            return {};
        }
        return win32ui::UniqueIcon(CreateIconFromResourceEx(image.data, image.size, TRUE, 0x30000, pixels, pixels, LR_DEFAULTCOLOR));
    }
    *missing = true;
    return {};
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
    if (win32ui::HasFileExtension(*file, L".ico"))
    {
        return win32ui::LoadIconLocation(file->c_str(), location.selector, pixels);
    }
    bool missing = false;
    auto icon = LoadModuleIcon(*file, location.selector, pixels, &missing);
    if (!missing)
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
    return LoadModuleIcon(*file, location.selector, pixels, &missing);
}

std::optional<COLORREF> PreviewColor(DWORD type, std::span<const BYTE> data)
{
    if (!value_format::HasTypedForm(type, data))
    {
        return {};
    }
    if (type == REG_DWORD && data[3] == 0)
    {
        return RGB(data[0], data[1], data[2]);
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

}
