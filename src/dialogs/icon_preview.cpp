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

namespace
{

struct Resource
{
    ULONG_PTR type;
    ULONG_PTR name;
    ULONG_PTR language;
    ULONG_PTR address;
    ULONG size;
    ULONG reserved;
};

// shell resource lookup can silently redirect to unchecked satellite files
win32ui::UniqueIcon LoadModuleIcon(const std::wstring& file, int selector, int pixels, bool* missing)
{
    static const auto enumerate = win32ui::ImportProc<LONG(NTAPI*)(void*, ULONG_PTR*, ULONG, ULONG*, Resource*)>(L"ntdll.dll", "LdrEnumResources");
    static const auto nt_header = win32ui::ImportProc<LONG(NTAPI*)(ULONG, void*, ULONGLONG, PIMAGE_NT_HEADERS*)>(L"ntdll.dll", "RtlImageNtHeaderEx");
    static const auto rva_to_va = win32ui::ImportProc<BYTE*(NTAPI*)(PIMAGE_NT_HEADERS, void*, ULONG, PIMAGE_SECTION_HEADER*)>(L"ntdll.dll", "RtlImageRvaToVa");
    win32ui::UniqueFile input(CreateFileW(file.c_str(), GENERIC_READ, FILE_SHARE_READ, nullptr, OPEN_EXISTING, 0, nullptr));
    LARGE_INTEGER size{};
    if (!input || !enumerate || !nt_header || !rva_to_va || !GetFileSizeEx(input.get(), &size))
    {
        return {};
    }
    win32ui::UniqueHandle mapping(CreateFileMappingW(input.get(), nullptr, PAGE_READONLY, 0, 0, nullptr));
    win32ui::UniqueNative<void*, UnmapViewOfFile> module(mapping ? MapViewOfFile(mapping.get(), FILE_MAP_READ, 0, 0, 0) : nullptr);
    PIMAGE_NT_HEADERS headers = nullptr;
    if (!module || nt_header(0, module.get(), size.QuadPart, &headers) < 0)
    {
        return {};
    }
    const auto length = static_cast<ULONGLONG>(size.QuadPart);
    const auto sections = reinterpret_cast<ULONG_PTR>(IMAGE_FIRST_SECTION(headers)) - reinterpret_cast<ULONG_PTR>(module.get());
    if (sections > length || headers->FileHeader.NumberOfSections > (length - sections) / sizeof(IMAGE_SECTION_HEADER))
    {
        return {};
    }
    // low bit marks a flat file, enumeration still returns the tagged base plus the rva
    auto* datafile = static_cast<BYTE*>(module.get()) + 1;
    ULONG_PTR path[] = {reinterpret_cast<ULONG_PTR>(RT_GROUP_ICON), selector < 0 ? static_cast<ULONG_PTR>(-selector) : 0, 0};
    const ULONG depth = selector < 0 ? 2 : 1;
    ULONG count = 0;
    const LONG status = enumerate(datafile, path, depth, &count, nullptr);
    if (!count)
    {
        *missing = status == 0 || win32ui::Win32FromNtStatus(status) == ERROR_RESOURCE_DATA_NOT_FOUND;
        return {};
    }
    std::vector<Resource> groups(count);
    if (enumerate(datafile, path, depth, &count, groups.data()) < 0)
    {
        return {};
    }
    const auto mapped = [&](const Resource& resource) -> BYTE* {
        const auto rva = static_cast<ULONG>(resource.address - reinterpret_cast<ULONG_PTR>(datafile));
        auto* data = rva_to_va(headers, module.get(), rva, nullptr);
        const auto offset = reinterpret_cast<ULONG_PTR>(data) - reinterpret_cast<ULONG_PTR>(module.get());
        return data && offset <= length && resource.size <= length - offset ? data : nullptr;
    };
    const LANGID preferred = GetThreadUILanguage();
    const Resource* group = nullptr;
    ULONG_PTR previous = ~ULONG_PTR{};
    int ordinal = -1;
    for (const auto& item : groups)
    {
        if (item.name != previous)
        {
            if (group)
            {
                break;
            }
            previous = item.name;
            ++ordinal;
        }
        if (ordinal >= selector && (!group || item.language == preferred))
        {
            group = &item;
        }
    }
    if (!group)
    {
        *missing = true;
        return {};
    }
    // lookup takes no size, the directory has a six byte header and fourteen bytes per image
    auto* directory = mapped(*group);
    const auto* header = reinterpret_cast<const WORD*>(directory);
    if (!directory || group->size < 6 || header[0] || header[1] != 1 || !header[2] || header[2] > (group->size - 6) / 14)
    {
        return {};
    }
    const int id = LookupIconIdFromDirectoryEx(directory, TRUE, pixels, pixels, LR_DEFAULTCOLOR);
    if (!id)
    {
        return {};
    }
    Resource image{};
    path[0] = reinterpret_cast<ULONG_PTR>(RT_ICON);
    path[1] = static_cast<ULONG_PTR>(id);
    for (path[2] = group->language;; path[2] = 0)
    {
        count = 1;
        if (enumerate(datafile, path, 3, &count, &image) >= 0 && count)
        {
            break;
        }
        if (!path[2])
        {
            return {};
        }
    }
    auto* data = mapped(image);
    return win32ui::UniqueIcon(data ? CreateIconFromResourceEx(data, image.size, TRUE, 0x30000, pixels, pixels, LR_DEFAULTCOLOR) : nullptr);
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
