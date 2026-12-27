// Copyright (C) 2026 nohuto
// SPDX-License-Identifier: AGPL-3.0-or-later

#include "win32/registry_native.h"

#include "win32/process_rights.h"

#include <win32ui/handle_owner.h>
#include <win32ui/system/date_time.h>
#include <win32ui/system/error_text.h>
#include <win32ui/system_api.h>

#include <winternl.h>

#include <algorithm>
#include <atomic>
#include <cstring>
#include <limits>
#include <vector>

namespace regkit::util
{
namespace
{

using NtOpenKeyFn = NTSTATUS(NTAPI*)(PHANDLE, ACCESS_MASK, POBJECT_ATTRIBUTES);
using NtOpenKeyExFn = NTSTATUS(NTAPI*)(PHANDLE, ACCESS_MASK, POBJECT_ATTRIBUTES, ULONG);
using NtCreateKeyFn = NTSTATUS(NTAPI*)(PHANDLE, ACCESS_MASK, POBJECT_ATTRIBUTES, ULONG, PUNICODE_STRING, ULONG, PULONG);
using NtRenameKeyFn = NTSTATUS(NTAPI*)(HANDLE, PUNICODE_STRING);
using NtDeleteKeyFn = NTSTATUS(NTAPI*)(HANDLE);
using NtQueryKeyFn = NTSTATUS(NTAPI*)(HANDLE, ULONG, PVOID, ULONG, PULONG);
using NtEnumerateFn = NTSTATUS(NTAPI*)(HANDLE, ULONG, ULONG, PVOID, ULONG, PULONG);
using NtSetInformationKeyFn = NTSTATUS(NTAPI*)(HANDLE, ULONG, PVOID, ULONG);
using NtQueryValueKeyFn = NTSTATUS(NTAPI*)(HANDLE, PUNICODE_STRING, ULONG, PVOID, ULONG, PULONG);
using NtSetValueKeyFn = NTSTATUS(NTAPI*)(HANDLE, PUNICODE_STRING, ULONG, ULONG, PVOID, ULONG);
using NtDeleteValueKeyFn = NTSTATUS(NTAPI*)(HANDLE, PUNICODE_STRING);
using NtSaveKeyExFn = NTSTATUS(NTAPI*)(HANDLE, HANDLE, ULONG);
using NtRestoreKeyFn = NTSTATUS(NTAPI*)(HANDLE, HANDLE, ULONG);

constexpr REGSAM kViewFlags = KEY_WOW64_32KEY | KEY_WOW64_64KEY;
constexpr NTSTATUS kBufferOverflow = static_cast<NTSTATUS>(0x80000005L);
constexpr NTSTATUS kBufferTooSmall = static_cast<NTSTATUS>(0xC0000023L);
constexpr ULONG kKeyBasicInformation = 0;
constexpr ULONG kKeyFullInformation = 2;
constexpr ULONG kKeyNameInformation = 3;
constexpr ULONG kKeyFlagsInformation = 5;
constexpr ULONG kKeyVirtualizationInformation = 6;
constexpr ULONG kKeyTrustInformation = 8;
constexpr ULONG kKeyLayerInformation = 9;
constexpr ULONG kKeyWriteTimeInformation = 0;
constexpr ULONG kKeyControlFlagsInformation = 2;
constexpr ULONG kKeyValueFullInformation = 1;
constexpr ULONG kKeyValuePartialInformation = 2;
constexpr ULONG kPartialHeader = 3 * sizeof(ULONG);

// bit 0 tags remote RPC handles, never pass to native calls, bit 1 tags HKCR handles
HANDLE RootHandle(HKEY key)
{
    const ULONG_PTR value = reinterpret_cast<ULONG_PTR>(key);
    return (value & 1) ? nullptr : reinterpret_cast<HANDLE>(value & ~static_cast<ULONG_PTR>(3));
}

bool CountedName(std::wstring_view text, UNICODE_STRING* name)
{
    // counted names preserve embedded NULs truncated by Win32 APIs
    if (text.size() > (std::numeric_limits<USHORT>::max)() / sizeof(wchar_t))
    {
        return false;
    }
    name->Buffer = const_cast<PWSTR>(text.data());
    name->Length = static_cast<USHORT>(text.size() * sizeof(wchar_t));
    name->MaximumLength = name->Length;
    return true;
}

std::atomic_bool g_backup_restore{false};
thread_local unsigned g_rollback_depth = 0;

LONG OpenNative(HKEY parent, std::wstring_view path, REGSAM access, bool open_link, win32ui::UniqueHKey* key, std::optional<ULONG> options = std::nullopt)
{
    static const auto open_key = win32ui::ImportProc<NtOpenKeyFn>(L"ntdll.dll", "NtOpenKey");
    static const auto open_key_ex = win32ui::ImportProc<NtOpenKeyExFn>(L"ntdll.dll", "NtOpenKeyEx");
    UNICODE_STRING name = {};
    if (path.empty() || !CountedName(path, &name))
    {
        return ERROR_INVALID_PARAMETER;
    }
    // backup options need NtOpenKeyEx (Windows 7+), without it the backup retry keeps the access error
    if (options ? !open_key_ex : !open_key)
    {
        return options ? ERROR_ACCESS_DENIED : ERROR_CALL_NOT_IMPLEMENTED;
    }
    OBJECT_ATTRIBUTES attributes = {};
    // OBJ_OPENLINK opens the link itself on NtOpenKey too, which Vista needs
    InitializeObjectAttributes(&attributes, &name, OBJ_CASE_INSENSITIVE | (open_link ? OBJ_OPENLINK : 0ul), parent ? RootHandle(parent) : nullptr, nullptr);
    HANDLE handle = nullptr;
    const NTSTATUS status = options ? open_key_ex(&handle, access & ~kViewFlags, &attributes, *options) : open_key(&handle, access & ~kViewFlags, &attributes);
    if (NT_SUCCESS(status))
    {
        key->reset(reinterpret_cast<HKEY>(handle));
    }
    return win32ui::Win32FromNtStatus(status);
}

template <size_t N>
LONG QueryKeyWords(HKEY key, ULONG info_class, ULONG (&words)[N])
{
    static const auto query = win32ui::ImportProc<NtQueryKeyFn>(L"ntdll.dll", "NtQueryKey");
    ULONG length = 0;
    return query ? win32ui::Win32FromNtStatus(query(RootHandle(key), info_class, words, sizeof(words), &length)) : ERROR_CALL_NOT_IMPLEMENTED;
}

std::optional<ULONG> KeyWord(HKEY key, ULONG info_class)
{
    ULONG word[1] = {};
    return QueryKeyWords(key, info_class, word) == ERROR_SUCCESS ? std::optional<ULONG>(word[0]) : std::nullopt;
}

} // namespace

win32ui::UniqueHKey OpenNativeRegistryKey(const std::wstring& path, REGSAM access, bool open_link, LONG* error)
{
    win32ui::UniqueHKey key;
    LONG result = OpenNative(nullptr, path, access, open_link, &key);
    if (result == ERROR_ACCESS_DENIED && g_backup_restore)
    {
        result = OpenNative(nullptr, path, access, open_link, &key, REG_OPTION_BACKUP_RESTORE);
    }
    if (error)
    {
        *error = result;
    }
    return key;
}

win32ui::UniqueHKey OpenRegistryChild(HKEY parent, std::wstring_view name, REGSAM access, bool open_link)
{
    win32ui::UniqueHKey key;
    if (parent && !(reinterpret_cast<ULONG_PTR>(parent) & 3) && !g_backup_restore)
    {
        OpenNative(parent, name, access, open_link, &key, 0);
    }
    return key;
}

bool QueryNativeKeySizes(HKEY key, DWORD* subkeys, DWORD* max_subkey, DWORD* values, DWORD* max_name, DWORD* max_data, FILETIME* last_write)
{
    static const auto query = win32ui::ImportProc<NtQueryKeyFn>(L"ntdll.dll", "NtQueryKey");

    struct
    {
        FILETIME time;
        ULONG title;
        ULONG offset;
        ULONG class_length;
        ULONG children;
        ULONG max_child;
        ULONG max_class;
        ULONG count;
        ULONG name_bytes;
        ULONG data_bytes;
    } info;

    ULONG length = 0;
    if (!query || !NT_SUCCESS(query(key, kKeyFullInformation, &info, sizeof(info), &length)) || length != sizeof(info) ||
        info.max_child % sizeof(wchar_t) || info.name_bytes % sizeof(wchar_t))
    {
        return false;
    }
    *subkeys = info.children;
    *max_subkey = info.max_child / sizeof(wchar_t);
    *values = info.count;
    *max_name = info.name_bytes / sizeof(wchar_t);
    *max_data = info.data_bytes;
    *last_write = info.time;
    return true;
}

bool EnumNativeSubkey(HKEY key, DWORD index, std::wstring* name, DWORD* length)
{
    static const auto enumerate = win32ui::ImportProc<NtEnumerateFn>(L"ntdll.dll", "NtEnumerateKey");

    struct
    {
        FILETIME time;
        ULONG title;
        ULONG bytes;
        wchar_t text[256];
    } info;

    constexpr ULONG header = sizeof(info) - sizeof(info.text);
    const ULONG capacity = header + static_cast<ULONG>(std::min(name->size(), std::size(info.text)) * sizeof(wchar_t));
    ULONG returned = 0;
    if (!enumerate || !NT_SUCCESS(enumerate(key, index, kKeyBasicInformation, &info, capacity, &returned)) ||
        returned < header || returned > capacity || info.bytes > returned - header || info.bytes % sizeof(wchar_t))
    {
        return false;
    }
    *length = info.bytes / sizeof(wchar_t);
    std::memcpy(name->data(), info.text, info.bytes);
    return true;
}

bool EnumNativeValue(HKEY key, DWORD index, DWORD max_name, DWORD max_data, std::vector<BYTE>* record, std::wstring* name, DWORD* type, const BYTE** data, DWORD* size)
{
    static const auto enumerate = win32ui::ImportProc<NtEnumerateFn>(L"ntdll.dll", "NtEnumerateValueKey");

    struct Header
    {
        ULONG title;
        ULONG type;
        ULONG offset;
        ULONG bytes;
        ULONG name_bytes;
    } info;

    const auto bound = ((sizeof(Header) + static_cast<ULONGLONG>(max_name) * sizeof(wchar_t) + 7) & ~7ull) + max_data;
    if (!enumerate || bound > MAXDWORD)
    {
        return false;
    }
    const ULONG capacity = static_cast<ULONG>(bound);
    if (record->size() < capacity)
    {
        record->resize(capacity);
    }
    ULONG returned = 0;
    BYTE* buffer = record->data();
    if (!NT_SUCCESS(enumerate(key, index, kKeyValueFullInformation, buffer, capacity, &returned)) || returned < sizeof(Header) || returned > capacity)
    {
        return false;
    }
    std::memcpy(&info, buffer, sizeof(info));
    if (info.name_bytes % sizeof(wchar_t) || info.name_bytes > returned - sizeof(Header) || info.bytes > max_data ||
        (info.bytes && (info.offset < sizeof(Header) + info.name_bytes || info.offset % sizeof(wchar_t) || info.offset > returned || info.bytes > returned - info.offset)))
    {
        return false;
    }
    name->assign(reinterpret_cast<const wchar_t*>(buffer + sizeof(Header)), info.name_bytes / sizeof(wchar_t));
    *type = info.type;
    *size = info.bytes;
    *data = info.bytes ? buffer + info.offset : nullptr;
    return true;
}

LONG OpenRegistryPath(HKEY root, const std::wstring& subkey, REGSAM access, bool open_link, win32ui::UniqueHKey* key)
{
    key->reset();
    constexpr size_t kMaxLevelsPerOpen = 32;
    size_t levels = 0;
    for (size_t pos = subkey.find(L'\\'); pos != std::wstring::npos; pos = subkey.find(L'\\', pos + 1))
    {
        if (++levels == kMaxLevelsPerOpen)
        {
            win32ui::UniqueHKey middle;
            const LONG result = OpenRegistryPath(root, subkey.substr(0, pos), MAXIMUM_ALLOWED | (access & kViewFlags), false, &middle);
            return result == ERROR_SUCCESS ? OpenRegistryPath(middle.get(), subkey.substr(pos + 1), access, open_link, key) : result;
        }
    }
    const bool merged = root == HKEY_CLASSES_ROOT;
    root = MapCurrentUserRoot(root);
    const size_t null_char = subkey.find(L'\0');
    LONG result = ERROR_SUCCESS;
    if (null_char == std::wstring::npos)
    {
        result = RegOpenKeyExW(root, subkey.empty() ? nullptr : subkey.c_str(), open_link ? REG_OPTION_OPEN_LINK : 0, access, key->put());
    }
    else
    {
        const size_t split = subkey.rfind(L'\\', null_char);
        const std::wstring prefix = split == std::wstring::npos ? std::wstring() : subkey.substr(0, split);
        win32ui::UniqueHKey parent;
        result = RegOpenKeyExW(root, prefix.c_str(), 0, MAXIMUM_ALLOWED | (access & kViewFlags), parent.put());
        if (result == ERROR_SUCCESS)
        {
            result = OpenNative(parent.get(), split == std::wstring::npos ? subkey : subkey.substr(split + 1), access, open_link, key);
        }
    }

    const ULONG_PTR value = reinterpret_cast<ULONG_PTR>(root);
    const bool predefined = (value & ~static_cast<ULONG_PTR>(0xFF)) == reinterpret_cast<ULONG_PTR>(HKEY_CLASSES_ROOT);
    if (result == ERROR_ACCESS_DENIED && (g_backup_restore || g_rollback_depth) && !merged && !subkey.empty() && (predefined || !(value & 3)))
    {
        // native names are the 64-bit view, so a 32-bit view opens the parent through Win32 first
        const size_t split = predefined && (access & KEY_WOW64_32KEY) ? subkey.rfind(L'\\', null_char) : std::wstring::npos;
        win32ui::UniqueHKey base;
        if (predefined)
        {
            const std::wstring prefix = split == std::wstring::npos ? std::wstring() : subkey.substr(0, split);
            result = RegOpenKeyExW(root, prefix.c_str(), 0, MAXIMUM_ALLOWED | (access & kViewFlags), base.put());
        }
        if (result == ERROR_SUCCESS || !predefined)
        {
            result = OpenNative(predefined ? base.get() : root, split == std::wstring::npos ? subkey : subkey.substr(split + 1), access, open_link, key, REG_OPTION_BACKUP_RESTORE);
        }
    }
    return result;
}

void SetBackupRestoreMode(bool enable)
{
    g_backup_restore = enable;
}

RegistryRollback::RegistryRollback()
{
    ++g_rollback_depth;
}

RegistryRollback::~RegistryRollback()
{
    --g_rollback_depth;
}

LONG CreateRegistryKey(HKEY parent, const std::wstring& name, REGSAM access, DWORD options, win32ui::UniqueHKey* key, DWORD* disposition, const std::wstring& class_name)
{
    key->reset();
    if (name.find(L'\0') == std::wstring::npos)
    {
        const LPWSTR key_class = class_name.empty() ? nullptr : const_cast<LPWSTR>(class_name.c_str());
        LONG result = RegCreateKeyExW(parent, name.c_str(), 0, key_class, options, access, nullptr, key->put(), disposition);
        if (result == ERROR_ACCESS_DENIED && g_backup_restore)
        {
            result = RegCreateKeyExW(parent, name.c_str(), 0, key_class, options | REG_OPTION_BACKUP_RESTORE, access, nullptr, key->put(), disposition);
        }
        return result;
    }
    static const auto create_key = win32ui::ImportProc<NtCreateKeyFn>(L"ntdll.dll", "NtCreateKey");
    UNICODE_STRING counted = {};
    UNICODE_STRING counted_class = {};
    if (!create_key || !CountedName(name, &counted) || !CountedName(class_name, &counted_class))
    {
        return ERROR_INVALID_PARAMETER;
    }
    OBJECT_ATTRIBUTES attributes = {};
    InitializeObjectAttributes(&attributes, &counted, OBJ_CASE_INSENSITIVE | ((options & REG_OPTION_CREATE_LINK) ? OBJ_OPENLINK : 0ul), RootHandle(parent), nullptr);
    HANDLE handle = nullptr;
    ULONG created = 0;
    const NTSTATUS status = create_key(&handle, access & ~kViewFlags, &attributes, 0, class_name.empty() ? nullptr : &counted_class, options, &created);
    if (NT_SUCCESS(status))
    {
        key->reset(reinterpret_cast<HKEY>(handle));
        if (disposition)
        {
            *disposition = created;
        }
    }
    return win32ui::Win32FromNtStatus(status);
}

LONG RenameRegistryKey(HKEY parent, const std::wstring& old_name, const std::wstring& new_name, REGSAM view)
{
    // native rename keeps the link itself, RegRenameKey follows it and cuts names at NULs
    static const auto rename_key = win32ui::ImportProc<NtRenameKeyFn>(L"ntdll.dll", "NtRenameKey");
    win32ui::UniqueHKey key;
    LONG result = OpenRegistryPath(parent, old_name, KEY_WRITE | view, true, &key);
    if (result == ERROR_SUCCESS && !RootHandle(key.get()))
    {
        return new_name.find(L'\0') == std::wstring::npos ? RegRenameKey(key.get(), nullptr, new_name.c_str()) : ERROR_INVALID_PARAMETER;
    }
    UNICODE_STRING counted = {};
    if (result == ERROR_SUCCESS && (!rename_key || !CountedName(new_name, &counted)))
    {
        result = ERROR_INVALID_PARAMETER;
    }
    return result == ERROR_SUCCESS ? win32ui::Win32FromNtStatus(rename_key(RootHandle(key.get()), &counted)) : result;
}

// file handles instead of paths, RegSaveKeyEx and RegRestoreKey only open files themselves
LONG SaveKeyToFile(HKEY key, HANDLE file)
{
    static const auto save_key = win32ui::ImportProc<NtSaveKeyExFn>(L"ntdll.dll", "NtSaveKeyEx");
    const HANDLE handle = RootHandle(key);
    return save_key && handle ? win32ui::Win32FromNtStatus(save_key(handle, file, REG_LATEST_FORMAT)) : ERROR_INVALID_HANDLE;
}

LONG RestoreKeyFromFile(HKEY key, HANDLE file)
{
    static const auto restore_key = win32ui::ImportProc<NtRestoreKeyFn>(L"ntdll.dll", "NtRestoreKey");
    const HANDLE handle = RootHandle(key);
    return restore_key && handle ? win32ui::Win32FromNtStatus(restore_key(handle, file, REG_FORCE_RESTORE)) : ERROR_INVALID_HANDLE;
}

LONG DeleteRegistryTree(HKEY key, REGSAM view, bool* removed_any)
{
    static const auto delete_key = win32ui::ImportProc<NtDeleteKeyFn>(L"ntdll.dll", "NtDeleteKey");
    if (!key || !delete_key)
    {
        return ERROR_INVALID_PARAMETER;
    }
    wchar_t name[256] = {};
    while (true)
    {
        DWORD length = static_cast<DWORD>(_countof(name));
        // each removal moves the next child to index zero
        const LONG result = RegEnumKeyExW(key, 0, name, &length, nullptr, nullptr, nullptr, nullptr);
        if (result == ERROR_NO_MORE_ITEMS)
        {
            break;
        }
        win32ui::UniqueHKey child;
        // open link keys directly so deletion never goes into their targets
        LONG removed = result == ERROR_SUCCESS
                           ? OpenRegistryPath(key, std::wstring(name, length), DELETE | KEY_ENUMERATE_SUB_KEYS | KEY_QUERY_VALUE | view, true, &child)
                           : result;
        if (removed == ERROR_SUCCESS)
        {
            removed = DeleteRegistryTree(child.get(), view, removed_any);
        }
        if (removed != ERROR_SUCCESS)
        {
            return removed;
        }
    }
    // empty subkeys delete the key behind a remote handle
    const LONG status = RootHandle(key) ? win32ui::Win32FromNtStatus(delete_key(RootHandle(key))) : RegDeleteKeyExW(key, L"", view, 0);
    if (removed_any && status == ERROR_SUCCESS)
    {
        *removed_any = true;
    }
    return status;
}

bool DeleteNativeRegistryKey(HKEY key)
{
    static const auto delete_key = win32ui::ImportProc<NtDeleteKeyFn>(L"ntdll.dll", "NtDeleteKey");
    return key && delete_key && NT_SUCCESS(delete_key(RootHandle(key)));
}

std::optional<ULONG> QueryKeyFlags(HKEY key)
{
    ULONG flags[3] = {};
    return QueryKeyWords(key, kKeyFlagsInformation, flags) == ERROR_SUCCESS ? std::optional<ULONG>(flags[1]) : std::nullopt;
}

std::wstring QueryKeyName(HKEY key)
{
    static const auto query = win32ui::ImportProc<NtQueryKeyFn>(L"ntdll.dll", "NtQueryKey");
    std::vector<ULONG> buffer(130);
    for (int attempt = 0; query && attempt < 3; ++attempt)
    {
        ULONG needed = 0;
        const NTSTATUS status = query(RootHandle(key), kKeyNameInformation, buffer.data(), static_cast<ULONG>(buffer.size() * sizeof(ULONG)), &needed);
        if (NT_SUCCESS(status))
        {
            return std::wstring(reinterpret_cast<const wchar_t*>(buffer.data() + 1), buffer[0] / sizeof(wchar_t));
        }
        if (status != kBufferOverflow && status != kBufferTooSmall)
        {
            break;
        }
        buffer.resize(needed / sizeof(ULONG) + 1);
    }
    return {};
}

NativeKeyInfo QueryNativeKeyInfo(HKEY key)
{
    NativeKeyInfo info;
    info.native_name = QueryKeyName(key);
    ULONG flags[3] = {};
    if (QueryKeyWords(key, kKeyFlagsInformation, flags) == ERROR_SUCCESS)
    {
        info.key_flags = flags[1];
        info.control_flags = flags[2];
    }
    info.virtualization = KeyWord(key, kKeyVirtualizationInformation);
    info.trust = KeyWord(key, kKeyTrustInformation);
    info.layer = KeyWord(key, kKeyLayerInformation);
    return info;
}

LONG SetKeyLastWriteTime(HKEY key, const FILETIME& time)
{
    static const auto set_information = win32ui::ImportProc<NtSetInformationKeyFn>(L"ntdll.dll", "NtSetInformationKey");
    LARGE_INTEGER value = {};
    value.QuadPart = static_cast<LONGLONG>(win32ui::FileTimeTicks(time));
    return set_information ? win32ui::Win32FromNtStatus(set_information(RootHandle(key), kKeyWriteTimeInformation, &value, sizeof(value))) : ERROR_CALL_NOT_IMPLEMENTED;
}

LONG QueryKeyControlFlags(HKEY key, ULONG* flags)
{
    ULONG words[3] = {};
    const LONG status = QueryKeyWords(key, kKeyFlagsInformation, words);
    *flags = words[2];
    return status;
}

LONG SetKeyControlFlags(HKEY key, ULONG flags)
{
    static const auto set_information = win32ui::ImportProc<NtSetInformationKeyFn>(L"ntdll.dll", "NtSetInformationKey");
    return set_information ? win32ui::Win32FromNtStatus(set_information(RootHandle(key), kKeyControlFlagsInformation, &flags, sizeof(flags))) : ERROR_CALL_NOT_IMPLEMENTED;
}

LONG QueryValueCounted(HKEY key, const std::wstring& name, DWORD* type, BYTE* data, DWORD* size)
{
    static const auto query_value = win32ui::ImportProc<NtQueryValueKeyFn>(L"ntdll.dll", "NtQueryValueKey");
    UNICODE_STRING counted = {};
    if (!query_value || !CountedName(name, &counted) || !size || (data ? *size : 0) > MAXDWORD - kPartialHeader)
    {
        return ERROR_INVALID_PARAMETER;
    }
    std::vector<BYTE> buffer(kPartialHeader + (data ? *size : 0));
    ULONG needed = 0;
    const NTSTATUS status = query_value(RootHandle(key), &counted, kKeyValuePartialInformation, buffer.data(), static_cast<ULONG>(buffer.size()), &needed);
    const bool header = NT_SUCCESS(status) || status == kBufferOverflow;
    if (!header && status != kBufferTooSmall)
    {
        return win32ui::Win32FromNtStatus(status);
    }
    const auto* words = reinterpret_cast<const ULONG*>(buffer.data());
    if (type && header)
    {
        *type = words[1];
    }
    *size = header ? words[2] : (std::max)(needed, kPartialHeader) - kPartialHeader;
    if (!NT_SUCCESS(status))
    {
        return data ? ERROR_MORE_DATA : ERROR_SUCCESS;
    }
    if (data)
    {
        std::memcpy(data, buffer.data() + kPartialHeader, *size);
    }
    return ERROR_SUCCESS;
}

LONG SetValueCounted(HKEY key, const std::wstring& name, DWORD type, const BYTE* data, DWORD size)
{
    static const auto set_value = win32ui::ImportProc<NtSetValueKeyFn>(L"ntdll.dll", "NtSetValueKey");
    UNICODE_STRING counted = {};
    if (!set_value || !CountedName(name, &counted))
    {
        return ERROR_INVALID_PARAMETER;
    }
    return win32ui::Win32FromNtStatus(set_value(RootHandle(key), &counted, 0, type, const_cast<BYTE*>(data), size));
}

LONG DeleteValueCounted(HKEY key, const std::wstring& name)
{
    static const auto delete_value = win32ui::ImportProc<NtDeleteValueKeyFn>(L"ntdll.dll", "NtDeleteValueKey");
    UNICODE_STRING counted = {};
    if (!delete_value || !CountedName(name, &counted))
    {
        return ERROR_INVALID_PARAMETER;
    }
    return win32ui::Win32FromNtStatus(delete_value(RootHandle(key), &counted));
}
} // namespace regkit::util
