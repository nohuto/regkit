// Copyright (C) 2026 nohuto
// SPDX-License-Identifier: AGPL-3.0-or-later

#include "win32/key_handle_snapshot.h"

#include <win32ui/handle_owner.h>
#include <win32ui/system/error_text.h>
#include <win32ui/system/process_token.h>
#include <win32ui/system_api.h>

#include <tlhelp32.h>
#include <winternl.h>

#include <algorithm>
#include <cstddef>
#include <unordered_map>

namespace regkit::win32
{

namespace
{

constexpr ULONG kSystemExtendedHandleInformation = 64;
constexpr ULONG kObjectNameInformation = 1;
constexpr NTSTATUS kInfoLengthMismatch = static_cast<NTSTATUS>(0xC0000004L);
constexpr NTSTATUS kBufferOverflow = static_cast<NTSTATUS>(0x80000005L);
constexpr NTSTATUS kBufferTooSmall = static_cast<NTSTATUS>(0xC0000023L);
constexpr size_t kInitialTableBytes = 256 * 1024;
constexpr size_t kTableMarginBytes = 64 * 1024;
constexpr size_t kMaxTableBytes = 512 * 1024 * 1024;

struct HandleEntry
{
    PVOID object;
    ULONG_PTR process_id;
    ULONG_PTR handle;
    ULONG access;
    USHORT back_trace_index;
    USHORT type_index;
    ULONG attributes;
    ULONG reserved;

    bool operator<(const HandleEntry& other) const
    {
        return process_id != other.process_id ? process_id < other.process_id : handle < other.handle;
    }
};

struct HandleTable
{
    ULONG_PTR count;
    ULONG_PTR reserved;
    HandleEntry entries[1];
};

using QuerySystemInformationFn = NTSTATUS(NTAPI*)(ULONG, PVOID, ULONG, PULONG);
using QueryObjectFn = NTSTATUS(NTAPI*)(HANDLE, ULONG, PVOID, ULONG, PULONG);

DWORD QueryHandleTable(std::vector<ULONG_PTR>* buffer)
{
    static const auto query = win32ui::ImportProc<QuerySystemInformationFn>(L"ntdll.dll", "NtQuerySystemInformation");
    if (!query)
    {
        return ERROR_PROC_NOT_FOUND;
    }
    size_t bytes = kInitialTableBytes;
    for (int attempt = 0; attempt < 8; ++attempt)
    {
        buffer->resize(bytes / sizeof(ULONG_PTR) + 1);
        ULONG needed = 0;
        const NTSTATUS status = query(kSystemExtendedHandleInformation, buffer->data(), static_cast<ULONG>(buffer->size() * sizeof(ULONG_PTR)), &needed);
        if (status >= 0)
        {
            return ERROR_SUCCESS;
        }
        if (status != kInfoLengthMismatch)
        {
            return win32ui::Win32FromNtStatus(status);
        }
        bytes = needed > bytes ? needed + kTableMarginBytes : bytes * 2;
        if (bytes > kMaxTableBytes)
        {
            return ERROR_NOT_ENOUGH_MEMORY;
        }
    }
    return ERROR_INSUFFICIENT_BUFFER;
}

void QueryName(QueryObjectFn query, HANDLE handle, std::vector<ULONG_PTR>* buffer, std::wstring* name)
{
    for (int attempt = 0; attempt < 4; ++attempt)
    {
        const ULONG bytes = static_cast<ULONG>(buffer->size() * sizeof(ULONG_PTR));
        ULONG needed = 0;
        const NTSTATUS status = query(handle, kObjectNameInformation, buffer->data(), bytes, &needed);
        if (status >= 0)
        {
            const auto* text = reinterpret_cast<const UNICODE_STRING*>(buffer->data());
            if (text->Buffer)
            {
                name->assign(text->Buffer, text->Length / sizeof(wchar_t));
            }
            return;
        }
        if ((status != kInfoLengthMismatch && status != kBufferOverflow && status != kBufferTooSmall) ||
            needed <= bytes)
        {
            return;
        }
        buffer->resize(needed / sizeof(ULONG_PTR) + 1);
    }
}

std::unordered_map<ULONG_PTR, std::wstring> ProcessNames()
{
    std::unordered_map<ULONG_PTR, std::wstring> names;
    win32ui::UniqueHandle snapshot(CreateToolhelp32Snapshot(TH32CS_SNAPPROCESS, 0));
    PROCESSENTRY32W entry = {};
    entry.dwSize = sizeof(entry);
    if (snapshot && Process32FirstW(snapshot.get(), &entry))
    {
        do
        {
            names.emplace(entry.th32ProcessID, entry.szExeFile);
        } while (Process32NextW(snapshot.get(), &entry));
    }
    return names;
}

DWORD LoadKeyEntries(std::vector<HandleEntry>* keys)
{
    win32ui::UniqueHKey probe;
    const LSTATUS opened = RegOpenKeyExW(HKEY_LOCAL_MACHINE, L"SOFTWARE", 0, KEY_QUERY_VALUE, probe.put());
    if (opened != ERROR_SUCCESS)
    {
        return static_cast<DWORD>(opened);
    }
    std::vector<ULONG_PTR> buffer;
    const DWORD error = QueryHandleTable(&buffer);
    if (error != ERROR_SUCCESS)
    {
        return error;
    }
    const auto* table = reinterpret_cast<const HandleTable*>(buffer.data());
    const size_t capacity = (buffer.size() * sizeof(ULONG_PTR) - offsetof(HandleTable, entries)) / sizeof(HandleEntry);
    const HandleEntry* begin = table->entries;
    const HandleEntry* end = begin + std::min<size_t>(table->count, capacity);
    const ULONG_PTR self = GetCurrentProcessId();
    const ULONG_PTR probe_handle = reinterpret_cast<ULONG_PTR>(probe.get());
    const HandleEntry* probe_entry = std::find_if(
        begin,
        end,
        [&](const HandleEntry& entry) { return entry.process_id == self && entry.handle == probe_handle; }
    );
    if (probe_entry == end)
    {
        return ERROR_NOT_SUPPORTED;
    }
    for (const HandleEntry* entry = begin; entry != end; ++entry)
    {
        if (entry->type_index == probe_entry->type_index && entry != probe_entry)
        {
            keys->push_back(*entry);
        }
    }
    std::sort(keys->begin(), keys->end());
    return ERROR_SUCCESS;
}

bool Matches(const std::vector<HandleEntry>& keys, ULONG_PTR pid, ULONG_PTR handle, const KeyHandle& row)
{
    const HandleEntry slot = {nullptr, pid, handle};
    const auto entry = std::lower_bound(keys.begin(), keys.end(), slot);
    return entry != keys.end() && entry->process_id == pid && entry->handle == handle &&
           reinterpret_cast<ULONG_PTR>(entry->object) == row.object && entry->access == row.access;
}

} // namespace

KeyHandleSnapshot SnapshotKeyHandles(const std::atomic_bool& cancel)
{
    KeyHandleSnapshot snapshot;
    static const auto query_object = win32ui::ImportProc<QueryObjectFn>(L"ntdll.dll", "NtQueryObject");
    if (!query_object)
    {
        snapshot.error = ERROR_PROC_NOT_FOUND;
        return snapshot;
    }
    const win32ui::PrivilegeScope debug({SE_DEBUG_NAME});
    std::vector<HandleEntry> keys;
    FILETIME table_time;
    GetSystemTimeAsFileTime(&table_time);
    snapshot.error = LoadKeyEntries(&keys);
    if (snapshot.error != ERROR_SUCCESS)
    {
        return snapshot;
    }
    const ULONG_PTR self = GetCurrentProcessId();
    const std::unordered_map<ULONG_PTR, std::wstring> names = ProcessNames();
    std::vector<win32ui::UniqueHandle> duplicates;
    duplicates.reserve(keys.size());
    snapshot.handles.reserve(keys.size());
    for (size_t first = 0; first < keys.size() && !cancel.load();)
    {
        const ULONG_PTR pid = keys[first].process_id;
        size_t last = first;
        while (last < keys.size() && keys[last].process_id == pid)
        {
            ++last;
        }
        win32ui::UniqueHandle process(pid == self ? nullptr : OpenProcess(PROCESS_DUP_HANDLE | PROCESS_QUERY_LIMITED_INFORMATION, FALSE, static_cast<DWORD>(pid)));
        const HANDLE source = pid == self ? GetCurrentProcess() : process.get();
        if (!source)
        {
            ++snapshot.inaccessible_processes;
            first = last;
            continue;
        }
        // a process created after the table read reuses the id of one that exited
        FILETIME created, unused;
        if (process && GetProcessTimes(process.get(), &created, &unused, &unused, &unused) && CompareFileTime(&created, &table_time) >= 0)
        {
            first = last;
            continue;
        }
        const auto process_name = names.find(pid);
        for (; first < last && !cancel.load(); ++first)
        {
            const HandleEntry& entry = keys[first];
            KeyHandle row;
            row.process_id = pid;
            row.handle = entry.handle;
            row.object = reinterpret_cast<ULONG_PTR>(entry.object);
            row.access = entry.access;
            row.attributes = entry.attributes;
            if (process_name != names.end())
            {
                row.process = process_name->second;
            }
            auto& duplicate = duplicates.emplace_back();
            DuplicateHandle(source, reinterpret_cast<HANDLE>(entry.handle), GetCurrentProcess(), duplicate.put(), 0, FALSE, DUPLICATE_SAME_ACCESS);
            snapshot.handles.push_back(std::move(row));
        }
        first = last;
    }
    if (cancel.load() || duplicates.empty())
    {
        return snapshot;
    }
    // a source slot can be reused before duplication, check the held copies together
    keys.clear();
    snapshot.error = LoadKeyEntries(&keys);
    if (snapshot.error != ERROR_SUCCESS)
    {
        return snapshot;
    }
    std::vector<ULONG_PTR> name_buffer(1024 / sizeof(ULONG_PTR));
    for (size_t i = 0; i < duplicates.size() && !cancel.load(); ++i)
    {
        KeyHandle& row = snapshot.handles[i];
        const HANDLE copy = duplicates[i].get();
        if (copy && row.object && Matches(keys, self, reinterpret_cast<ULONG_PTR>(copy), row))
        {
            QueryName(query_object, copy, &name_buffer, &row.name);
        }
    }
    return snapshot;
}

DWORD CloseKeyHandles(const std::vector<KeyHandle>& targets, bool* uncertain)
{
    *uncertain = false;
    const win32ui::PrivilegeScope debug({SE_DEBUG_NAME});
    std::vector<HandleEntry> keys;
    DWORD result = LoadKeyEntries(&keys);
    if (result != ERROR_SUCCESS)
    {
        return result;
    }
    const ULONG_PTR self = GetCurrentProcessId();
    std::unordered_map<ULONG_PTR, win32ui::UniqueHandle> processes;
    for (const KeyHandle& target : targets)
    {
        if (target.process_id == self || !Matches(keys, target.process_id, target.handle, target))
        {
            result = ERROR_INVALID_HANDLE;
            continue;
        }
        auto& process = processes[target.process_id];
        if (!process)
        {
            process.reset(OpenProcess(PROCESS_DUP_HANDLE, FALSE, static_cast<DWORD>(target.process_id)));
            if (!process)
            {
                result = GetLastError();
                continue;
            }
        }
        // source handle can close even when the duplication fails
        if (!DuplicateHandle(process.get(), reinterpret_cast<HANDLE>(target.handle), nullptr, nullptr, 0, FALSE, DUPLICATE_CLOSE_SOURCE))
        {
            result = GetLastError();
            *uncertain = true;
        }
    }
    return result;
}

} // namespace regkit::win32
