// Copyright (C) 2026 nohuto
// SPDX-License-Identifier: AGPL-3.0-or-later

#include "registry/hive_files.h"

#include "registry/key_algorithms.h"
#include "registry/registry_path.h"
#include "registry/registry_store.h"

#include <win32ui/handle_owner.h>
#include <win32ui/system/paths.h>
#include <win32ui/system/strings.h>

#include <cstring>
#include <cwchar>
#include <optional>
#include <unordered_set>
#include <utility>

namespace regkit
{

namespace
{

constexpr DWORD kMaxHiveValueBytes = 64 * 1024;

std::wstring ResolveDevicePath(const std::wstring& path)
{
    if (!win32ui::StartsWithInsensitive(path, L"\\Device\\"))
    {
        return path;
    }
    wchar_t drives[512] = {};
    DWORD drive_len = GetLogicalDriveStringsW(static_cast<DWORD>(_countof(drives) - 1), drives);
    if (drive_len == 0 || drive_len >= _countof(drives))
    {
        return path;
    }
    for (const wchar_t* drive = drives; *drive; drive += wcslen(drive) + 1)
    {
        wchar_t device[MAX_PATH] = {};
        wchar_t drive_root[4] = {};
        wcsncpy_s(drive_root, drive, _TRUNCATE);
        size_t root_len = wcslen(drive_root);
        if (root_len >= 2 && drive_root[1] == L':')
        {
            drive_root[2] = L'\0';
        }
        if (!QueryDosDeviceW(drive_root, device, static_cast<DWORD>(_countof(device))))
        {
            continue;
        }
        const std::wstring_view prefix(device);
        if (registry_path::HasComponentPrefix(path, prefix))
        {
            return drive_root + path.substr(prefix.size());
        }
    }
    return path;
}

std::optional<bool> HiveSignature(const std::wstring& path)
{
    const win32ui::UniqueHandle file(CreateFileW(win32ui::ExtendedPath(path.c_str()).c_str(), GENERIC_READ, FILE_SHARE_READ | FILE_SHARE_WRITE | FILE_SHARE_DELETE, nullptr, OPEN_EXISTING, FILE_ATTRIBUTE_NORMAL, nullptr));
    char signature[4] = {};
    DWORD read = 0;
    if (!file || !ReadFile(file.get(), signature, sizeof(signature), &read, nullptr))
    {
        return std::nullopt;
    }
    return read == sizeof(signature) && std::memcmp(signature, "regf", sizeof(signature)) == 0;
}

void AddOfflineHiveCandidate(std::vector<OfflineHiveCandidate>* out, std::unordered_set<std::wstring>* seen, const std::wstring& path, const std::wstring& label)
{
    // let the hive loader report unreadable candidates
    if (!win32ui::IsFile(path.c_str()) || !HiveSignature(path).value_or(true))
    {
        return;
    }
    std::wstring key = win32ui::ToLower(path);
    if (!seen->insert(key).second)
    {
        return;
    }
    std::wstring use_label = win32ui::TrimWhitespace(label);
    if (use_label.empty())
    {
        use_label = win32ui::TrimWhitespace(win32ui::FileBaseName(path));
        if (use_label.empty())
        {
            use_label = L"OfflineHive";
        }
    }
    out->push_back({path, use_label});
}

std::wstring TopLevelFolderLabel(const std::wstring& base, const std::wstring& folder)
{
    std::wstring prefix = base;
    if (!prefix.empty() && prefix.back() != L'\\' && prefix.back() != L'/')
    {
        prefix.push_back(L'\\');
    }
    if (folder.size() > prefix.size() && win32ui::StartsWithInsensitive(folder, prefix))
    {
        const std::wstring_view relative = std::wstring_view(folder).substr(prefix.size());
        return std::wstring(relative.substr(0, relative.find_first_of(L"\\/")));
    }
    return win32ui::FileBaseName(folder);
}

void CollectUserHiveCandidates(const std::wstring& folder, const std::wstring& base, std::vector<OfflineHiveCandidate>* out, std::unordered_set<std::wstring>* seen)
{
    std::wstring label = TopLevelFolderLabel(base, folder);
    std::wstring ntuser = win32ui::JoinPath(folder, L"NTUSER.DAT");
    AddOfflineHiveCandidate(out, seen, ntuser, label);
    std::wstring usrclass = win32ui::JoinPath(folder, L"USRCLASS.DAT");
    std::wstring class_label = label.empty() ? L"" : (label + L"_Classes");
    AddOfflineHiveCandidate(out, seen, usrclass, class_label);
}

void CollectUserHivesRecursive(const std::wstring& folder, const std::wstring& base, std::vector<OfflineHiveCandidate>* out, std::unordered_set<std::wstring>* seen)
{
    win32ui::ForEachFile(win32ui::JoinPath(folder, L"*").c_str(), [&](const WIN32_FIND_DATAW& data) {
        if ((data.dwFileAttributes & FILE_ATTRIBUTE_DIRECTORY) != 0 && (data.dwFileAttributes & FILE_ATTRIBUTE_REPARSE_POINT) == 0)
        {
            const std::wstring subdir = win32ui::JoinPath(folder, data.cFileName);
            CollectUserHiveCandidates(subdir, base, out, seen);
            CollectUserHivesRecursive(subdir, base, out, seen);
        }
        return true;
    });
}

bool ShouldIncludeOfflineHiveFile(std::wstring_view name)
{
    if (name.find(L'.') == std::wstring::npos)
    {
        return true;
    }
    // old .log files also start with regf, check signatures only for hive extensions
    for (const wchar_t* hive_ext : {L".dat", L".hiv", L".hve", L".hive", L".sav"})
    {
        if (win32ui::HasFileExtension(name, hive_ext))
        {
            return true;
        }
    }
    return false;
}

void CollectLooseHivesInFolder(const std::wstring& folder, std::vector<OfflineHiveCandidate>* out, std::unordered_set<std::wstring>* seen)
{
    win32ui::ForEachFile(win32ui::JoinPath(folder, L"*").c_str(), [&](const WIN32_FIND_DATAW& data) {
        if ((data.dwFileAttributes & FILE_ATTRIBUTE_DIRECTORY) == 0 && ShouldIncludeOfflineHiveFile(data.cFileName))
        {
            AddOfflineHiveCandidate(out, seen, win32ui::JoinPath(folder, data.cFileName), win32ui::FileBaseName(data.cFileName));
        }
        return true;
    });
}

} // namespace

bool IsHiveFile(const std::wstring& path)
{
    return HiveSignature(path).value_or(false);
}

std::wstring NormalizeHiveFilePath(const std::wstring& raw_path)
{
    if (raw_path.empty())
    {
        return raw_path;
    }
    std::wstring path = raw_path;
    if (win32ui::StartsWithInsensitive(path, L"\\??\\") || win32ui::StartsWithInsensitive(path, L"\\\\?\\"))
    {
        // only drive and UNC paths have a plain form, volume GUID paths keep the Win32 prefix
        if (path.size() > 5 && path[5] == L':')
        {
            path.erase(0, 4);
        }
        else if (win32ui::StartsWithInsensitive(std::wstring_view(path).substr(4), L"UNC\\"))
        {
            path.replace(0, 7, L"\\");
        }
        else
        {
            path.replace(0, 4, L"\\\\?\\");
        }
    }
    else if (win32ui::StartsWithInsensitive(path, L"\\DosDevices\\"))
    {
        path.erase(0, wcslen(L"\\DosDevices\\"));
    }
    if (registry_path::HasComponentPrefix(path, L"\\SystemRoot"))
    {
        wchar_t windows_dir[MAX_PATH] = {};
        UINT len = GetWindowsDirectoryW(windows_dir, _countof(windows_dir));
        if (len > 0 && len < _countof(windows_dir))
        {
            std::wstring suffix = path.substr(wcslen(L"\\SystemRoot"));
            path = std::wstring(windows_dir) + suffix;
        }
    }
    return ResolveDevicePath(path);
}

std::shared_ptr<const std::unordered_map<std::wstring, std::wstring>> ReadHiveList(HKEY hklm)
{
    win32ui::UniqueHKey hive_key;
    if (RegOpenKeyExW(hklm, L"SYSTEM\\CurrentControlSet\\Control\\hivelist", 0, KEY_READ, hive_key.put()) !=
        ERROR_SUCCESS)
    {
        return {};
    }
    auto hives = std::make_shared<std::unordered_map<std::wstring, std::wstring>>();
    const bool loaded = registry_backend::EnumerateKey(
        registry_backend::RegistryKeyHandle(std::move(hive_key)),
        {.values = true, .data = true, .subkeys = false},
        nullptr,
        [&](const ValueInfo& value, const BYTE* data, DWORD size) {
            if (!data || size == 0 || value.name.empty() || (value.type != REG_SZ && value.type != REG_EXPAND_SZ))
            {
                return true;
            }
            std::wstring path(reinterpret_cast<const wchar_t*>(data), size / sizeof(wchar_t));
            while (!path.empty() && path.back() == L'\0')
            {
                path.pop_back();
            }
            if (value.type == REG_EXPAND_SZ)
            {
                std::wstring expanded = win32ui::ExpandEnvironment(path.c_str());
                if (!expanded.empty())
                {
                    path = std::move(expanded);
                }
            }
            path = NormalizeHiveFilePath(path);
            if (path.empty())
            {
                return true;
            }
            hives->emplace(win32ui::ToLower(value.name), std::move(path));
            return true;
        },
        nullptr,
        kMaxHiveValueBytes,
        nullptr
    );
    return loaded ? std::move(hives) : nullptr;
}

void CollectOfflineHivesInFolder(const std::wstring& folder, std::vector<OfflineHiveCandidate>* out)
{
    if (!out)
    {
        return;
    }
    out->clear();
    std::unordered_set<std::wstring> seen;
    static const wchar_t* kMachineHives[] = {
        L"SYSTEM",
        L"SOFTWARE",
        L"SAM",
        L"SECURITY",
        L"DEFAULT",
    };
    for (const auto* name : kMachineHives)
    {
        std::wstring candidate = win32ui::JoinPath(folder, name);
        AddOfflineHiveCandidate(out, &seen, candidate, name);
    }
    CollectUserHiveCandidates(folder, folder, out, &seen);
    CollectLooseHivesInFolder(folder, out, &seen);
    CollectUserHivesRecursive(folder, folder, out, &seen);
    // labels become root addresses, so profiles that share a top folder get numbered
    std::unordered_set<std::wstring> labels;
    for (OfflineHiveCandidate& candidate : *out)
    {
        const std::wstring label = candidate.label;
        for (int number = 2; !labels.insert(win32ui::ToLower(candidate.label)).second; ++number)
        {
            candidate.label = label + L" (" + std::to_wstring(number) + L")";
        }
    }
}

std::wstring ResolveOfflineRootName(const std::wstring& path, bool is_dir, const RegistryNode* current_node)
{
    std::wstring base = win32ui::FileBaseName(path);
    if (is_dir)
    {
        HKEY root = registry_path::RootFromName(base);
        if (root == HKEY_USERS || root == HKEY_LOCAL_MACHINE)
        {
            return registry_path::RootName(root);
        }
    }
    else
    {
        if (win32ui::EqualsInsensitive(base, L"NTUSER") || win32ui::EqualsInsensitive(base, L"USRCLASS"))
        {
            return L"HKEY_USERS";
        }
        if (win32ui::EqualsInsensitive(base, L"SYSTEM") || win32ui::EqualsInsensitive(base, L"SOFTWARE") ||
            win32ui::EqualsInsensitive(base, L"SAM") || win32ui::EqualsInsensitive(base, L"SECURITY") ||
            win32ui::EqualsInsensitive(base, L"DEFAULT") || win32ui::EqualsInsensitive(base, L"COMPONENTS") ||
            win32ui::EqualsInsensitive(base, L"BCD"))
        {
            return L"HKEY_LOCAL_MACHINE";
        }
    }
    if (current_node && (current_node->root == HKEY_LOCAL_MACHINE || current_node->root == HKEY_USERS))
    {
        std::wstring root_name = registry_path::RootName(current_node->root);
        if (!root_name.empty())
        {
            return root_name;
        }
    }
    return L"HKEY_LOCAL_MACHINE";
}

} // namespace regkit
