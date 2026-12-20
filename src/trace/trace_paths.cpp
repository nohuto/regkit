// Copyright (C) 2026 nohuto
// SPDX-License-Identifier: AGPL-3.0-or-later

#include "trace/trace_paths.h"

#include "registry/registry_path.h"
#include "registry/registry_store.h"
#include "registry/registry_value.h"
#include "trace/trace_parser.h"
#include "win32/process_rights.h"

#include <win32ui/system/process_token.h>
#include <win32ui/system/strings.h>

#include <algorithm>
#include <cstring>
#include <cwctype>
#include <unordered_map>
#include <unordered_set>
#include <vector>

namespace regkit::trace
{

namespace
{

constexpr int kMaxKeyDepth = 512;

const std::wstring& CurrentControlSet()
{
    static const std::wstring current = [] {
        RegistryNode node;
        node.root = HKEY_LOCAL_MACHINE;
        node.subkey = L"SYSTEM\\Select";
        RegistryValue entry;
        DWORD number = 0;
        if (!RegistryStore::QueryValue(node, L"Current", &entry) || entry.type != REG_DWORD || entry.data.size() < sizeof(number))
        {
            return std::wstring();
        }
        std::memcpy(&number, entry.data.data(), sizeof(number));
        wchar_t buffer[32] = {};
        swprintf_s(buffer, L"ControlSet%03u", number);
        return std::wstring(buffer);
    }();
    return current;
}

bool IsNumberedControlSet(const std::wstring& text)
{
    constexpr std::wstring_view kPrefix = L"ControlSet";
    return text.size() > kPrefix.size() && win32ui::StartsWithInsensitive(text, kPrefix) &&
           std::all_of(text.begin() + kPrefix.size(), text.end(), [](wchar_t ch) { return iswdigit(ch) != 0; });
}

std::wstring WithCurrentControlSet(const std::wstring& path, bool numbered)
{
    const std::wstring& current = CurrentControlSet();
    std::vector<std::wstring> parts = registry_path::Split(path);
    if (current.empty() || parts.size() < 3 ||
        !(win32ui::EqualsInsensitive(parts[0], L"HKEY_LOCAL_MACHINE") || win32ui::EqualsInsensitive(parts[0], L"HKLM") ||
          (win32ui::EqualsInsensitive(parts[0], L"REGISTRY") && win32ui::EqualsInsensitive(parts[1], L"MACHINE"))))
    {
        return {};
    }
    const size_t system = win32ui::EqualsInsensitive(parts[0], L"REGISTRY") ? 2 : 1;
    if (parts.size() < system + 2 || !win32ui::EqualsInsensitive(parts[system], L"SYSTEM"))
    {
        return {};
    }
    std::wstring& segment = parts[system + 1];
    if (!(numbered ? IsNumberedControlSet(segment) : win32ui::EqualsInsensitive(segment, L"CurrentControlSet")) || win32ui::EqualsInsensitive(segment, current))
    {
        return {};
    }
    segment = current;
    return registry_path::Join(parts);
}

std::wstring CleanKeyText(const std::wstring& text, const std::wstring& sid)
{
    std::wstring path = text;
    if (!sid.empty())
    {
        const std::wstring marker = L"<CURRENT_USER_SID>";
        for (size_t pos = path.find(marker); pos != std::wstring::npos; pos = path.find(marker, pos + sid.size()))
        {
            path.replace(pos, marker.size(), sid);
        }
    }
    path = !path.empty() && iswspace(path.back()) ? registry_path::Clean(L"[" + path + L"]") : registry_path::Clean(path);
    if (const std::wstring& machine = win32ui::ComputerName();
        !machine.empty() && path.size() > machine.size() && registry_path::HasComponentPrefix(path, machine))
    {
        path.erase(0, machine.size() + 1);
    }
    return path;
}

std::wstring ResolveLinks(const std::wstring& path, std::unordered_map<std::wstring, std::wstring>* targets)
{
    std::wstring current = path;
    std::unordered_set<std::wstring> visited;
    for (int depth = 0; depth < 8 && visited.insert(win32ui::ToLower(current)).second; ++depth)
    {
        RegistryNode root_node;
        if (!registry_path::ParseRoot(L"[" + current + L"]", &root_node))
        {
            break;
        }
        const std::vector<std::wstring> parts = registry_path::Split(root_node.subkey);
        bool resolved = false;
        RegistryNode node = root_node;
        node.subkey.clear();
        for (size_t i = 0; i < parts.size() && !resolved; ++i)
        {
            node.subkey = registry_path::JoinSubkey(node.subkey, parts[i]);
            auto [entry, inserted] = targets->try_emplace(win32ui::ToLower(root_node.root_name + L"\\" + node.subkey));
            if (inserted)
            {
                std::wstring target;
                const LinkStatus status = RegistryStore::QuerySymbolicLinkTarget(node, &target);
                if (status == LinkStatus::kUnknown)
                {
                    targets->erase(entry);
                    continue;
                }
                if (status == LinkStatus::kLink && !target.empty())
                {
                    entry->second = NormalizeKeyPathBasic(target);
                }
            }
            const std::wstring& mapped = entry->second;
            if (mapped.empty())
            {
                continue;
            }
            const std::wstring remaining = registry_path::Join(parts, i + 1);
            current = remaining.empty() ? mapped : mapped + L"\\" + remaining;
            if (std::ranges::count(current, L'\\') > kMaxKeyDepth)
            {
                return {};
            }
            resolved = true;
        }
        if (!resolved)
        {
            break;
        }
    }
    return current;
}

} // namespace

std::wstring MapControlSetToCurrent(const std::wstring& path)
{
    return WithCurrentControlSet(path, true);
}

std::wstring NormalizeKeyPathBasic(const std::wstring& text)
{
    const std::wstring sid = util::GetCurrentUserSidString();
    std::wstring path = CleanKeyText(text, sid);
    if (path.empty())
    {
        return {};
    }
    constexpr std::wstring_view kMachineClasses = L"REGISTRY\\MACHINE\\SOFTWARE\\Classes";
    if (registry_path::HasComponentPrefix(path, kMachineClasses))
    {
        path.replace(0, kMachineClasses.size(), L"HKEY_CLASSES_ROOT");
    }
    path = iswspace(path.back()) ? registry_path::Normalize(L"[" + path + L"]", sid) : registry_path::Normalize(path, sid);
    const std::wstring current_user = L"HKEY_USERS\\" + sid;
    if (!sid.empty() && registry_path::HasComponentPrefix(path, current_user))
    {
        path.replace(0, current_user.size(), L"HKEY_CURRENT_USER");
    }
    RegistryNode node;
    if (std::ranges::count(path, L'\\') > kMaxKeyDepth || !registry_path::ParseRoot(path, &node))
    {
        return {};
    }
    const std::wstring replaced = WithCurrentControlSet(path, false);
    return replaced.empty() ? path : replaced;
}

std::wstring LookupPathLower(const std::wstring& text, bool resolve_links)
{
    const std::wstring path = resolve_links ? PathNormalizers().key(text) : NormalizeKeyPathBasic(text);
    return win32ui::ToLower(path.empty() ? text : path);
}

std::wstring NormalizeSelectionPath(const std::wstring& text)
{
    const std::wstring path = CleanKeyText(text, util::GetCurrentUserSidString());
    if (!win32ui::StartsWithInsensitive(path, L"REGISTRY"))
    {
        return path;
    }
    const size_t rest = path.find_first_not_of(L'\\', 8);
    return rest == std::wstring::npos ? L"REGISTRY" : L"REGISTRY\\" + path.substr(rest);
}

Normalizers PathNormalizers()
{
    Normalizers normalizers;
    normalizers.key = [targets = std::unordered_map<std::wstring, std::wstring>()](const std::wstring& text) mutable {
        const std::wstring path = NormalizeKeyPathBasic(text);
        return path.empty() ? path : ResolveLinks(path, &targets);
    };
    normalizers.display = NormalizeSelectionPath;
    return normalizers;
}

} // namespace regkit::trace
