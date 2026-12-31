// Copyright (C) 2026 nohuto
// SPDX-License-Identifier: AGPL-3.0-or-later

#include "registry/registry_backends.h"

#include "registry/key_algorithms.h"
#include "registry/virtual_registry.h"

#include <win32ui/system/strings.h>

#include <algorithm>
#include <memory>
#include <mutex>
#include <ranges>
#include <shared_mutex>
#include <string_view>
#include <unordered_map>
#include <utility>

namespace regkit
{
namespace
{

constexpr std::wstring_view kInvalidKeyChars(L"\0\r\n", 3);

struct RootEntry
{
    std::shared_ptr<VirtualRegistryData> data;
    std::unique_ptr<int> handle_tag;
};

std::mutex g_roots_mutex;
std::unordered_map<HKEY, RootEntry> g_roots;

VirtualRegistryKey* FindKey(VirtualRegistryKey* current, std::wstring_view subkey)
{
    for (size_t start = 0; current && start < subkey.size(); ++start)
    {
        const size_t end = std::min(subkey.find(L'\\', start), subkey.size());
        if (end > start)
        {
            const auto child = current->children.find(win32ui::ToLower(subkey.substr(start, end - start)));
            current = child == current->children.end() ? nullptr : child->second.get();
        }
        start = end;
    }
    return current;
}

std::vector<std::wstring> ChildNames(const VirtualRegistryKey& key, bool sorted)
{
    std::vector<std::wstring> names;
    names.reserve(key.children.size());
    for (const auto& child : key.children)
    {
        if (child.second)
        {
            names.push_back(child.second->name);
        }
    }
    if (sorted)
    {
        registry_path::SortNames(&names);
    }
    return names;
}

} // namespace

HKEY RegistryStore::RegisterVirtualRoot(const std::shared_ptr<VirtualRegistryData>& data)
{
    if (!data)
    {
        return nullptr;
    }
    auto handle_tag = std::make_unique<int>(0);
    const HKEY handle = reinterpret_cast<HKEY>(handle_tag.get());
    std::lock_guard<std::mutex> lock(g_roots_mutex);
    g_roots.emplace(handle, RootEntry{data, std::move(handle_tag)});
    return handle;
}

void RegistryStore::UnregisterVirtualRoot(HKEY root)
{
    std::lock_guard<std::mutex> lock(g_roots_mutex);
    g_roots.erase(root);
}

namespace registry_backend::virtual_store
{

std::shared_ptr<VirtualRegistryData> FindRoot(HKEY root)
{
    if (!root)
    {
        return {};
    }
    std::lock_guard<std::mutex> lock(g_roots_mutex);
    const auto entry = g_roots.find(root);
    if (entry == g_roots.end())
    {
        return {};
    }
    return entry->second.data;
}

bool HasSubKeys(const VirtualRegistryData& data, const RegistryNode& node)
{
    std::shared_lock lock(data.mutex);
    const VirtualRegistryKey* key = FindKey(data.root.get(), node.subkey);
    return key && !key->children.empty();
}

bool QueryKeyInfo(const VirtualRegistryData& data, const RegistryNode& node, KeyInfo* info)
{
    std::shared_lock lock(data.mutex);
    const VirtualRegistryKey* key = FindKey(data.root.get(), node.subkey);
    if (!key)
    {
        return false;
    }
    info->subkey_count = static_cast<DWORD>(key->children.size());
    info->value_count = static_cast<DWORD>(key->values.size());
    info->last_write = {};
    return true;
}

std::vector<std::wstring> EnumSubKeyNames(const VirtualRegistryData& data, const RegistryNode& node, bool sorted)
{
    std::shared_lock lock(data.mutex);
    const VirtualRegistryKey* key = FindKey(data.root.get(), node.subkey);
    if (!key)
    {
        return {};
    }
    return ChildNames(*key, sorted);
}

bool EnumKeyStreaming(const VirtualRegistryData& data, const RegistryNode& node, const RegistryStore::EnumerationOptions& options, RegistryStore::KeyEnumResult* out_info, const RegistryStore::ValueStreamCallback& value_callback, const RegistryStore::SubkeyStreamCallback& subkey_callback, DWORD max_data_size)
{
    struct PendingValue
    {
        ValueInfo info;
        std::vector<BYTE> bytes;
        DWORD size;
    };

    // callbacks run unlocked, a full search queue waits for the ui thread, which locks exclusively to edit
    std::vector<PendingValue> values;
    std::vector<std::wstring> children;
    {
        const auto revision = ObserveRevision(out_info);
        std::shared_lock lock(data.mutex);
        const VirtualRegistryKey* key = FindKey(data.root.get(), node.subkey);
        if (!key)
        {
            if (out_info)
            {
                out_info->error = ERROR_FILE_NOT_FOUND;
            }
            return false;
        }
        if (out_info)
        {
            out_info->info.subkey_count = static_cast<DWORD>(key->children.size());
            out_info->info.value_count = static_cast<DWORD>(key->values.size());
            out_info->info.last_write = {};
            out_info->info_valid = true;
            if (out_info->want_options)
            {
                out_info->options.removed_values = key->removed_values;
                out_info->options.removed = key->removed;
                out_info->options.create = key->create;
            }
        }
        if (options.values && value_callback)
        {
            values.reserve(key->values.size());
            for (const auto& entry : key->values)
            {
                const RegistryValue& value = entry.second;
                const bool data_available = options.data && value.data.size() <= max_data_size;
                values.push_back({{value.name, value.type}, data_available ? value.data : std::vector<BYTE>(), static_cast<DWORD>(value.data.size())});
            }
        }
        if (options.subkeys && subkey_callback)
        {
            children = ChildNames(*key, options.ordered);
        }
    }
    if (options.ordered)
    {
        std::sort(values.begin(), values.end(), [](const auto& left, const auto& right) { return win32ui::CompareInsensitive(left.info.name, right.info.name) < 0; });
    }
    for (const auto& [info, bytes, size] : values)
    {
        if (!value_callback(info, bytes.empty() ? nullptr : bytes.data(), size))
        {
            return false;
        }
    }
    for (const std::wstring& name : children)
    {
        if (!subkey_callback(name))
        {
            return false;
        }
    }
    return true;
}

bool QueryValue(const VirtualRegistryData& data, const RegistryNode& node, const std::wstring& value_name, RegistryValue* out, bool* missing)
{
    std::shared_lock lock(data.mutex);
    const VirtualRegistryKey* key = FindKey(data.root.get(), node.subkey);
    if (!key)
    {
        return false;
    }
    const auto value = key->values.find(win32ui::ToLower(value_name));
    if (value == key->values.end())
    {
        if (missing)
        {
            *missing = true;
        }
        return false;
    }
    if (out)
    {
        *out = value->second;
    }
    return true;
}

LONG CreateKey(VirtualRegistryData& data, const RegistryNode& node, const std::wstring& name, const KeyCreateOptions& options)
{
    if (name.find_first_of(kInvalidKeyChars) != std::wstring::npos)
    {
        return ERROR_INVALID_NAME;
    }
    const auto depth = std::ranges::count_if(std::views::split(node.subkey, L'\\'), [](const auto& part) { return !part.empty(); });
    if (depth >= kMaxVirtualKeyDepth)
    {
        return ERROR_INVALID_PARAMETER;
    }
    std::unique_lock lock(data.mutex);
    VirtualRegistryKey* parent = FindKey(data.root.get(), node.subkey);
    if (!parent)
    {
        return ERROR_FILE_NOT_FOUND;
    }
    const std::wstring lower_name = win32ui::ToLower(name);
    if (parent->children.contains(lower_name))
    {
        return ERROR_ALREADY_EXISTS;
    }
    auto child = std::make_unique<VirtualRegistryKey>();
    child->name = name;
    child->removed_values = options.removed_values;
    child->removed = options.removed;
    child->create = options.create;
    parent->children.emplace(lower_name, std::move(child));
    return ERROR_SUCCESS;
}

LONG DeleteKey(VirtualRegistryData& data, const RegistryNode& node)
{
    std::unique_lock lock(data.mutex);
    RegistryNode parent_node;
    std::wstring name;
    if (!SplitNode(node, &parent_node, &name))
    {
        return ERROR_INVALID_PARAMETER;
    }
    VirtualRegistryKey* parent = FindKey(data.root.get(), parent_node.subkey);
    return parent && parent->children.erase(win32ui::ToLower(name)) ? ERROR_SUCCESS : ERROR_FILE_NOT_FOUND;
}

LONG RenameKey(VirtualRegistryData& data, const RegistryNode& node, const std::wstring& new_name)
{
    if (new_name.find_first_of(kInvalidKeyChars) != std::wstring::npos)
    {
        return ERROR_INVALID_NAME;
    }
    std::unique_lock lock(data.mutex);
    RegistryNode parent_node;
    std::wstring old_name;
    if (!SplitNode(node, &parent_node, &old_name))
    {
        return ERROR_INVALID_PARAMETER;
    }
    VirtualRegistryKey* parent = FindKey(data.root.get(), parent_node.subkey);
    if (!parent)
    {
        return ERROR_FILE_NOT_FOUND;
    }
    std::wstring new_lower = win32ui::ToLower(new_name);
    auto source = parent->children.find(win32ui::ToLower(old_name));
    if (source == parent->children.end() || !source->second)
    {
        return ERROR_FILE_NOT_FOUND;
    }
    if (parent->children.contains(new_lower))
    {
        return ERROR_ALREADY_EXISTS;
    }
    std::wstring name = new_name;
    auto node_handle = parent->children.extract(source);
    node_handle.key() = std::move(new_lower);
    node_handle.mapped()->name.swap(name);
    parent->children.insert(std::move(node_handle));
    return ERROR_SUCCESS;
}

LONG DeleteValue(VirtualRegistryData& data, const RegistryNode& node, const std::wstring& value_name)
{
    std::unique_lock lock(data.mutex);
    VirtualRegistryKey* key = FindKey(data.root.get(), node.subkey);
    return key && key->values.erase(win32ui::ToLower(value_name)) ? ERROR_SUCCESS : ERROR_FILE_NOT_FOUND;
}

LONG SetValue(VirtualRegistryData& data, const RegistryNode& node, const std::wstring& value_name, DWORD type, const std::vector<BYTE>& value_data)
{
    std::unique_lock lock(data.mutex);
    VirtualRegistryKey* key = FindKey(data.root.get(), node.subkey);
    if (!key)
    {
        return ERROR_FILE_NOT_FOUND;
    }
    RegistryValue& value = key->values[win32ui::ToLower(value_name)];
    value.name = value_name;
    value.type = type;
    value.data = value_data;
    return ERROR_SUCCESS;
}

LONG RenameValue(VirtualRegistryData& data, const RegistryNode& node, const std::wstring& old_name, const std::wstring& new_name)
{
    std::unique_lock lock(data.mutex);
    VirtualRegistryKey* key = FindKey(data.root.get(), node.subkey);
    if (!key)
    {
        return ERROR_FILE_NOT_FOUND;
    }
    std::wstring new_lower = win32ui::ToLower(new_name);
    auto source = key->values.find(win32ui::ToLower(old_name));
    if (source == key->values.end())
    {
        return ERROR_FILE_NOT_FOUND;
    }
    if (key->values.contains(new_lower))
    {
        return ERROR_ALREADY_EXISTS;
    }
    std::wstring name = new_name;
    auto node_handle = key->values.extract(source);
    node_handle.key() = std::move(new_lower);
    node_handle.mapped().name.swap(name);
    key->values.insert(std::move(node_handle));
    return ERROR_SUCCESS;
}

} // namespace registry_backend::virtual_store

} // namespace regkit
