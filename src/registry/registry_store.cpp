// Copyright (C) 2026 nohuto
// SPDX-License-Identifier: AGPL-3.0-or-later

#include "registry/registry_store.h"

#include "registry/registry_backends.h"
#include "registry/registry_path.h"
#include "registry/registry_value.h"
#include "registry/virtual_registry.h"
#include "win32/registry_native.h"

#include <win32ui/handle_owner.h>
#include <win32ui/system/strings.h>

#include <algorithm>
#include <atomic>

namespace regkit
{
namespace
{

using registry_backend::virtual_store::FindRoot;

template <typename VirtualCall, typename OfflineCall, typename LiveCall>
decltype(auto) Dispatch(const RegistryNode& node, VirtualCall&& virtual_call, OfflineCall&& offline_call, LiveCall&& live_call)
{
    if (std::shared_ptr<VirtualRegistryData> data = FindRoot(node.root))
    {
        return virtual_call(*data);
    }
    if (RegistryStore::IsOfflineRoot(node.root))
    {
        return offline_call();
    }
    return live_call();
}

std::atomic<uint64_t> g_key_revision{0};

// a short temporary name keeps a maximum length name renameable
std::wstring CaseRenameStep(std::wstring_view old_name, std::wstring_view new_name)
{
    return old_name != new_name && win32ui::EqualsInsensitive(old_name, new_name) ? L"~" + std::to_wstring(GetTickCount64()) : std::wstring();
}

} // namespace

std::vector<RegistryRootEntry> RegistryStore::DefaultRoots(bool include_extra)
{
    std::vector<RegistryRootEntry> roots = {
        {HKEY_CLASSES_ROOT, L"HKEY_CLASSES_ROOT", L"HKEY_CLASSES_ROOT"},
        {HKEY_CURRENT_USER, L"HKEY_CURRENT_USER", L"HKEY_CURRENT_USER"},
        {HKEY_LOCAL_MACHINE, L"HKEY_LOCAL_MACHINE", L"HKEY_LOCAL_MACHINE"},
        {HKEY_USERS, L"HKEY_USERS", L"HKEY_USERS"},
        {HKEY_CURRENT_CONFIG, L"HKEY_CURRENT_CONFIG", L"HKEY_CURRENT_CONFIG"},
    };
    if (include_extra)
    {
        roots.push_back({HKEY_PERFORMANCE_DATA, L"HKEY_PERFORMANCE_DATA", L"HKEY_PERFORMANCE_DATA"});
        roots.push_back({HKEY_PERFORMANCE_TEXT, L"HKEY_PERFORMANCE_TEXT", L"HKEY_PERFORMANCE_TEXT"});
        roots.push_back({HKEY_PERFORMANCE_NLSTEXT, L"HKEY_PERFORMANCE_NLSTEXT", L"HKEY_PERFORMANCE_NLSTEXT"});
    }
    return roots;
}

HKEY RegistryStore::DuplicateVirtualRoot(HKEY root)
{
    return RegisterVirtualRoot(FindRoot(root));
}

bool RegistryStore::IsVirtualRoot(HKEY root)
{
    return static_cast<bool>(FindRoot(root));
}

bool RegistryStore::GetVirtualRootName(HKEY root, std::wstring* root_name)
{
    const auto data = FindRoot(root);
    *root_name = data ? data->root->name : std::wstring();
    return data != nullptr;
}

uint64_t RegistryStore::KeyRevision() noexcept
{
    return g_key_revision.load();
}

void RegistryStore::NoteKeyChange() noexcept
{
    ++g_key_revision;
}

bool RegistryStore::HasSubKeys(const RegistryNode& node)
{
    return Dispatch(
        node,
        [&](const VirtualRegistryData& data) { return registry_backend::virtual_store::HasSubKeys(data, node); },
        [&] { return registry_backend::offline::HasSubKeys(node); },
        [&] { return registry_backend::live::HasSubKeys(node); }
    );
}

bool RegistryStore::QueryKeyInfo(const RegistryNode& node, KeyInfo* info)
{
    if (!info)
    {
        return false;
    }
    return Dispatch(
        node,
        [&](const VirtualRegistryData& data) {
            return registry_backend::virtual_store::QueryKeyInfo(data, node, info);
        },
        [&] { return registry_backend::offline::QueryKeyInfo(node, info); },
        [&] { return registry_backend::live::QueryKeyInfo(node, info); }
    );
}

bool RegistryStore::KeyExists(const RegistryNode& node)
{
    KeyInfo info = {};
    if (QueryKeyInfo(node, &info))
    {
        return true;
    }
    if (node.subkey.empty())
    {
        return false;
    }
    RegistryNode parent = node;
    parent.subkey = registry_path::Parent(node.subkey);
    const std::wstring leaf = registry_path::Leaf(node.subkey);
    const std::vector<std::wstring> names = EnumSubKeyNames(parent, false);
    return std::any_of(names.begin(), names.end(), [&](const std::wstring& name) { return win32ui::EqualsInsensitive(name, leaf); });
}

LinkStatus RegistryStore::QuerySymbolicLinkTarget(const RegistryNode& node, std::wstring* target)
{
    target->clear();
    return Dispatch(
        node,
        [&](VirtualRegistryData&) { return LinkStatus::kNone; },
        [&] { return registry_backend::offline::QuerySymbolicLinkTarget(node, target); },
        [&] { return registry_backend::live::QuerySymbolicLinkTarget(node, target); }
    );
}

bool RegistryStore::IsBrokenLink(const RegistryNode& node, std::wstring* target)
{
    return Dispatch(
        node,
        [&](VirtualRegistryData&) { return false; },
        [&] { return false; },
        [&] { return registry_backend::live::IsBrokenLink(node, target); }
    );
}

KeyInspection RegistryStore::InspectKey(const RegistryNode& node, bool want_info, bool want_source)
{
    KeyInspection result = Dispatch(
        node,
        [&](VirtualRegistryData&) { return KeyInspection(); },
        [&] {
            KeyInspection offline;
            offline.link = registry_backend::offline::QuerySymbolicLinkTarget(node, nullptr) == LinkStatus::kLink;
            return offline;
        },
        [&] { return registry_backend::live::InspectKey(node, want_info, want_source); }
    );
    if (want_info && !result.info_valid)
    {
        result.info_valid = QueryKeyInfo(node, &result.info);
    }
    return result;
}

std::vector<std::wstring> RegistryStore::EnumSubKeyNames(const RegistryNode& node, bool sorted)
{
    return Dispatch(
        node,
        [&](const VirtualRegistryData& data) {
            return registry_backend::virtual_store::EnumSubKeyNames(data, node, sorted);
        },
        [&] { return registry_backend::offline::EnumSubKeyNames(node, sorted); },
        [&] { return registry_backend::live::EnumSubKeyNames(node, sorted); }
    );
}

bool RegistryStore::EnumKeyStreaming(const RegistryNode& node, const EnumerationOptions& options, KeyEnumResult* out_info, const ValueStreamCallback& value_callback, const SubkeyStreamCallback& subkey_callback, DWORD max_data_size, EnumerationScratch* scratch)
{
    if (out_info)
    {
        out_info->info = {};
        out_info->info_valid = false;
        out_info->link_status = LinkStatus::kUnknown;
        if (out_info->link_target)
        {
            out_info->link_target->clear();
        }
    }
    return Dispatch(
        node,
        [&](const VirtualRegistryData& data) {
            return registry_backend::virtual_store::EnumKeyStreaming(data, node, options, out_info, value_callback, subkey_callback, max_data_size);
        },
        [&] {
            return registry_backend::offline::EnumKeyStreaming(node, options, out_info, value_callback, subkey_callback, max_data_size, scratch);
        },
        [&] {
            const bool listed = registry_backend::live::EnumKeyStreaming(node, options, out_info, value_callback, subkey_callback, max_data_size, scratch);
            if (!options.open_link && out_info && out_info->link_target)
            {
                out_info->link_status = registry_backend::live::QuerySymbolicLinkTarget(node, out_info->link_target);
            }
            return listed;
        }
    );
}

bool RegistryStore::QueryValue(const RegistryNode& node, const std::wstring& value_name, RegistryValue* out, bool* missing)
{
    if (missing)
    {
        *missing = false;
    }
    return Dispatch(
        node,
        [&](const VirtualRegistryData& data) {
            return registry_backend::virtual_store::QueryValue(data, node, value_name, out, missing);
        },
        [&] { return registry_backend::offline::QueryValue(node, value_name, out, missing); },
        [&] { return registry_backend::live::QueryValue(node, value_name, out, missing); }
    );
}

LONG RegistryStore::SetKeyControlFlags(const RegistryNode& node, ULONG flags)
{
    NoteKeyChange();
    return Dispatch(
        node,
        [&](VirtualRegistryData&) { return static_cast<LONG>(ERROR_NOT_SUPPORTED); },
        [&] { return static_cast<LONG>(ERROR_NOT_SUPPORTED); },
        [&] {
            win32ui::UniqueHKey key;
            const LONG status = util::OpenRegistryPath(node.root, node.subkey, KEY_SET_VALUE | ViewOf(node), true, &key);
            return status == ERROR_SUCCESS ? util::SetKeyControlFlags(key.get(), flags) : status;
        }
    );
}

bool RegistryStore::QueryKeyDetails(const RegistryNode& node, KeyDetails* details, bool open_link, std::wstring* link_target)
{
    if (!details)
    {
        return false;
    }
    *details = {};
    if (link_target)
    {
        link_target->clear();
    }
    return Dispatch(
        node,
        [&](const VirtualRegistryData& data) {
            details->link_status = LinkStatus::kNone;
            return registry_backend::virtual_store::QueryKeyInfo(data, node, &details->info);
        },
        [&] { return registry_backend::offline::QueryKeyDetails(node, details, link_target); },
        [&] { return registry_backend::live::QueryKeyDetails(node, details, open_link, link_target); }
    );
}

LONG RegistryStore::CreateKey(const RegistryNode& node, const std::wstring& name, const KeyCreateOptions& options, bool* created_volatile)
{
    NoteKeyChange();
    if (created_volatile)
    {
        *created_volatile = false;
    }
    if (name.empty())
    {
        return ERROR_INVALID_PARAMETER;
    }
    return Dispatch(
        node,
        [&](VirtualRegistryData& data) {
            return options.exact && (!options.class_name.empty() || options.is_volatile) ? ERROR_NOT_SUPPORTED : registry_backend::virtual_store::CreateKey(data, node, name, options);
        },
        [&] { return options.exact && options.is_volatile ? ERROR_NOT_SUPPORTED : registry_backend::offline::CreateKey(node, name, options.class_name); },
        [&] { return registry_backend::live::CreateKey(node, name, options, created_volatile); }
    );
}

LONG RegistryStore::CreateKeyLink(const RegistryNode& node, const std::wstring& name, const std::wstring& nt_target, const KeyCreateOptions& options)
{
    NoteKeyChange();
    return Dispatch(
        node,
        [&](VirtualRegistryData&) { return ERROR_NOT_SUPPORTED; },
        [&] { return ERROR_NOT_SUPPORTED; },
        [&] { return registry_backend::live::CreateRegistryLink(node, name, nt_target, options); }
    );
}

bool RegistryStore::ReadKeySecurity(const RegistryNode& node, SECURITY_INFORMATION* parts, std::vector<BYTE>* descriptor, LONG* error)
{
    return Dispatch(
        node,
        [&](VirtualRegistryData&) { return false; },
        [&] { return registry_backend::offline::ReadKeySecurity(node, parts, descriptor, error); },
        [&] { return registry_backend::live::ReadKeySecurity(node, parts, descriptor, error); }
    );
}

bool RegistryStore::WriteKeySecurity(const RegistryNode& node, SECURITY_INFORMATION parts, const std::vector<BYTE>& descriptor, const FILETIME* last_write)
{
    NoteKeyChange();
    return Dispatch(
        node,
        [&](VirtualRegistryData&) { return descriptor.empty(); },
        // offreg cannot set a last write time, so an offline replay keeps the time of the write
        [&] { return registry_backend::offline::WriteKeySecurity(node, parts, descriptor); },
        [&] { return registry_backend::live::WriteKeySecurity(node, parts, descriptor, last_write); }
    );
}

LONG RegistryStore::DeleteKey(const RegistryNode& node, bool* may_have_removed)
{
    NoteKeyChange();
    if (may_have_removed)
    {
        *may_have_removed = false;
    }
    if (node.subkey.empty())
    {
        return ERROR_INVALID_PARAMETER;
    }
    return Dispatch(
        node,
        [&](VirtualRegistryData& data) { return registry_backend::virtual_store::DeleteKey(data, node); },
        [&] {
            if (may_have_removed)
            {
                *may_have_removed = true;
            }
            return registry_backend::offline::DeleteKey(node);
        },
        [&] { return registry_backend::live::DeleteKey(node, may_have_removed); }
    );
}

LONG RegistryStore::RenameKey(const RegistryNode& node, const std::wstring& new_name, std::wstring* temporary_path)
{
    NoteKeyChange();
    if (temporary_path)
    {
        temporary_path->clear();
    }
    if (node.subkey.empty() || new_name.empty())
    {
        return ERROR_INVALID_PARAMETER;
    }
    const std::wstring old_name = registry_path::Leaf(node.subkey);
    if (const std::wstring step = CaseRenameStep(old_name, new_name); !step.empty())
    {
        RegistryNode moved = node;
        moved.subkey = registry_path::Parent(node.subkey);
        moved = registry_path::ChildNode(moved, step);
        LONG status = RenameKey(node, step);
        if (status != ERROR_SUCCESS)
        {
            return status;
        }
        status = RenameKey(moved, new_name);
        if (status != ERROR_SUCCESS)
        {
            const LONG rollback = RenameKey(moved, old_name);
            if (rollback != ERROR_SUCCESS && temporary_path)
            {
                *temporary_path = registry_path::Build(moved);
            }
        }
        return status;
    }
    return Dispatch(
        node,
        [&](VirtualRegistryData& data) { return registry_backend::virtual_store::RenameKey(data, node, new_name); },
        [&] { return registry_backend::offline::RenameKey(node, new_name); },
        [&] { return registry_backend::live::RenameKey(node, new_name); }
    );
}

LONG RegistryStore::DeleteValue(const RegistryNode& node, const std::wstring& value_name)
{
    return Dispatch(
        node,
        [&](VirtualRegistryData& data) { return registry_backend::virtual_store::DeleteValue(data, node, value_name); },
        [&] { return registry_backend::offline::DeleteValue(node, value_name); },
        [&] { return registry_backend::live::DeleteValue(node, value_name); }
    );
}

LONG RegistryStore::SetValue(const RegistryNode& node, const std::wstring& value_name, DWORD type, const std::vector<BYTE>& data)
{
    return Dispatch(
        node,
        [&](VirtualRegistryData& virtual_data) {
            return registry_backend::virtual_store::SetValue(virtual_data, node, value_name, type, data);
        },
        [&] { return registry_backend::offline::SetValue(node, value_name, type, data); },
        [&] { return registry_backend::live::SetValue(node, value_name, type, data); }
    );
}

LONG RegistryStore::SetValues(const RegistryNode& node, const std::vector<RegistryValue>& values)
{
    if (values.empty())
    {
        return ERROR_SUCCESS;
    }
    if (!IsVirtualRoot(node.root) && !IsOfflineRoot(node.root))
    {
        return registry_backend::live::SetValues(node, values);
    }
    for (const RegistryValue& value : values)
    {
        const LONG status = SetValue(node, value.name, value.type, value.data);
        if (status != ERROR_SUCCESS)
        {
            return status;
        }
    }
    return ERROR_SUCCESS;
}

LONG RegistryStore::RenameValue(const RegistryNode& node, const std::wstring& old_name, const std::wstring& new_name, bool* both_names_left, std::wstring* temporary)
{
    if (temporary)
    {
        temporary->clear();
    }
    if (both_names_left)
    {
        *both_names_left = false;
    }
    if (new_name.empty())
    {
        return ERROR_INVALID_PARAMETER;
    }
    if (const std::wstring step = CaseRenameStep(old_name, new_name); !step.empty())
    {
        LONG status = RenameValue(node, old_name, step, both_names_left);
        if (status != ERROR_SUCCESS && temporary && both_names_left && *both_names_left)
        {
            *temporary = step;
        }
        if (status != ERROR_SUCCESS)
        {
            return status;
        }
        status = RenameValue(node, step, new_name, both_names_left);
        if (status != ERROR_SUCCESS)
        {
            bool both = false;
            const LONG rollback = RenameValue(node, step, old_name, &both);
            if (rollback != ERROR_SUCCESS)
            {
                if (temporary)
                {
                    *temporary = step;
                }
                if (both_names_left && both)
                {
                    *both_names_left = true;
                }
                return rollback;
            }
        }
        return status;
    }
    return Dispatch(
        node,
        [&](VirtualRegistryData& data) {
            return registry_backend::virtual_store::RenameValue(data, node, old_name, new_name);
        },
        [&] { return registry_backend::offline::RenameValue(node, old_name, new_name, both_names_left); },
        [&] { return registry_backend::live::RenameValue(node, old_name, new_name, both_names_left); }
    );
}

} // namespace regkit
