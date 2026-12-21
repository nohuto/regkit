// Copyright (C) 2026 nohuto
// SPDX-License-Identifier: AGPL-3.0-or-later

#include "registry/registry_backends.h"

#include "registry/key_algorithms.h"
#include "win32/registry_native.h"

#include <win32ui/handle_owner.h>

#include <utility>

namespace regkit::registry_backend::live
{
namespace
{

class LiveKey : public RegistryKeyHandle
{
  public:
    LiveKey(const RegistryNode& node, REGSAM access, bool open_link = false)
    {
        if (node.root)
        {
            error_ = util::OpenRegistryPath(node.root, node.subkey, access | ViewOf(node), open_link, &key_);
        }
    }

    LiveKey() = default;
    using RegistryKeyHandle::RegistryKeyHandle;

    win32ui::UniqueHKey Take()
    {
        return std::move(key_);
    }

    LONG error() const noexcept
    {
        return error_;
    }

  private:
    LONG error_ = ERROR_INVALID_HANDLE;
};

bool CanOpenRelative(const RegistryNode& node, const RegistryStore::EnumerationOptions& options, std::wstring_view leaf)
{
    if constexpr (sizeof(void*) != 8)
    {
        return false;
    }
    if ((!options.parent && !options.keep_open) || !options.subkeys || options.open_link ||
        node.view || node.subkey.empty() || !util::IsLocalRoot(node.root) || node.root == HKEY_CLASSES_ROOT)
    {
        return false;
    }
    // perflib language keys need win32 to supply counter data
    return node.root != HKEY_LOCAL_MACHINE || (options.parent ? !win32ui::EqualsInsensitive(leaf, L"Perflib") : !win32ui::ContainsInsensitive(node.subkey, L"\\Perflib"));
}

LiveKey OpenInspected(const RegistryNode& node, const std::wstring& native, LONG* error)
{
    if (!KernelHandle(node) || node.view || (native.empty() && node.root == HKEY_CLASSES_ROOT && !node.subkey.empty()))
    {
        win32ui::UniqueHKey handle;
        *error = util::OpenRegistryPath(node.root, node.subkey, KEY_QUERY_VALUE | ViewOf(node), true, &handle);
        return LiveKey(std::move(handle));
    }
    return LiveKey(util::OpenNativeRegistryKey(native, KEY_QUERY_VALUE, true, error));
}

LinkStatus InspectLink(const RegistryNode& node, const LiveKey& key, std::wstring* target, KeyInspection* inspection)
{
    if (!key)
    {
        return LinkStatus::kUnknown;
    }
    const bool local = KernelHandle(node);
    if (!local && inspection)
    {
        std::wstring marker;
        inspection->link = ReadLinkTarget(key, target ? target : &marker);
        return LinkStatus::kUnknown;
    }
    const auto flags = local ? util::QueryKeyFlags(key.get()) : std::nullopt;
    const bool link = flags.value_or(0) & util::kKeyFlagLink;
    if (inspection)
    {
        inspection->is_volatile = flags.value_or(0) & util::kKeyFlagVolatile;
        inspection->link = link;
        if (!flags)
        {
            inspection->link_query_failed = true;
            return LinkStatus::kUnknown;
        }
    }
    if (flags && !link)
    {
        return LinkStatus::kNone;
    }
    if (target)
    {
        ReadLinkTarget(key, target);
    }
    return flags ? LinkStatus::kLink : LinkStatus::kUnknown;
}

LiveKey OpenSecurity(const RegistryNode& node, REGSAM access, SECURITY_INFORMATION* parts)
{
    if (*parts & SACL_SECURITY_INFORMATION)
    {
        LiveKey key(node, access | ACCESS_SYSTEM_SECURITY, true);
        if (key)
        {
            return key;
        }
        *parts &= ~SACL_SECURITY_INFORMATION;
    }
    return LiveKey(node, access, true);
}

} // namespace

bool HasSubKeys(const RegistryNode& node)
{
    LiveKey key(node, KEY_QUERY_VALUE);
    return key && registry_backend::HasSubKeys(key);
}

bool QueryKeyInfo(const RegistryNode& node, KeyInfo* info)
{
    LiveKey key(node, kKeyReadAccess);
    return key && registry_backend::QueryKeyInfo(key, info);
}

LinkStatus QuerySymbolicLinkTarget(const RegistryNode& node, std::wstring* target)
{
    target->clear();
    LONG error = ERROR_SUCCESS;
    const LiveKey key = OpenInspected(node, registry_path::BuildNative(node), &error);
    return InspectLink(node, key, target, nullptr);
}

bool IsBrokenLink(const RegistryNode& node, std::wstring* target)
{
    const LinkStatus status = QuerySymbolicLinkTarget(node, target);
    if (status == LinkStatus::kNone || (status == LinkStatus::kUnknown && target->empty()))
    {
        return false;
    }
    LONG error = ERROR_SUCCESS;
    if (status == LinkStatus::kUnknown || target->empty())
    {
        // following the source keeps resolution on its machine and ignores ordinary keys with a marker value
        error = LiveKey(node, KEY_QUERY_VALUE).error();
    }
    else
    {
        util::OpenNativeRegistryKey(*target, KEY_QUERY_VALUE, false, &error);
    }
    return error == ERROR_FILE_NOT_FOUND || error == ERROR_PATH_NOT_FOUND;
}

KeyInspection InspectKey(const RegistryNode& node, bool want_info, bool want_source)
{
    KeyInspection result;
    LONG error = ERROR_SUCCESS;
    // native paths identify volatile hives even in redirected views
    const std::wstring native = registry_path::BuildNative(node);
    const LiveKey key = OpenInspected(node, native, &error);
    if (want_source && key && node.root == HKEY_CLASSES_ROOT)
    {
        result.class_source = registry_path::ClassesSource(util::QueryKeyName(key.get()));
    }
    result.denied = error == ERROR_ACCESS_DENIED;
    InspectLink(node, key, nullptr, &result);
    result.is_volatile = result.is_volatile || registry_path::InVolatileHive(native);
    if (key && want_info && !result.link)
    {
        result.info_valid = registry_backend::QueryKeyInfo(key, &result.info);
    }
    return result;
}

std::vector<std::wstring> EnumSubKeyNames(const RegistryNode& node, bool sorted)
{
    LiveKey key(node, kKeyReadAccess);
    return key ? SubKeyNames(key, sorted) : std::vector<std::wstring>();
}

bool EnumKeyStreaming(const RegistryNode& node, const RegistryStore::EnumerationOptions& options, RegistryStore::KeyEnumResult* out_info, const RegistryStore::ValueStreamCallback& value_callback, const RegistryStore::SubkeyStreamCallback& subkey_callback, DWORD max_data_size, EnumerationScratch* scratch)
{
    const REGSAM access = options.subkeys ? kKeyReadAccess : KEY_QUERY_VALUE;
    const auto leaf = options.parent ? registry_path::LeafView(node.subkey) : std::wstring_view();
    const bool relative = CanOpenRelative(node, options, leaf);
    LiveKey key;
    if (relative && options.parent)
    {
        key = LiveKey(util::OpenRegistryChild(options.parent->get(), leaf, access));
    }
    const HKEY native = key.get();
    if (!key)
    {
        key = LiveKey(node, access, options.open_link);
    }
    if (key && out_info && out_info->resolved_path && KernelHandle(node))
    {
        *out_info->resolved_path = util::QueryKeyName(key.get());
    }
    bool include_values = options.values;
    bool include_subkeys = options.subkeys;
    if (key && out_info && out_info->want_options && (out_info->link_target || KernelHandle(node)))
    {
        KeyInspection inspection;
        out_info->link_status = InspectLink(node, key, out_info->link_target, &inspection);
        if (inspection.link_query_failed)
        {
            return false;
        }
        out_info->options.is_volatile = inspection.is_volatile;
        if (inspection.link && out_info->link_target)
        {
            if (out_info->link_status != LinkStatus::kLink || out_info->link_target->empty())
            {
                return false;
            }
            include_values = false;
            include_subkeys = false;
        }
    }
    else if (out_info && out_info->want_link)
    {
        out_info->link_status = InspectLink(node, key, nullptr, nullptr);
    }
    if (!key && out_info)
    {
        out_info->error = key.error();
    }
    const bool listed = key && EnumerateKey(key, {.values = include_values, .data = options.data, .subkeys = include_subkeys}, out_info, value_callback, subkey_callback, max_data_size, scratch, native);
    if (relative && options.keep_open && out_info && out_info->info.subkey_count)
    {
        *options.keep_open = key.Take();
    }
    return listed;
}

bool QueryValue(const RegistryNode& node, const std::wstring& value_name, RegistryValue* out, bool* missing)
{
    LiveKey key(node, KEY_QUERY_VALUE);
    return key && registry_backend::QueryValue(key, value_name, out, missing);
}

bool QueryKeyDetails(const RegistryNode& node, KeyDetails* details, bool open_link, std::wstring* link_target)
{
    LiveKey key(node, kKeyReadAccess, open_link);
    const bool read = key && registry_backend::QueryKeyDetails(key, details) == ERROR_SUCCESS;
    // a name query needs no value access
    const LiveKey named = key ? LiveKey() : LiveKey(node, MAXIMUM_ALLOWED, open_link);
    if (KernelHandle(node) && (key || named))
    {
        const LiveKey& source = key ? key : named;
        details->native = util::QueryNativeKeyInfo(source.get());
        if (link_target && details->native.key_flags)
        {
            details->link_status = (*details->native.key_flags & util::kKeyFlagLink) ? LinkStatus::kLink : LinkStatus::kNone;
            if (details->link_status == LinkStatus::kLink)
            {
                ReadLinkTarget(source, link_target);
            }
        }
    }
    return read;
}

LONG CreateKey(const RegistryNode& node, const std::wstring& name, const KeyCreateOptions& options, bool* created_volatile)
{
    LiveKey parent(node, KEY_WRITE);
    if (!parent)
    {
        return parent.error();
    }
    win32ui::UniqueHKey created;
    DWORD disposition = 0;
    DWORD flags = options.is_volatile ? REG_OPTION_VOLATILE : REG_OPTION_NON_VOLATILE;
    LONG result = util::CreateRegistryKey(parent.get(), name, KEY_READ | KEY_WRITE | ViewOf(node), flags, &created, &disposition, options.class_name);
    if (result == ERROR_CHILD_MUST_BE_VOLATILE && !options.exact)
    {
        flags = REG_OPTION_VOLATILE;
        result = util::CreateRegistryKey(parent.get(), name, KEY_READ | KEY_WRITE | ViewOf(node), flags, &created, &disposition, options.class_name);
    }
    if (created_volatile)
    {
        *created_volatile = flags == REG_OPTION_VOLATILE;
    }
    return result == ERROR_SUCCESS && disposition != REG_CREATED_NEW_KEY ? ERROR_ALREADY_EXISTS : result;
}

LONG CreateRegistryLink(const RegistryNode& node, const std::wstring& name, const std::wstring& nt_target, const KeyCreateOptions& options)
{
    LiveKey parent(node, KEY_WRITE);
    if (!parent)
    {
        return parent.error();
    }
    win32ui::UniqueHKey created;
    DWORD disposition = 0;
    const DWORD flags = (options.is_volatile ? REG_OPTION_VOLATILE : REG_OPTION_NON_VOLATILE) | REG_OPTION_CREATE_LINK;
    LONG result = util::CreateRegistryKey(parent.get(), name, KEY_SET_VALUE | KEY_CREATE_LINK | DELETE | ViewOf(node), flags, &created, &disposition, options.class_name);
    if (result == ERROR_CHILD_MUST_BE_VOLATILE && !options.exact)
    {
        result = util::CreateRegistryKey(parent.get(), name, KEY_SET_VALUE | KEY_CREATE_LINK | DELETE | ViewOf(node), flags | REG_OPTION_VOLATILE, &created, &disposition, options.class_name);
    }
    if (result != ERROR_SUCCESS)
    {
        return result;
    }
    if (disposition != REG_CREATED_NEW_KEY)
    {
        return ERROR_ALREADY_EXISTS;
    }
    result = RegSetValueExW(created.get(), L"SymbolicLinkValue", 0, REG_LINK, reinterpret_cast<const BYTE*>(nt_target.c_str()), static_cast<DWORD>(nt_target.size() * sizeof(wchar_t)));
    if (result != ERROR_SUCCESS)
    {
        util::DeleteNativeRegistryKey(created.get());
    }
    return result;
}

bool ReadKeySecurity(const RegistryNode& node, SECURITY_INFORMATION* parts, std::vector<BYTE>* descriptor, LONG* error)
{
    descriptor->clear();
    const LiveKey key = OpenSecurity(node, READ_CONTROL, parts);
    if (!key && error)
    {
        *error = key.error();
    }
    return key && ReadSecurity(key, parts, descriptor, error);
}

bool WriteKeySecurity(const RegistryNode& node, SECURITY_INFORMATION parts, const std::vector<BYTE>& descriptor, const FILETIME* last_write)
{
    // security writes change the key timestamp, a time this handle cannot set must fail before a restored dacl blocks the rollback
    const bool timed = last_write && KernelHandle(node);
    const SECURITY_INFORMATION requested = parts;
    const LiveKey key = OpenSecurity(node, WRITE_DAC | WRITE_OWNER | (timed ? KEY_SET_VALUE : 0), &parts);
    // reads can omit an inaccessible sacl, writes must fail
    if (!key || parts != requested || (!descriptor.empty() && !WriteSecurity(key, parts, descriptor)))
    {
        return false;
    }
    return !timed || util::SetKeyLastWriteTime(key.get(), *last_write) == ERROR_SUCCESS;
}

LONG DeleteKey(const RegistryNode& node, bool* removed_any)
{
    RegistryNode parent_node;
    std::wstring leaf;
    if (!SplitNode(node, &parent_node, &leaf))
    {
        return ERROR_INVALID_PARAMETER;
    }
    win32ui::UniqueHKey target;
    {
        const LiveKey parent(parent_node, KEY_ENUMERATE_SUB_KEYS);
        if (!parent)
        {
            return parent.error();
        }
        const REGSAM access = DELETE | KEY_ENUMERATE_SUB_KEYS | KEY_QUERY_VALUE | ViewOf(node);
        const LONG status = util::OpenRegistryPath(parent.get(), leaf, access, true, &target);
        if (status != ERROR_SUCCESS)
        {
            return status;
        }
    }
    return util::DeleteRegistryTree(target.get(), ViewOf(node), removed_any);
}

LONG RenameKey(const RegistryNode& node, const std::wstring& new_name)
{
    RegistryNode parent_node;
    std::wstring old_name;
    if (!SplitNode(node, &parent_node, &old_name))
    {
        return ERROR_INVALID_PARAMETER;
    }
    LiveKey parent(parent_node, KEY_WRITE);
    return parent ? util::RenameRegistryKey(parent.get(), old_name, new_name, ViewOf(node)) : parent.error();
}

LONG DeleteValue(const RegistryNode& node, const std::wstring& value_name)
{
    LiveKey key(node, KEY_SET_VALUE);
    return key ? key.DeleteValue(value_name) : key.error();
}

namespace
{

LONG WriteValue(const LiveKey& key, const RegistryNode& node, const std::wstring& value_name, DWORD type, const std::vector<BYTE>& data)
{
    const BYTE* bytes = data.empty() ? nullptr : data.data();
    const DWORD size = static_cast<DWORD>(data.size());
    // a trailing null outside the buffer can extend an unterminated string through win32
    if (KernelHandle(node) && (type == REG_SZ || type == REG_EXPAND_SZ || type == REG_MULTI_SZ))
    {
        return util::SetValueCounted(key.get(), value_name, type, bytes, size);
    }
    return key.SetValue(value_name, type, bytes, size);
}

} // namespace

LONG SetValue(const RegistryNode& node, const std::wstring& value_name, DWORD type, const std::vector<BYTE>& data)
{
    const LiveKey key(node, KEY_SET_VALUE);
    return key ? WriteValue(key, node, value_name, type, data) : key.error();
}

LONG SetValues(const RegistryNode& node, const std::vector<RegistryValue>& values)
{
    const LiveKey key(node, KEY_SET_VALUE);
    if (!key)
    {
        return key.error();
    }
    for (const RegistryValue& value : values)
    {
        const LONG status = WriteValue(key, node, value.name, value.type, value.data);
        if (status != ERROR_SUCCESS)
        {
            return status;
        }
    }
    return ERROR_SUCCESS;
}

LONG RenameValue(const RegistryNode& node, const std::wstring& old_name, const std::wstring& new_name, bool* both_names_left)
{
    LiveKey key(node, KEY_QUERY_VALUE | KEY_SET_VALUE);
    return key ? registry_backend::RenameValue(key, old_name, new_name, both_names_left) : key.error();
}

} // namespace regkit::registry_backend::live
