// Copyright (C) 2026 nohuto
// SPDX-License-Identifier: AGPL-3.0-or-later

#include "changes/key_snapshot.h"

#include "registry/registry_path.h"
#include "registry/registry_store.h"
#include "win32/registry_native.h"

#include <win32ui/handle_owner.h>
#include <win32ui/system/process_token.h>
#include <win32ui/system_api.h>

#include <algorithm>
#include <cstring>
#include <exception>

namespace regkit::changes
{
namespace
{

constexpr SECURITY_INFORMATION kExactSecurity =
    OWNER_SECURITY_INFORMATION | GROUP_SECURITY_INFORMATION | DACL_SECURITY_INFORMATION | LABEL_SECURITY_INFORMATION;

KeySnapshot Capture(const RegistryNode& node, SECURITY_INFORMATION parts, const std::atomic_bool* cancel, int attempt = 1)
{
    const auto cancelled = [cancel] { return cancel && cancel->load(); };
    if (cancelled())
    {
        return {.complete = false};
    }
    // several writes can share one timestamp
    win32ui::UniqueHandle changed;
    win32ui::UniqueHKey watch;
    if (util::IsLocalRoot(node.root) && util::OpenRegistryPath(node.root, node.subkey, KEY_NOTIFY | ViewOf(node), true, &watch) == ERROR_SUCCESS)
    {
        changed.reset(CreateEventW(nullptr, TRUE, FALSE, nullptr));
        if (changed && RegNotifyChangeKeyValue(watch.get(), TRUE, REG_NOTIFY_CHANGE_LAST_SET | REG_NOTIFY_CHANGE_NAME | REG_NOTIFY_CHANGE_SECURITY, changed.get(), TRUE) != ERROR_SUCCESS)
        {
            changed.reset();
        }
    }
    KeySnapshot snapshot;
    snapshot.name = registry_path::Leaf(node.subkey);
    snapshot.user_class = parts && node.root == HKEY_CLASSES_ROOT && watch && registry_path::ClassesSource(util::QueryKeyName(watch.get())) == ClassSource::kUser;
    snapshot.security_parts = parts;
    if (parts && !RegistryStore::ReadKeySecurity(node, &snapshot.security_parts, &snapshot.security) && !RegistryStore::IsVirtualRoot(node.root))
    {
        snapshot.complete = false;
    }
    RegistryStore::KeyEnumResult result;
    result.want_options = true;
    if (!node.subkey.empty())
    {
        result.link_target = &snapshot.link_target;
    }
    bool reserved = false;
    std::vector<std::wstring> children;
    snapshot.complete = RegistryStore::EnumKeyStreaming(
                            node,
                            {.values = true, .data = true, .subkeys = true, .open_link = true},
                            &result,
                            [&](const ValueInfo& info, const BYTE* data, DWORD size) {
                                if (!reserved)
                                {
                                    if (result.info_valid)
                                    {
                                        snapshot.values.reserve(result.info.value_count);
                                    }
                                    reserved = true;
                                }
                                RegistryValue value;
                                value.name = info.name;
                                value.type = info.type;
                                if (data && size > 0)
                                {
                                    value.data.assign(data, data + size);
                                }
                                snapshot.values.push_back(std::move(value));
                                return !cancelled();
                            },
                            [&](const std::wstring& name) {
                                children.push_back(name);
                                return !cancelled();
                            }
                        ) &&
                        result.error == ERROR_SUCCESS && snapshot.complete;

    if (result.link_status != LinkStatus::kNone && !node.subkey.empty() && RegistryStore::IsOfflineRoot(node.root))
    {
        return {.complete = false};
    }
    snapshot.options = std::move(result.options);
    if (parts)
    {
        snapshot.last_write = result.info.last_write;
    }
    snapshot.children.reserve(children.size());
    for (const std::wstring& name : children)
    {
        if (!snapshot.complete)
        {
            return snapshot;
        }
        snapshot.children.push_back(Capture(registry_path::ChildNode(node, name), parts, cancel));
        snapshot.complete = snapshot.children.back().complete;
    }
    if (snapshot.complete)
    {
        KeyInfo current;
        const bool check_info = snapshot.link_target.empty() && result.info_valid;
        if ((check_info && (!RegistryStore::QueryKeyInfo(node, &current) || CompareFileTime(&current.last_write, &result.info.last_write) != 0)) ||
            (changed && WaitForSingleObject(changed.get(), 0) == WAIT_OBJECT_0))
        {
            return attempt < 3 ? Capture(node, parts, cancel, attempt + 1) : KeySnapshot{.complete = false};
        }
        snapshot.complete = !check_info || (result.info.subkey_count == children.size() && result.info.value_count == snapshot.values.size());
    }
    return snapshot;
}

bool WriteAttributes(const RegistryNode& node, const KeySnapshot& snapshot, SECURITY_INFORMATION* dropped)
{
    // a restrictive dacl could block remaining writes
    const bool timed = snapshot.last_write.dwLowDateTime || snapshot.last_write.dwHighDateTime;
    const SECURITY_INFORMATION parts = snapshot.security_parts & ~(dropped ? *dropped : 0);
    if ((snapshot.security.empty() && !timed) || RegistryStore::WriteKeySecurity(node, parts, snapshot.security, timed ? &snapshot.last_write : nullptr))
    {
        return true;
    }
    if (!dropped)
    {
        return false;
    }
    // a restored dacl could block rollback
    const SECURITY_INFORMATION named = *dropped;
    for (const SECURITY_INFORMATION part : {OWNER_SECURITY_INFORMATION, GROUP_SECURITY_INFORMATION, LABEL_SECURITY_INFORMATION, SACL_SECURITY_INFORMATION})
    {
        if ((parts & part) && !RegistryStore::WriteKeySecurity(node, part, snapshot.security))
        {
            *dropped |= part;
        }
    }
    return *dropped != named;
}

RegistryNode SourceNode(RegistryNode node, const KeySnapshot& snapshot)
{
    if (snapshot.user_class && node.root == HKEY_CLASSES_ROOT)
    {
        node.root = HKEY_CURRENT_USER;
        node.root_name.clear();
        node.subkey = registry_path::JoinSubkey(L"Software\\Classes", node.subkey);
    }
    return node;
}

LONG Restore(const RegistryNode& parent, const KeySnapshot& snapshot, bool* created, SECURITY_INFORMATION* dropped, bool paste)
{
    if (snapshot.name.empty())
    {
        return ERROR_INVALID_PARAMETER;
    }
    KeyCreateOptions options = snapshot.options;
    options.exact = !paste;
    const bool link = !snapshot.link_target.empty();
    const RegistryNode place = SourceNode(parent, snapshot);
    LONG status = link ? RegistryStore::CreateKeyLink(place, snapshot.name, snapshot.link_target, options) : RegistryStore::CreateKey(place, snapshot.name, options);
    if (status != ERROR_SUCCESS)
    {
        return status;
    }
    if (created)
    {
        *created = true;
    }
    const RegistryNode node = registry_path::ChildNode(place, snapshot.name);
    if (!link)
    {
        status = RegistryStore::SetValues(node, snapshot.values);
        if (status != ERROR_SUCCESS)
        {
            return status;
        }
        const RegistryNode merged = registry_path::ChildNode(parent, snapshot.name);
        for (const KeySnapshot& child : snapshot.children)
        {
            status = Restore(merged, child, nullptr, dropped, paste);
            if (status != ERROR_SUCCESS)
            {
                return status;
            }
        }
    }
    return WriteAttributes(node, snapshot, dropped) ? ERROR_SUCCESS : ERROR_GEN_FAILURE;
}

bool CanPasteIntoRegFile(const KeySnapshot& snapshot)
{
    constexpr std::wstring_view kInvalid(L"\0\r\n", 3);
    return snapshot.name.find_first_of(kInvalid) == std::wstring::npos &&
           std::ranges::none_of(snapshot.values, [](const RegistryValue& value) { return value.name.find(L'\0') != std::wstring::npos; }) &&
           std::ranges::all_of(snapshot.children, CanPasteIntoRegFile);
}

bool ListChildren(const RegistryNode& node, std::vector<std::wstring>* children, bool* is_volatile)
{
    RegistryStore::KeyEnumResult result;
    result.want_options = is_volatile != nullptr;
    const bool enumerated = RegistryStore::EnumKeyStreaming(
        node,
        {.subkeys = true, .ordered = false, .open_link = true},
        &result,
        {},
        [children](const std::wstring& name) {
            children->push_back(name);
            return true;
        }
    );
    if (is_volatile)
    {
        *is_volatile = result.options.is_volatile;
    }
    // a subkey deleted during the enumeration ends it early without an error
    return enumerated && result.error == ERROR_SUCCESS && (!result.info_valid || result.info.subkey_count == children->size());
}

// children of a volatile key are volatile too and ride in its snapshot
bool CollectVolatile(const RegistryNode& parent, const RegistryNode& node, std::vector<std::pair<RegistryNode, KeySnapshot>>* keys)
{
    std::vector<std::wstring> children;
    bool is_volatile = false;
    if (!ListChildren(node, &children, &is_volatile))
    {
        return false;
    }
    if (is_volatile)
    {
        keys->emplace_back(parent, CaptureKey(node));
        return keys->back().second.complete;
    }
    return std::all_of(children.begin(), children.end(), [&](const std::wstring& name) { return CollectVolatile(node, registry_path::ChildNode(node, name), keys); });
}

constexpr std::string_view kPackedKeyHeader = "RegKit key 1\n";
constexpr int kMaxKeyDepth = 512;
constexpr size_t kPackedKeyNumbers = 6;

template <typename T>
void Put(std::string* out, const T& items)
{
    const auto size = static_cast<DWORD>(items.size() * sizeof(typename T::value_type));
    out->append(reinterpret_cast<const char*>(&size), sizeof(size));
    out->append(reinterpret_cast<const char*>(items.data()), size);
}

template <typename T>
bool Get(std::string_view* in, T* items)
{
    DWORD size = 0;
    if (in->size() < sizeof(size))
    {
        return false;
    }
    std::memcpy(&size, in->data(), sizeof(size));
    in->remove_prefix(sizeof(size));
    if (size > in->size() || size % sizeof(typename T::value_type))
    {
        return false;
    }
    items->resize(size / sizeof(typename T::value_type));
    std::memcpy(items->data(), in->data(), size);
    in->remove_prefix(size);
    return true;
}

void Pack(const KeySnapshot& key, std::string* out)
{
    Put(out, key.name);
    Put(out, key.options.class_name);
    Put(out, key.link_target);
    Put(out, key.security);
    std::vector<DWORD> numbers = {key.options.is_volatile, key.user_class, key.security_parts, key.last_write.dwLowDateTime, key.last_write.dwHighDateTime, static_cast<DWORD>(key.children.size())};
    for (const RegistryValue& value : key.values)
    {
        numbers.push_back(value.type);
    }
    Put(out, numbers);
    for (const RegistryValue& value : key.values)
    {
        Put(out, value.name);
        Put(out, value.data);
    }
    for (const KeySnapshot& child : key.children)
    {
        if (out->size() > kMaxPackedKeyBytes)
        {
            return;
        }
        Pack(child, out);
    }
}

bool ValidSecurity(const std::vector<BYTE>& security)
{
    using ValidRelativeSecurityDescriptorFn = BOOLEAN(NTAPI*)(PSECURITY_DESCRIPTOR, ULONG, SECURITY_INFORMATION);
    static const auto valid = win32ui::ImportProc<ValidRelativeSecurityDescriptorFn>(L"ntdll.dll", "RtlValidRelativeSecurityDescriptor");
    return security.empty() || (valid && valid(const_cast<BYTE*>(security.data()), static_cast<ULONG>(security.size()), 0));
}

bool Unpack(std::string_view* in, KeySnapshot* key, int depth)
{
    std::vector<DWORD> numbers;
    if (depth > kMaxKeyDepth || !Get(in, &key->name) || !Get(in, &key->options.class_name) || !Get(in, &key->link_target) || !Get(in, &key->security) || !Get(in, &numbers) ||
        key->name.empty() || key->name.find(L'\\') != std::wstring::npos || numbers.size() < kPackedKeyNumbers || !ValidSecurity(key->security))
    {
        return false;
    }
    key->options.is_volatile = numbers[0] != 0;
    key->user_class = numbers[1] != 0;
    key->security_parts = numbers[2];
    key->last_write = {numbers[3], numbers[4]};
    for (size_t i = kPackedKeyNumbers; i < numbers.size(); ++i)
    {
        RegistryValue& value = key->values.emplace_back();
        value.type = numbers[i];
        if (!Get(in, &value.name) || !Get(in, &value.data))
        {
            return false;
        }
    }
    for (DWORD i = 0; i < numbers[5]; ++i)
    {
        if (!Unpack(in, &key->children.emplace_back(), depth + 1))
        {
            return false;
        }
    }
    return true;
}

} // namespace

std::string PackKey(const KeySnapshot& snapshot)
{
    std::string bytes(kPackedKeyHeader);
    Pack(snapshot, &bytes);
    return bytes.size() > kMaxPackedKeyBytes ? std::string() : bytes;
}

std::optional<KeySnapshot> UnpackKey(std::string_view bytes)
{
    KeySnapshot snapshot;
    if (!bytes.starts_with(kPackedKeyHeader))
    {
        return std::nullopt;
    }
    bytes.remove_prefix(kPackedKeyHeader.size());
    return Unpack(&bytes, &snapshot, 1) && bytes.empty() ? std::optional(std::move(snapshot)) : std::nullopt;
}

bool CaptureVolatileKeys(const RegistryNode& node, std::vector<std::pair<RegistryNode, KeySnapshot>>* keys)
{
    std::vector<std::wstring> children;
    return ListChildren(node, &children, nullptr) && std::all_of(children.begin(), children.end(), [&](const std::wstring& name) {
               return CollectVolatile(node, registry_path::ChildNode(node, name), keys);
           });
}

KeySnapshot CaptureKey(const RegistryNode& node, bool exact, const std::atomic_bool* cancel)
{
    const win32ui::PrivilegeScope audit({SE_SECURITY_NAME});
    KeySnapshot snapshot = Capture(node, exact ? kExactSecurity | (audit.held() ? SACL_SECURITY_INFORMATION : 0) : 0, cancel);
    return snapshot.complete ? std::move(snapshot) : KeySnapshot{.complete = false};
}

LONG RestoreKey(const RegistryNode& parent, const KeySnapshot& snapshot, bool* changed, SECURITY_INFORMATION* dropped, bool paste)
{
    if (!snapshot.complete)
    {
        return ERROR_INVALID_DATA;
    }
    if (paste && RegistryStore::IsVirtualRoot(parent.root) && !CanPasteIntoRegFile(snapshot))
    {
        return ERROR_INVALID_NAME;
    }
    const SECURITY_INFORMATION skipped = dropped ? *dropped : 0;
    bool created = false;
    LONG status = ERROR_NOT_ENOUGH_MEMORY;
    try
    {
        const win32ui::PrivilegeScope owner({SE_RESTORE_NAME});
        const win32ui::PrivilegeScope audit({SE_SECURITY_NAME});
        const RegistryNode root = registry_path::ChildNode(SourceNode(parent, snapshot), snapshot.name);
        try
        {
            status = Restore(parent, snapshot, &created, dropped, paste);
        }
        catch (const std::exception&)
        {
        }
        if (status == ERROR_SUCCESS && (!dropped || *dropped == skipped))
        {
            return ERROR_SUCCESS;
        }
        if (created)
        {
            // an earlier sibling may already deny the delete open
            const win32ui::PrivilegeScope backup({SE_BACKUP_NAME});
            const util::RegistryRollback rollback;
            created = RegistryStore::DeleteKey(root) != ERROR_SUCCESS;
        }
    }
    catch (const std::exception&)
    {
    }
    if (created && changed)
    {
        *changed = true;
    }
    // a retry without the named parts needs a clean rollback of a restore that failed on them alone
    if ((status != ERROR_SUCCESS || created) && dropped)
    {
        *dropped = 0;
    }
    return status == ERROR_SUCCESS ? ERROR_ACCESS_DENIED : status;
}

void RestoreMissingKeys(const RegistryNode& node, const KeySnapshot& snapshot, std::vector<std::pair<RegistryNode, KeySnapshot>>* lost)
{
    for (const KeySnapshot& child : snapshot.children)
    {
        const RegistryNode child_node = registry_path::ChildNode(node, child.name);
        if (!RegistryStore::KeyExists(SourceNode(child_node, child)))
        {
            if (RestoreKey(node, child) != ERROR_SUCCESS)
            {
                lost->emplace_back(node, child);
            }
        }
        else if (child.link_target.empty())
        {
            RestoreMissingKeys(child_node, child, lost);
        }
    }
}

} // namespace regkit::changes
