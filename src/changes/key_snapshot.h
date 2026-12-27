// Copyright (C) 2026 nohuto
// SPDX-License-Identifier: AGPL-3.0-or-later

#pragma once

#include "registry/registry_store.h"
#include "registry/registry_value.h"

#include <atomic>
#include <optional>
#include <string>
#include <string_view>
#include <utility>
#include <vector>

namespace regkit::changes
{

struct KeySnapshot
{
    std::wstring name;
    KeyCreateOptions options;
    std::wstring link_target;
    std::vector<BYTE> security;
    SECURITY_INFORMATION security_parts = 0;
    FILETIME last_write = {};
    std::vector<RegistryValue> values;
    std::vector<KeySnapshot> children;
    // windows creates every key below hkcr in the machine classes
    bool user_class = false;
    bool complete = true;
};

KeySnapshot CaptureKey(const RegistryNode& node, bool exact = true, const std::atomic_bool* cancel = nullptr);
// changed is set when a failed restore leaves its key behind, dropped gains the parts this token cant write, they fail the restore
LONG RestoreKey(const RegistryNode& parent, const KeySnapshot& snapshot, bool* changed = nullptr, SECURITY_INFORMATION* dropped = nullptr, bool paste = false);
// lost also gets subtrees that were only partly recreated
void RestoreMissingKeys(const RegistryNode& node, const KeySnapshot& snapshot, std::vector<std::pair<RegistryNode, KeySnapshot>>* lost);
// hive files never hold volatile keys, first is the key to recreate each one under
bool CaptureVolatileKeys(const RegistryNode& node, std::vector<std::pair<RegistryNode, KeySnapshot>>* keys);

inline constexpr size_t kMaxPackedKeyBytes = 64u * 1024u * 1024u;
// empty beyond the limit
std::string PackKey(const KeySnapshot& snapshot);
std::optional<KeySnapshot> UnpackKey(std::string_view bytes);

} // namespace regkit::changes
