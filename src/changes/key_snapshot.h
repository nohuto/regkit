// Copyright (C) 2026 nohuto
// SPDX-License-Identifier: AGPL-3.0-or-later

#pragma once

#include "registry/registry_value.h"

#include <atomic>
#include <string>
#include <utility>
#include <vector>

namespace regkit
{
struct RegistryNode;
}

namespace regkit::changes
{

struct KeySnapshot
{
    std::wstring name;
    std::wstring class_name;
    std::wstring link_target;
    std::vector<BYTE> security;
    SECURITY_INFORMATION security_parts = 0;
    bool is_volatile = false;
    FILETIME last_write = {};
    std::vector<RegistryValue> values;
    std::vector<KeySnapshot> children;
    bool complete = true;
};

KeySnapshot CaptureKey(const RegistryNode& node, bool exact = true, const std::atomic_bool* cancel = nullptr);
// changed turns true when a failed restore leaves its key behind, dropped gains the security parts this token cannot write, which fail the restore
LONG RestoreKey(const RegistryNode& parent, const KeySnapshot& snapshot, bool* changed = nullptr, SECURITY_INFORMATION* dropped = nullptr, bool paste = false);
// lost gets the missing subtrees that couldnt be recreated, partly recreated ones included
void RestoreMissingKeys(const RegistryNode& node, const KeySnapshot& snapshot, std::vector<std::pair<RegistryNode, KeySnapshot>>* lost);
// volatile subtrees below node with the key to recreate each under, hive files never hold them
bool CaptureVolatileKeys(const RegistryNode& node, std::vector<std::pair<RegistryNode, KeySnapshot>>* keys);

}
