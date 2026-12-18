// Copyright (C) 2026 nohuto
// SPDX-License-Identifier: AGPL-3.0-or-later

#pragma once

#include "registry/registry_value.h"

#include <memory>
#include <shared_mutex>
#include <string>
#include <unordered_map>
#include <vector>

namespace regkit
{

// bound recursion when saving and destroying virtual trees
inline constexpr size_t kMaxVirtualKeyDepth = 512;

struct VirtualRegistryKey
{
    std::wstring name;
    std::unordered_map<std::wstring, RegistryValue> values;
    std::unordered_map<std::wstring, std::unique_ptr<VirtualRegistryKey>> children;
    std::vector<std::wstring> removed_values;
    bool removed = false;
    bool recreated = false;
};

struct VirtualRegistryData
{
    std::wstring root_name;
    std::unique_ptr<VirtualRegistryKey> root;
    mutable std::shared_mutex mutex;
};

}
