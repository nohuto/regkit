// Copyright (C) 2026 nohuto
// SPDX-License-Identifier: AGPL-3.0-or-later

#pragma once

#include <windows.h>

#include <memory>
#include <shared_mutex>
#include <span>
#include <string>
#include <unordered_map>
#include <unordered_set>
#include <vector>

namespace regkit::defaults
{

struct Value
{
    DWORD type = REG_NONE;
    std::wstring data;
    std::vector<BYTE> raw;
    bool alias = false;
};

struct Key
{
    std::unordered_map<std::wstring, Value> values;
};

struct Data
{
    std::unordered_map<std::wstring, Key> values_by_key;
    std::shared_ptr<std::shared_mutex> mutex = std::make_shared<std::shared_mutex>();
};

struct Entry
{
    std::wstring source_path;
    std::wstring key_path;
    bool has_value = false;
    std::wstring value_name;
    DWORD type = REG_NONE;
    std::wstring data;
    std::vector<BYTE> raw;
};

using AliasPath = std::wstring (*)(const std::wstring& path);

void Merge(Data* data, std::span<Entry> entries, AliasPath alias, std::unordered_set<std::wstring>* affected_keys = nullptr);

} // namespace regkit::defaults
