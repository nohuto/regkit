// Copyright (C) 2026 nohuto
// SPDX-License-Identifier: AGPL-3.0-or-later

#pragma once

#include "registry/registry_value.h"

#include <windows.h>

#include <atomic>
#include <memory>
#include <string>
#include <string_view>
#include <unordered_map>
#include <vector>

namespace regkit
{
struct VirtualRegistryData;
}

namespace regkit::regfile
{

using Value = RegistryValue;

inline constexpr size_t kMaxRetained = sizeof(void*) == 8 ? size_t{1024} << 20 : size_t{256} << 20;

struct Key
{
    std::unordered_map<std::wstring, Value> values;
    std::vector<std::wstring> removed_values;
    bool removed = false;
    bool recreated = false;
    bool created_parent = false;
};

struct Operation
{
    enum class Kind
    {
        kKey,
        kRemoveKey,
        kValue,
        kRemoveValue,
    };
    Kind kind = Kind::kKey;
    std::wstring path;
    Value value;
};

struct Document
{
    std::vector<std::wstring> key_order;
    std::unordered_map<std::wstring, Key> keys;
};

class Writer
{
  public:
    Writer();

    void AppendKey(std::wstring_view path);
    void AppendRemovedKey(std::wstring_view path);
    void AppendValue(const Value& value);
    void AppendRemovedValue(std::wstring_view name);
    std::wstring Finish() &&;
    LONG WriteRegistryTree(HANDLE file, HKEY root, const std::wstring& subkey, const std::wstring& display_path, REGSAM view, std::vector<std::wstring>* skipped, bool* write_failed);

  private:
    void AppendKeyHeader(std::wstring_view prefix, std::wstring_view path);

    std::wstring output_;
};

std::wstring LineError(size_t line, std::wstring_view message);
void SkipNullNames(std::wstring_view display_path, std::vector<Value>* values, std::vector<std::wstring>* subkeys, std::vector<std::wstring>* skipped);
LONG ReadRegistryOperations(HKEY root, const std::wstring& subkey, const std::wstring& display_path, REGSAM view, bool recurse, std::vector<Operation>* output, std::vector<std::wstring>* skipped);
bool ParseOperations(std::wstring_view content, std::vector<Operation>* output, const std::atomic_bool* cancel, std::wstring* error);
bool Parse(std::wstring_view content, Document* output, const std::atomic_bool* cancel, std::wstring* error);
bool ReadText(const std::wstring& path, std::wstring* content, std::wstring* error, const std::atomic_bool* cancel = nullptr);
bool Load(const std::wstring& path, Document* output, std::wstring* error, const std::atomic_bool* cancel = nullptr);
std::wstring RenderReg(const std::vector<Operation>& operations, std::vector<std::wstring>* skipped, std::vector<size_t>* omitted);

bool LoadVirtualRoots(const std::wstring& path, std::vector<std::shared_ptr<VirtualRegistryData>>* roots, std::wstring* error, const std::atomic_bool* cancel);

} // namespace regkit::regfile
