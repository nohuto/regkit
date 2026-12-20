// Copyright (C) 2026 nohuto
// SPDX-License-Identifier: AGPL-3.0-or-later

#pragma once

#include "registry/registry_value.h"

#include <win32ui/list_view/sort.h>

#include <cstdint>
#include <optional>
#include <string>
#include <string_view>
#include <vector>

namespace regkit
{

struct RegistryNode;

struct HistoryEntry
{
    enum class RevertKind
    {
        kNone,
        kSetValue,
        kDeleteValue,
    };

    uint64_t timestamp = 0;
    std::wstring time_text;
    std::wstring action;
    std::wstring old_data;
    std::wstring new_data;
    std::wstring key_path;
    std::wstring value_name;
    RevertKind revert_kind = RevertKind::kNone;
    RegistryValue revert_value;
    std::optional<RegistryValue> written_value;
    bool value_deleted = false;
    bool backup_mode = false;
    int source_kind = -1;
    std::wstring source_name;
    REGSAM source_view = 0;
    std::wstring source_instance;
    std::wstring raw_subkey;

    void SetKey(const RegistryNode& node);
};

namespace changes
{

class ChangeHistory
{
  public:
    std::vector<HistoryEntry> Append(std::vector<HistoryEntry> entries, size_t maximum);
    void Replace(std::vector<HistoryEntry> entries, size_t maximum);
    void Sort(int column, bool ascending, const win32ui::SortKeys& earlier = {});

    const std::vector<HistoryEntry>& entries() const noexcept;
    std::vector<HistoryEntry>& entries() noexcept;

  private:
    std::vector<HistoryEntry> entries_;
};

std::vector<HistoryEntry> ParseHistory(std::wstring_view content, std::wstring* error = nullptr);
DWORD UpdateHistoryFile(const std::wstring& path, const std::vector<HistoryEntry>& appended, const std::vector<HistoryEntry>& removed = {}, std::vector<HistoryEntry>* remaining = nullptr);

} // namespace changes
} // namespace regkit
