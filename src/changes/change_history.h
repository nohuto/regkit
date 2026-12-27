// Copyright (C) 2026 nohuto
// SPDX-License-Identifier: AGPL-3.0-or-later

#pragma once

#include "changes/key_snapshot.h"
#include "registry/registry_value.h"

#include <win32ui/list_view/sort.h>

#include <cstdint>
#include <memory>
#include <optional>
#include <span>
#include <string>
#include <string_view>
#include <vector>

namespace regkit
{

struct RegistryNode;

struct HistoryEntry
{
    // kNone with a name in revert_value is a renamed value, the file always had it this way
    enum class RevertKind
    {
        kNone,
        kSetValue,
        kDeleteValue,
        kDeleteKey,
        kRestoreKey,
        kRenameKey,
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
    // packed content of a deleted key until its file is written
    std::shared_ptr<const std::string> key_data;

    void SetKey(const RegistryNode& node);
};

namespace changes
{

class ChangeHistory
{
  public:
    std::vector<HistoryEntry> Append(std::vector<HistoryEntry> entries);
    void Replace(std::vector<HistoryEntry> entries);
    void Sort(int column, bool ascending, const win32ui::SortKeys& earlier = {});

    std::vector<HistoryEntry>& entries() noexcept;

  private:
    std::vector<HistoryEntry> entries_;
};

std::vector<HistoryEntry> ParseHistory(std::wstring_view content, std::wstring* error = nullptr);
DWORD UpdateHistoryFile(const std::wstring& path, const std::vector<HistoryEntry>& appended, const std::vector<HistoryEntry>& removed = {}, std::vector<HistoryEntry>* remaining = nullptr);
bool HasDeletedKey(const std::wstring& path, const HistoryEntry& entry);
std::optional<KeySnapshot> LoadDeletedKey(const std::wstring& path, const HistoryEntry& entry);
// deletes the files of deleted keys whose entry is gone, and the oldest ones beyond the size limit
void DropDeletedKeys(const std::wstring& path, std::span<const HistoryEntry> kept);

} // namespace changes
} // namespace regkit
