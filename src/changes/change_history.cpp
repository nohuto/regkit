// Copyright (C) 2026 nohuto
// SPDX-License-Identifier: AGPL-3.0-or-later

#include "changes/change_history.h"

#include "records/escaped_fields.h"
#include "registry/registry_path.h"
#include "registry/registry_store.h"
#include "win32/file_text.h"

#include <win32ui/list_view/sort.h>
#include <win32ui/system/date_time.h>
#include <win32ui/system/file_io.h>
#include <win32ui/system/strings.h>

#include <algorithm>
#include <span>
#include <unordered_map>
#include <unordered_set>
#include <utility>

namespace regkit
{

void HistoryEntry::SetKey(const RegistryNode& node)
{
    key_path = registry_path::Build(node);
    if (key_path.find(registry_path::kNullSymbol) != std::wstring::npos)
    {
        raw_subkey = node.subkey;
    }
}

namespace changes
{
namespace
{

int CompareEntry(const HistoryEntry& left, const HistoryEntry& right, int column)
{
    switch (column)
    {
    case 1:
        return win32ui::CompareListText(left.action, right.action);
    case 2:
        return win32ui::CompareListText(left.old_data, right.old_data);
    case 3:
        return win32ui::CompareListText(left.new_data, right.new_data);
    default:
        return left.timestamp < right.timestamp ? -1 : (left.timestamp > right.timestamp ? 1 : 0);
    }
}

void Trim(std::vector<HistoryEntry>* entries, size_t maximum)
{
    if (!entries)
    {
        return;
    }
    if (maximum == 0)
    {
        entries->clear();
        return;
    }
    if (entries->size() <= maximum)
    {
        return;
    }
    const size_t excess = entries->size() - maximum;
    std::vector<uint64_t> stamps;
    stamps.reserve(entries->size());
    for (const HistoryEntry& entry : *entries)
    {
        stamps.push_back(entry.timestamp);
    }
    std::nth_element(stamps.begin(), stamps.begin() + static_cast<std::ptrdiff_t>(excess - 1), stamps.end());
    const uint64_t cutoff = stamps[excess - 1];
    size_t at_cutoff = excess - static_cast<size_t>(std::count_if(stamps.begin(), stamps.end(), [cutoff](uint64_t stamp) { return stamp < cutoff; }));
    std::erase_if(*entries, [&](const HistoryEntry& entry) {
        if (entry.timestamp == cutoff && at_cutoff > 0)
        {
            --at_cutoff;
            return true;
        }
        return entry.timestamp < cutoff;
    });
}

void DecodeRevert(const std::vector<std::wstring>& fields, HistoryEntry* entry)
{
    uint64_t kind = 0;
    uint64_t type = 0;
    RegistryValue value;
    if (!entry ||
        !record_fields::ParseUnsigned(fields[7], static_cast<uint64_t>(HistoryEntry::RevertKind::kDeleteValue), &kind) ||
        !record_fields::ParseUnsigned(fields[9], MAXDWORD, &type) || !win32ui::ParseHexBytes(fields[10], &value.data))
    {
        return;
    }
    value.name = fields[8];
    value.type = static_cast<DWORD>(type);
    entry->revert_kind = static_cast<HistoryEntry::RevertKind>(kind);
    entry->revert_value = std::move(value);
}

std::wstring SerializeHistory(std::span<const HistoryEntry> entries)
{
    std::wstring lines;
    for (const HistoryEntry& entry : entries)
    {
        record_fields::AppendRecord(&lines, {std::to_wstring(entry.timestamp), entry.time_text, entry.action, entry.old_data, entry.new_data, entry.key_path, entry.value_name, std::to_wstring(static_cast<int>(entry.revert_kind)), entry.revert_value.name, std::to_wstring(entry.revert_value.type), win32ui::HexBytes(entry.revert_value.data), entry.backup_mode ? L"1" : L"0", std::to_wstring(entry.source_kind), entry.source_name, std::to_wstring(entry.source_view)});
    }
    return lines;
}

bool ChangesTarget(const HistoryEntry& entry, const HistoryEntry& other)
{
    const std::wstring_view action = other.action;
    const auto below = [&](std::wstring_view key) {
        return registry_path::HasComponentPrefix(entry.key_path, key);
    };
    if (!other.raw_subkey.empty() && !entry.raw_subkey.empty())
    {
        const auto raw = action == L"Rename key" ? registry_path::Parent(other.raw_subkey) : other.raw_subkey;
        if (!raw.empty() && !registry_path::HasComponentPrefix(entry.raw_subkey, raw))
        {
            return false;
        }
    }
    if (action.starts_with(L"Rename key"))
    {
        // tree renames record the renamed key, list renames record its parent
        const auto parent = action == L"Rename key" ? registry_path::Parent(other.key_path) : other.key_path;
        return below(registry_path::JoinSubkey(parent, other.old_data)) || below(registry_path::JoinSubkey(parent, other.new_data));
    }
    if (!below(other.key_path))
    {
        return false;
    }
    if (action.starts_with(L"Delete key "))
    {
        return win32ui::EqualsInsensitive(registry_path::LeafView(other.key_path), other.old_data) ||
               below(registry_path::JoinSubkey(other.key_path, other.old_data));
    }
    for (std::wstring_view prefix : {L"Create key ", L"Create volatile key ", L"Create symbolic link "})
    {
        if (action.starts_with(prefix))
        {
            return below(registry_path::JoinSubkey(other.key_path, action.substr(prefix.size())));
        }
    }
    if (action.starts_with(L"Restore key from hive file ") || action == L"Unload hive")
    {
        return true;
    }
    if (other.key_path.size() != entry.key_path.size())
    {
        return false;
    }
    const bool same_value = win32ui::EqualsInsensitive(other.value_name, entry.value_name);
    if (action.starts_with(L"Rename value "))
    {
        if (other.revert_value.name.empty())
        {
            return same_value || win32ui::EqualsInsensitive(other.old_data, registry_path::DisplayName(entry.value_name));
        }
        return same_value || win32ui::EqualsInsensitive(other.revert_value.name, entry.value_name);
    }
    return same_value && (other.revert_kind == HistoryEntry::RevertKind::kDeleteValue || action.starts_with(L"Create value ") ||
                          action.starts_with(L"Delete value ") || (action.starts_with(L"Revert: ") && (other.old_data.empty() || other.new_data.empty())));
}

}

uint64_t NextChangeTimestamp()
{
    FILETIME now = {};
    GetSystemTimeAsFileTime(&now);
    // changes within one clock tick need distinct timestamps for replay
    static uint64_t last = 0;
    last = std::max<uint64_t>(win32ui::FileTimeTicks(now), last + 1);
    return last;
}

std::vector<HistoryEntry> ChangeHistory::Append(std::vector<HistoryEntry> entries, size_t maximum)
{
    for (HistoryEntry& entry : entries)
    {
        if (!entry.timestamp)
        {
            entry.timestamp = NextChangeTimestamp();
        }
        if (entry.time_text.empty())
        {
            SYSTEMTIME local = {};
            GetLocalTime(&local);
            entry.time_text = win32ui::FormatDateTime(local);
        }
    }
    entries_.insert(entries_.end(), entries.begin(), entries.end());
    Trim(&entries_, maximum);
    return entries;
}

void ChangeHistory::Replace(std::vector<HistoryEntry> entries, size_t maximum)
{
    Trim(&entries, maximum);
    RestoreIdentities(entries);
    entries_ = std::move(entries);
}

void ChangeHistory::RestoreIdentities(std::vector<HistoryEntry>& entries) const
{
    // only matching live rows can supply identities absent from the shared file
    std::unordered_map<uint64_t, const HistoryEntry*> live;
    for (const auto& entry : entries_)
    {
        if (!entry.source_instance.empty() || !entry.raw_subkey.empty())
        {
            live.emplace(entry.timestamp, &entry);
        }
    }
    for (auto& entry : entries)
    {
        const auto found = live.find(entry.timestamp);
        if (found != live.end() && SerializeHistory({found->second, 1}) == SerializeHistory({&entry, 1}))
        {
            entry.source_instance = found->second->source_instance;
            entry.raw_subkey = found->second->raw_subkey;
        }
    }
}

bool ChangeHistory::CanRevert(const HistoryEntry& entry, std::vector<HistoryEntry>* shared) const
{
    const auto selected = SerializeHistory({&entry, 1});
    const auto unchanged = [&](const std::vector<HistoryEntry>& rows, bool append_order) {
        bool found = false;
        for (const auto& row : rows)
        {
            if (row.timestamp == entry.timestamp && SerializeHistory({&row, 1}) == selected)
            {
                found = true;
                continue;
            }
            // only the shared file preserves append order across processes
            if ((row.timestamp >= entry.timestamp || (append_order && found)) && ChangesTarget(entry, row))
            {
                return false;
            }
        }
        return found;
    };
    if (shared && !entry.raw_subkey.empty())
    {
        RestoreIdentities(*shared);
    }
    return unchanged(entries_, false) && (!shared || unchanged(*shared, true));
}

void ChangeHistory::Sort(int column, bool ascending, const win32ui::SortKeys& earlier)
{
    std::stable_sort(entries_.begin(), entries_.end(), [&](const HistoryEntry& left, const HistoryEntry& right) {
        return win32ui::CompareSorted(column, ascending, earlier, [&](int key) { return CompareEntry(left, right, key); }) < 0;
    });
}

const std::vector<HistoryEntry>& ChangeHistory::entries() const noexcept
{
    return entries_;
}

std::vector<HistoryEntry>& ChangeHistory::entries() noexcept
{
    return entries_;
}

std::vector<HistoryEntry> ParseHistory(std::wstring_view content, std::wstring* error)
{
    std::vector<HistoryEntry> entries;
    size_t line_number = 0;
    for (const std::wstring_view line : win32ui::LineViews(content))
    {
        ++line_number;
        if (line.empty())
        {
            continue;
        }
        auto fields = record_fields::DecodeRecord(line, 15);
        HistoryEntry entry;
        if (fields.size() != 15 || !record_fields::ParseUnsigned(fields[0], UINT64_MAX, &entry.timestamp))
        {
            if (error)
            {
                *error = util::BadLineReason(line_number);
            }
            return {};
        }
        entry.time_text = std::move(fields[1]);
        entry.action = std::move(fields[2]);
        entry.old_data = std::move(fields[3]);
        entry.new_data = std::move(fields[4]);
        entry.key_path = std::move(fields[5]);
        entry.value_name = std::move(fields[6]);
        DecodeRevert(fields, &entry);
        entry.backup_mode = fields[11] == L"1";
        uint64_t kind = 0;
        uint64_t view = 0;
        if (record_fields::ParseUnsigned(fields[12], 3, &kind) && record_fields::ParseUnsigned(fields[14], MAXDWORD, &view))
        {
            entry.source_kind = static_cast<int>(kind);
            entry.source_name = std::move(fields[13]);
            entry.source_view = static_cast<REGSAM>(view);
        }
        entries.push_back(std::move(entry));
    }
    return entries;
}

DWORD UpdateHistoryFile(const std::wstring& path, const std::vector<HistoryEntry>& appended, const std::vector<HistoryEntry>& removed, std::vector<HistoryEntry>* remaining)
{
    std::wstring content;
    const DWORD read = win32ui::ReadTextFile(path.c_str(), &content, util::kMaxHistoryFileBytes);
    if (read != ERROR_SUCCESS && read != ERROR_FILE_NOT_FOUND && read != ERROR_PATH_NOT_FOUND)
    {
        return read;
    }
    std::wstring error;
    auto entries = ParseHistory(content, &error);
    if (!error.empty())
    {
        return ERROR_FILE_CORRUPT;
    }
    entries.insert(entries.end(), appended.begin(), appended.end());
    if (!removed.empty())
    {
        std::unordered_multiset<std::wstring> selected;
        for (const auto& entry : removed)
        {
            selected.insert(SerializeHistory({&entry, 1}));
        }
        std::erase_if(entries, [&](const HistoryEntry& entry) {
            const auto found = selected.find(SerializeHistory({&entry, 1}));
            if (found == selected.end())
            {
                return false;
            }
            selected.erase(found);
            return true;
        });
    }
    if (entries.empty())
    {
        if (!DeleteFileW(path.c_str()))
        {
            const DWORD code = GetLastError();
            if (code != ERROR_FILE_NOT_FOUND && code != ERROR_PATH_NOT_FOUND)
            {
                return code;
            }
        }
    }
    else
    {
        const auto bytes = win32ui::WideToUtf8(SerializeHistory(entries));
        if (!bytes)
        {
            return ERROR_NO_UNICODE_TRANSLATION;
        }
        std::string_view kept(*bytes);
        size_t first = 0;
        while (kept.size() > util::kMaxHistoryFileBytes)
        {
            if (++first == entries.size())
            {
                return ERROR_FILE_TOO_LARGE;
            }
            kept.remove_prefix(kept.find('\n') + 1);
        }
        const DWORD code = win32ui::WriteFileAtomic(path.c_str(), kept);
        if (code != ERROR_SUCCESS)
        {
            return code;
        }
        if (remaining)
        {
            entries.erase(entries.begin(), entries.begin() + static_cast<std::ptrdiff_t>(first));
        }
    }
    if (remaining)
    {
        *remaining = std::move(entries);
    }
    return ERROR_SUCCESS;
}

}
}
