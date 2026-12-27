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
#include <win32ui/system/paths.h>
#include <win32ui/system/strings.h>

#include <algorithm>
#include <map>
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

void DecodeRevert(const std::vector<std::wstring>& fields, HistoryEntry* entry)
{
    uint64_t kind = 0;
    uint64_t type = 0;
    RegistryValue value;
    if (
        !record_fields::ParseUnsigned(fields[7], static_cast<uint64_t>(HistoryEntry::RevertKind::kRenameKey), &kind) ||
        !record_fields::ParseUnsigned(fields[9], MAXDWORD, &type) || !win32ui::ParseHexBytes(fields[10], &value.data)
    )
    {
        return;
    }
    const auto revert = static_cast<HistoryEntry::RevertKind>(kind);
    // the fifteen field format repeats the value name, its suffix records the expected data
    std::wstring_view written = fields[8];
    if ((revert == HistoryEntry::RevertKind::kSetValue || revert == HistoryEntry::RevertKind::kDeleteValue) && written.starts_with(entry->value_name + L'\t'))
    {
        written.remove_prefix(entry->value_name.size() + 1);
        if (written == L"-" && revert == HistoryEntry::RevertKind::kSetValue)
        {
            entry->value_deleted = true;
        }
        else
        {
            const size_t split = written.find(L':');
            uint64_t written_type = 0;
            RegistryValue expected;
            if (split == std::wstring_view::npos || !record_fields::ParseUnsigned(written.substr(0, split), MAXDWORD, &written_type) ||
                !win32ui::ParseHexBytes(written.substr(split + 1), &expected.data))
            {
                return;
            }
            expected.name = entry->value_name;
            expected.type = static_cast<DWORD>(written_type);
            entry->written_value = std::move(expected);
        }
        value.name = entry->value_name;
    }
    else
    {
        value.name = fields[8];
    }
    const auto key_name = [](std::wstring_view name) { return !name.empty() && name.find(L'\\') == std::wstring_view::npos; };
    if (revert >= HistoryEntry::RevertKind::kDeleteKey && (!key_name(value.name) || (revert == HistoryEntry::RevertKind::kRenameKey && !key_name(entry->new_data))))
    {
        return;
    }
    value.type = static_cast<DWORD>(type);
    entry->revert_kind = revert;
    entry->revert_value = std::move(value);
}

std::wstring SerializeHistory(std::span<const HistoryEntry> entries)
{
    std::wstring lines;
    for (const HistoryEntry& entry : entries)
    {
        std::wstring name;
        if (entry.written_value || entry.value_deleted)
        {
            name = entry.value_name + L'\t';
            const auto& written = entry.written_value;
            name += written ? std::to_wstring(written->type) + L":" + win32ui::HexBytes(written->data) : L"-";
        }
        else
        {
            name = entry.revert_value.name;
        }
        record_fields::AppendRecord(&lines, {std::to_wstring(entry.timestamp), entry.time_text, entry.action, entry.old_data, entry.new_data, entry.key_path, entry.value_name, std::to_wstring(static_cast<int>(entry.revert_kind)), name, std::to_wstring(entry.revert_value.type), win32ui::HexBytes(entry.revert_value.data), entry.backup_mode ? L"1" : L"0", std::to_wstring(entry.source_kind), entry.source_name, std::to_wstring(entry.source_view)});
    }
    return lines;
}

std::wstring DeletedKeyPath(const std::wstring& path, std::wstring_view timestamp)
{
    return win32ui::ExtendedPath(path.substr(0, path.rfind(L'.')).append(L"_").append(timestamp).append(L".key").c_str());
}

} // namespace

std::vector<HistoryEntry> ChangeHistory::Append(std::vector<HistoryEntry> entries)
{
    for (HistoryEntry& entry : entries)
    {
        if (!entry.timestamp)
        {
            FILETIME now = {};
            GetSystemTimeAsFileTime(&now);
            static uint64_t last = 0;
            last = std::max<uint64_t>(win32ui::FileTimeTicks(now), last + 1);
            entry.timestamp = last;
        }
        if (entry.time_text.empty())
        {
            SYSTEMTIME local = {};
            GetLocalTime(&local);
            entry.time_text = win32ui::FormatDateTime(local);
        }
    }
    entries_.insert(entries_.end(), entries.begin(), entries.end());
    return entries;
}

void ChangeHistory::Replace(std::vector<HistoryEntry> entries)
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
            entry.key_data = found->second->key_data;
        }
    }
    entries_ = std::move(entries);
}

void ChangeHistory::Sort(int column, bool ascending, const win32ui::SortKeys& earlier)
{
    std::stable_sort(entries_.begin(), entries_.end(), [&](const HistoryEntry& left, const HistoryEntry& right) {
        return win32ui::CompareSorted(column, ascending, earlier, [&](int key) { return CompareEntry(left, right, key); }) < 0;
    });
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
    for (const HistoryEntry& entry : appended)
    {
        // tabs with an instance are gone after a restart, and without its file only the revert is lost
        if (entry.key_data && entry.source_instance.empty())
        {
            win32ui::WriteFileAtomic(DeletedKeyPath(path, std::to_wstring(entry.timestamp)).c_str(), *entry.key_data);
        }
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
        DropDeletedKeys(path, {});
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
        entries.erase(entries.begin(), entries.begin() + static_cast<std::ptrdiff_t>(first));
        DropDeletedKeys(path, entries);
    }
    if (remaining)
    {
        *remaining = std::move(entries);
    }
    return ERROR_SUCCESS;
}

bool HasDeletedKey(const std::wstring& path, const HistoryEntry& entry)
{
    return entry.key_data || GetFileAttributesW(DeletedKeyPath(path, std::to_wstring(entry.timestamp)).c_str()) != INVALID_FILE_ATTRIBUTES;
}

std::optional<KeySnapshot> LoadDeletedKey(const std::wstring& path, const HistoryEntry& entry)
{
    if (entry.key_data)
    {
        return UnpackKey(*entry.key_data);
    }
    std::vector<BYTE> bytes;
    return win32ui::ReadFileBytes(DeletedKeyPath(path, std::to_wstring(entry.timestamp)).c_str(), &bytes, kMaxPackedKeyBytes) == ERROR_SUCCESS
               ? UnpackKey({reinterpret_cast<const char*>(bytes.data()), bytes.size()})
               : std::nullopt;
}

void DropDeletedKeys(const std::wstring& path, std::span<const HistoryEntry> kept)
{
    std::map<uint64_t, uint64_t, std::greater<>> files;
    const std::wstring first = win32ui::FileName(DeletedKeyPath(path, L""));
    const size_t prefix = first.rfind(L'.');
    win32ui::ForEachFile(DeletedKeyPath(path, L"*").c_str(), [&](const WIN32_FIND_DATAW& data) {
        std::wstring_view name = data.cFileName;
        name = name.substr(0, name.rfind(L'.')).substr(prefix);
        if (const auto timestamp = win32ui::ParseUnsigned(name))
        {
            files.emplace(*timestamp, (static_cast<uint64_t>(data.nFileSizeHigh) << 32) | data.nFileSizeLow);
        }
        return true;
    });
    if (files.empty())
    {
        return;
    }
    std::unordered_set<uint64_t> used;
    for (const HistoryEntry& entry : kept)
    {
        if (entry.revert_kind == HistoryEntry::RevertKind::kRestoreKey)
        {
            used.insert(entry.timestamp);
        }
    }
    uint64_t total = 0;
    for (const auto& [timestamp, size] : files)
    {
        const bool keep = used.contains(timestamp);
        total += keep ? size : 0;
        if (!keep || total > kMaxPackedKeyBytes)
        {
            DeleteFileW(DeletedKeyPath(path, std::to_wstring(timestamp)).c_str());
        }
    }
}

} // namespace changes
} // namespace regkit
