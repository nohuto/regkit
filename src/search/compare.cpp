// Copyright (C) 2026 nohuto
// SPDX-License-Identifier: AGPL-3.0-or-later

#include "search/compare.h"

#include "records/escaped_fields.h"
#include "regfile/reg_file.h"
#include "registry/key_algorithms.h"
#include "registry/registry_path.h"
#include "registry/registry_store.h"
#include "registry/value_format.h"
#include "win32/file_text.h"
#include "win32/registry_native.h"
#include "win32/translation.h"

#include <win32ui/list_view/sort.h>
#include <win32ui/system/error_text.h>
#include <win32ui/system/file_io.h>
#include <win32ui/system/strings.h>

#include <algorithm>
#include <unordered_set>
#include <utility>

namespace regkit::search::compare
{

namespace
{

constexpr uint64_t kMaxCompareFileBytes = 64ull * 1024 * 1024;

bool IsWithin(const std::wstring& path, const std::wstring& base, bool recursive)
{
    return recursive ? registry_path::HasComponentPrefix(path, base) : win32ui::EqualsInsensitive(path, base);
}

std::wstring Combine(const std::wstring& base, const std::wstring& relative)
{
    return registry_path::JoinSubkey(base, registry_path::DisplayName(relative));
}

std::wstring DataText(const Value& value)
{
    if (value.data.empty())
    {
        return L"";
    }
    return value_format::DisplayData(value.type, value.data.data(), static_cast<DWORD>(value.data.size()), false);
}

std::wstring EntryText(const Value* value)
{
    if (!value)
    {
        return util::Tr(L"(Missing)");
    }
    const std::wstring type = value_format::TypeName(value->type);
    const std::wstring data = DataText(*value);
    return data.empty() ? type : type + L": " + data;
}

LONG IdentifyLink(Key* key, const RegistryNode* node, LinkStatus identity)
{
    if (identity == LinkStatus::kNone)
    {
        return ERROR_SUCCESS;
    }
    if (key->values.empty())
    {
        key->link = identity == LinkStatus::kLink;
        key->broken = key->link;
        return ERROR_SUCCESS;
    }
    const auto& [name, value] = *key->values.begin();
    if (key->values.size() != 1 || name != L"symboliclinkvalue" || value.type != REG_LINK)
    {
        return ERROR_SUCCESS;
    }
    if (node && identity == LinkStatus::kUnknown)
    {
        return ERROR_INVALID_DATA;
    }
    std::wstring target;
    key->link = true;
    key->broken = node ? !registry_backend::DecodeLinkTarget(value.data, &target) : value.data.empty();
    if (!node || key->broken)
    {
        return ERROR_SUCCESS;
    }
    LONG error = ERROR_SUCCESS;
    if (registry_backend::KernelHandle(*node))
    {
        util::OpenNativeRegistryKey(target, KEY_QUERY_VALUE, false, &error);
    }
    else
    {
        // native target belongs to the remote machine, following the source can see a different revision
        win32ui::UniqueHKey followed;
        error = util::OpenRegistryPath(node->root, node->subkey, KEY_QUERY_VALUE | ViewOf(*node), false, &followed);
        std::wstring current;
        if (RegistryStore::QuerySymbolicLinkTarget(*node, &current) != identity || current != target)
        {
            return ERROR_RETRY;
        }
    }
    key->broken = error == ERROR_FILE_NOT_FOUND || error == ERROR_PATH_NOT_FOUND;
    return key->broken ? ERROR_SUCCESS : error;
}

bool DecodeLinkTarget(const Key& key, std::wstring* target)
{
    return key.link && !key.broken && registry_backend::DecodeLinkTarget(key.values.begin()->second.data, target);
}

} // namespace

bool CaptureRegistry(const std::wstring& base_path, const RegistryNode& base_node, bool recursive, Snapshot* snapshot, std::wstring* error, const std::atomic_bool& cancel)
{
    snapshot->base_path = base_path;
    snapshot->keys.clear();
    snapshot->unreadable.clear();
    snapshot->first_error = ERROR_SUCCESS;

    const bool virtual_root = RegistryStore::IsVirtualRoot(base_node.root);
    const bool offline = !virtual_root && RegistryStore::IsOfflineRoot(base_node.root);
    const bool require_identity = !virtual_root && (offline || registry_backend::KernelHandle(base_node));
    std::vector<std::pair<RegistryNode, std::wstring>> stack;
    stack.emplace_back(base_node, L"");
    while (!stack.empty())
    {
        if (cancel.load())
        {
            return false;
        }
        RegistryNode node = std::move(stack.back().first);
        std::wstring relative = std::move(stack.back().second);
        stack.pop_back();

        Key key;
        key.relative_path = relative;
        RegistryStore::KeyEnumResult enumeration;
        bool reserved = false;
        std::vector<std::wstring> children;
        auto capture = [&](const ValueInfo& value, const BYTE* data, DWORD size) {
            if (cancel.load())
            {
                return false;
            }
            if (!reserved && enumeration.info_valid)
            {
                key.values.reserve(enumeration.info.value_count);
                reserved = true;
            }
            Value captured;
            captured.name = value.name;
            captured.type = value.type;
            if (data && size > 0)
            {
                captured.data.assign(data, data + size);
            }
            key.values[win32ui::ToLower(captured.name)] = std::move(captured);
            return true;
        };
        auto child = [&](const std::wstring& name) {
            children.push_back(name);
            return true;
        };
        enumeration.want_link = !virtual_root;
        const bool enumerated = RegistryStore::EnumKeyStreaming(node, {.values = true, .data = true, .subkeys = recursive, .open_link = true}, &enumeration, capture, child);
        if (cancel.load())
        {
            return false;
        }
        if (enumerated && enumeration.error == ERROR_SUCCESS && enumeration.info.subkey_count == 0)
        {
            if (require_identity && enumeration.link_status == LinkStatus::kUnknown && (key.values.empty() || key.values.contains(L"symboliclinkvalue")))
            {
                enumeration.error = ERROR_INVALID_DATA;
            }
            else
            {
                enumeration.error = IdentifyLink(&key, virtual_root || offline ? nullptr : &node, enumeration.link_status);
            }
        }
        if (!enumerated || enumeration.error != ERROR_SUCCESS)
        {
            if (!relative.empty())
            {
                if (snapshot->unreadable.empty())
                {
                    snapshot->first_error = enumeration.error;
                }
                snapshot->unreadable.push_back(std::move(relative));
                continue;
            }
            *error = util::TrDetail(L"Couldn't read the registry key.", base_path);
            if (enumeration.error != ERROR_SUCCESS)
            {
                *error += L"\n" + win32ui::FormatWin32Error(enumeration.error);
            }
            return false;
        }
        snapshot->keys[win32ui::ToLower(relative)] = std::move(key);

        for (const auto& name : children)
        {
            stack.emplace_back(registry_path::ChildNode(node, name), registry_path::JoinSubkey(relative, name));
        }
    }
    return true;
}

bool LoadRegFile(const regfile::Document& document, const std::wstring& base_path, bool recursive, const NormalizePath& normalize, Snapshot* snapshot, std::wstring* error, const std::atomic_bool& cancel)
{
    snapshot->base_path = base_path;
    snapshot->keys.clear();

    bool matched = false;
    std::unordered_set<std::wstring> parents;
    for (const auto& original_path : document.key_order)
    {
        if (cancel.load())
        {
            return false;
        }
        const std::wstring normalized = normalize(original_path);
        if (normalized.empty())
        {
            continue;
        }
        const auto& source = document.keys.at(win32ui::ToLower(original_path));
        const bool removed = source.removed && !source.recreated;
        if (removed)
        {
            matched = matched || IsWithin(normalized, base_path, true) ||
                      registry_path::HasComponentPrefix(base_path, normalized);
            if (!source.created_parent)
            {
                continue;
            }
        }
        if (!IsWithin(normalized, base_path, recursive))
        {
            if (!recursive && IsWithin(normalized, base_path, true))
            {
                snapshot->keys.try_emplace(L"", Key{L"", {}});
                parents.emplace();
                matched = true;
            }
            continue;
        }
        matched = true;
        std::wstring relative;
        if (normalized.size() > base_path.size())
        {
            relative = normalized.substr(base_path.size() + 1);
        }
        if (!removed)
        {
            snapshot->keys[win32ui::ToLower(relative)] = Key{relative, source.values};
        }
        for (std::wstring parent = relative; !parent.empty();)
        {
            parent = registry_path::Parent(parent);
            const auto [name, inserted] = parents.insert(win32ui::ToLower(parent));
            if (!inserted)
            {
                break;
            }
            snapshot->keys.try_emplace(*name, Key{parent, {}});
        }
    }
    for (auto& [name, key] : snapshot->keys)
    {
        if (cancel.load())
        {
            return false;
        }
        if (!parents.contains(name))
        {
            IdentifyLink(&key, nullptr, LinkStatus::kUnknown);
        }
    }

    if (!matched)
    {
        *error = util::Tr(L"No matching keys were found for the selected path.");
        return false;
    }
    return true;
}

void SortRows(std::vector<Row>* rows, int column, bool ascending, const win32ui::SortKeys& earlier)
{
    if (rows->size() < 2)
    {
        return;
    }
    auto field = [](const Row& row, int key) -> const std::wstring& {
        switch (key)
        {
        case 1:
            return row.value_name;
        case 2:
            return row.first_text;
        case 3:
            return row.second_text;
        default:
            return row.key_path;
        }
    };
    std::stable_sort(rows->begin(), rows->end(), [&](const Row& left, const Row& right) {
        return win32ui::CompareSorted(column, ascending, earlier, [&](int key) {
                   return key == 4 ? static_cast<int>(left.matches) - static_cast<int>(right.matches) : win32ui::CompareListText(field(left, key), field(right, key));
               }) < 0;
    });
}

std::vector<Row> BuildRows(const Snapshot& first, const Snapshot& second, RowFilter filter, const std::atomic_bool& cancel)
{
    const bool include_differences = filter != RowFilter::kMatches;
    const bool include_matches = filter != RowFilter::kDifferences;
    std::vector<std::pair<const std::wstring*, const std::wstring*>> keys;
    keys.reserve(first.keys.size() + second.keys.size());
    for (const auto& [name, key] : first.keys)
    {
        keys.emplace_back(&name, &key.relative_path);
    }
    for (const auto& [name, key] : second.keys)
    {
        if (!first.keys.contains(name))
        {
            keys.emplace_back(&name, &key.relative_path);
        }
    }
    std::sort(keys.begin(), keys.end(), [](const auto& left, const auto& right) {
        return win32ui::CompareInsensitive(*left.second, *right.second) < 0;
    });

    std::vector<std::wstring_view> unreadable;
    for (const Snapshot* side : {&first, &second})
    {
        unreadable.insert(unreadable.end(), side->unreadable.begin(), side->unreadable.end());
    }
    const auto less = [](std::wstring_view left, std::wstring_view right) {
        return win32ui::CompareInsensitive(left, right) < 0;
    };
    std::sort(unreadable.begin(), unreadable.end(), less);
    auto unread = [&](std::wstring_view path) {
        while (!unreadable.empty())
        {
            if (std::binary_search(unreadable.begin(), unreadable.end(), path, less))
            {
                return true;
            }
            const size_t slash = path.rfind(L'\\');
            if (slash == path.npos)
            {
                break;
            }
            path = path.substr(0, slash);
        }
        return false;
    };
    const auto key_text = [](const Key* key) -> std::wstring {
        if (!key)
        {
            return util::Tr(L"(Missing)");
        }
        if (key->broken)
        {
            return util::Tr(L"Link target missing");
        }
        return key->link ? EntryText(&key->values.begin()->second) : util::Tr(L"Present");
    };

    struct ValuePair
    {
        std::wstring_view name;
        const Value* left;
        const Value* right;
        bool matches;
    };

    std::vector<ValuePair> values;
    std::vector<Row> results;
    for (const auto& [name, display] : keys)
    {
        const std::wstring& key_name = *name;
        if (cancel.load())
        {
            break;
        }
        if (unread(key_name))
        {
            continue;
        }
        const auto first_it = first.keys.find(key_name);
        const auto second_it = second.keys.find(key_name);
        const Key* first_key = first_it == first.keys.end() ? nullptr : &first_it->second;
        const Key* second_key = second_it == second.keys.end() ? nullptr : &second_it->second;
        const std::wstring& relative = *display;
        const std::wstring first_path = Combine(first.base_path, relative);
        const std::wstring second_path = Combine(second.base_path, relative);

        const bool both_keys = first_key && second_key;
        const bool link = (first_key && first_key->link) || (second_key && second_key->link);
        bool keys_match = both_keys;
        if (both_keys && link)
        {
            std::wstring left;
            std::wstring right;
            keys_match = DecodeLinkTarget(*first_key, &left) && DecodeLinkTarget(*second_key, &right) && win32ui::EqualsInsensitive(left, right);
        }
        if (keys_match ? include_matches : include_differences)
        {
            Row result;
            result.is_key = true;
            result.matches = keys_match;
            result.key_path = first_key ? first_path : second_path;
            result.first_key_path = first_key ? first_path : std::wstring();
            result.second_key_path = second_key ? second_path : std::wstring();
            result.first_text = key_text(first_key);
            result.second_text = key_text(second_key);
            result.first_missing = !first_key;
            results.push_back(std::move(result));
        }
        if (!both_keys || link)
        {
            continue;
        }

        values.clear();
        for (const auto& [value_name, left] : first_key->values)
        {
            if (cancel.load())
            {
                return results;
            }
            const auto it = second_key->values.find(value_name);
            const Value* right = it == second_key->values.end() ? nullptr : &it->second;
            const bool matches = right && left.type == right->type && left.data == right->data;
            if (matches ? include_matches : include_differences)
            {
                values.push_back({value_name, &left, right, matches});
            }
        }
        if (include_differences)
        {
            for (const auto& [value_name, right] : second_key->values)
            {
                if (!first_key->values.contains(value_name))
                {
                    values.push_back({value_name, nullptr, &right, false});
                }
            }
        }
        std::ranges::sort(values, less, &ValuePair::name);

        for (const auto& [value_name, left, right, matches] : values)
        {
            if (cancel.load())
            {
                return results;
            }

            Row result;
            result.matches = matches;
            result.key_path = first_path;
            result.first_key_path = first_path;
            result.second_key_path = second_path;
            result.value_name = left ? left->name : right->name;
            result.first_text = EntryText(left);
            result.second_text = EntryText(right);
            result.first_missing = !left;
            results.push_back(std::move(result));
        }
    }
    return results;
}

std::wstring SerializeRows(const std::vector<Row>& rows)
{
    std::wstring content;
    for (const Row& row : rows)
    {
        record_fields::AppendRecord(&content, {row.key_path, row.first_key_path, row.second_key_path, row.value_name, row.first_text, row.second_text, row.is_key ? L"1" : L"0", row.matches ? L"1" : L"0", row.first_missing ? L"1" : L"0"});
    }
    return content;
}

bool ParseRows(const std::wstring& content, std::vector<Row>* rows, std::wstring* error)
{
    std::vector<Row> parsed;
    bool legacy = false;
    size_t line_number = 0;
    for (const std::wstring_view line : win32ui::LineViews(content))
    {
        ++line_number;
        if (line.empty())
        {
            continue;
        }
        auto fields = record_fields::DecodeRecord(line, 9);
        // eight fields lack the side needed to reopen a result
        if (fields.size() == 8 && parsed.empty())
        {
            legacy = true;
            continue;
        }
        if (legacy || fields.size() != 9)
        {
            if (error)
            {
                *error = util::BadLineReason(line_number);
            }
            return false;
        }
        Row row;
        row.key_path = std::move(fields[0]);
        row.first_key_path = std::move(fields[1]);
        row.second_key_path = std::move(fields[2]);
        row.value_name = std::move(fields[3]);
        row.first_text = std::move(fields[4]);
        row.second_text = std::move(fields[5]);
        row.is_key = fields[6] == L"1";
        row.matches = fields[7] == L"1";
        row.first_missing = fields[8] == L"1";
        parsed.push_back(std::move(row));
    }
    *rows = std::move(parsed);
    return true;
}

bool SaveRows(const std::wstring& path, const std::vector<Row>& rows)
{
    if (path.empty())
    {
        return false;
    }
    const auto bytes = win32ui::WideToUtf8(SerializeRows(rows));
    return bytes && bytes->size() <= kMaxCompareFileBytes && win32ui::WriteFileAtomic(path.c_str(), *bytes) == ERROR_SUCCESS;
}

bool LoadRows(const std::wstring& path, std::vector<Row>* rows, std::wstring* error)
{
    std::wstring content;
    const DWORD code = win32ui::ReadTextFile(path.c_str(), &content, kMaxCompareFileBytes);
    if (code != ERROR_SUCCESS)
    {
        *error = win32ui::FileReadErrorText(code);
        return false;
    }
    return ParseRows(content, rows, error);
}

} // namespace regkit::search::compare
