// Copyright (C) 2026 nohuto
// SPDX-License-Identifier: AGPL-3.0-or-later

#include "search/search.h"

#include "registry/registry_path.h"
#include "registry/value_format.h"
#include "win32/translation.h"

#include <win32ui/list_view/sort.h>
#include <win32ui/system/date_time.h>
#include <win32ui/system/paths.h>
#include <win32ui/system/strings.h>
#include <win32ui/system/worker.h>

#include <windows.h>

#include <algorithm>
#include <condition_variable>
#include <exception>
#include <iterator>
#include <map>
#include <memory>
#include <mutex>
#include <string_view>
#include <thread>
#include <utility>
#include <vector>

namespace regkit::search
{

bool SameSource(const Source& first, const Source& second) noexcept
{
    return first.kind == second.kind && first.view == second.view && first.instance == second.instance &&
           win32ui::EqualsInsensitive(first.name, second.name);
}

std::wstring SourceLabel(const Source& source)
{
    switch (source.kind)
    {
    case Source::Kind::kRemote:
        return source.name.empty() ? util::Tr(L"Network Registry") : source.name;
    case Source::Kind::kOffline:
    case Source::Kind::kRegFile:
        return win32ui::FileName(source.name);
    default:
        break;
    }
    return source.view ? util::Tr(L"Local Registry (32-bit)") : util::Tr(L"Local Registry");
}

const wchar_t* MatchFieldLabel(MatchField field) noexcept
{
    switch (field)
    {
    case MatchField::kPath:
        return util::Tr(L"Key");
    case MatchField::kName:
        return util::Tr(L"Value");
    case MatchField::kData:
        return util::Tr(L"Data");
    case MatchField::kComment:
        return util::Tr(L"Comment");
    case MatchField::kDefault:
        return util::Tr(L"Default");
    default:
        break;
    }
    return nullptr;
}

Matcher::Matcher(const TextOptions& options)
    : query_(options.query), use_regex_(options.use_regex), match_case_(options.match_case),
      match_whole_(options.match_whole), match_all_(options.match_all), valid_(match_all_ || !query_.empty())
{
    if (match_all_ || !valid_ || !use_regex_)
    {
        return;
    }
    regex::Options regex_options;
    regex_options.ignore_case = !match_case_;
    regex_options.whole = match_whole_;
    pattern_ = regex::Compile(query_, regex_options, &error_);
    session_ = regex::Session(pattern_);
    valid_ = session_.valid();
}

Matcher::Matcher(const Matcher& other, const std::atomic_bool* cancel)
    : query_(other.query_), pattern_(other.pattern_), session_(other.pattern_, cancel), error_(other.error_),
      use_regex_(other.use_regex_), match_case_(other.match_case_), match_whole_(other.match_whole_),
      match_all_(other.match_all_), valid_(other.valid_)
{
}

bool Matcher::valid() const noexcept
{
    return valid_;
}

const regex::Error& Matcher::error() const noexcept
{
    return error_;
}

Match Matcher::Find(std::wstring_view text) const
{
    Match location;
    if (!valid_)
    {
        location.status = regex::Status::kFailed;
        return location;
    }
    if (match_all_)
    {
        location.matched = true;
        location.start = 0;
        location.status = regex::Status::kMatch;
        return location;
    }
    if (use_regex_)
    {
        const regex::Found found = session_.Find(text);
        location.status = found.status;
        location.matched = found.status == regex::Status::kMatch;
        location.start = found.start;
        location.length = found.length;
        return location;
    }
    if (text.empty())
    {
        return location;
    }

    if (match_whole_)
    {
        const bool matched = match_case_ ? text == query_ : win32ui::EqualsInsensitive(text, query_);
        if (matched)
        {
            location.matched = true;
            location.start = 0;
            location.length = text.size();
        }
        return location;
    }

    const size_t position = match_case_ ? text.find(query_) : win32ui::FindInsensitive(text, query_);
    if (position != std::wstring_view::npos)
    {
        location.matched = true;
        location.start = position;
        location.length = query_.size();
    }
    return location;
}

regex::Status Matcher::Replace(std::wstring_view text, const std::wstring& replacement, std::wstring* out) const
{
    if (!out || !valid_ || match_all_)
    {
        return regex::Status::kFailed;
    }
    if (use_regex_)
    {
        return session_.Replace(text, replacement, out);
    }
    std::wstring replaced;
    size_t cursor = 0;
    bool matched = false;
    while (cursor < text.size())
    {
        const Match match = Find(text.substr(cursor));
        if (!match.matched)
        {
            break;
        }
        matched = true;
        const size_t remaining = regex::kMaxReplaceLength - replaced.size();
        if (match.start > remaining || replacement.size() > remaining - match.start)
        {
            return regex::Status::kLimit;
        }
        replaced.append(text.substr(cursor, match.start)).append(replacement);
        cursor += match.start + match.length;
    }
    if (!matched)
    {
        return regex::Status::kNoMatch;
    }
    if (text.size() - cursor > regex::kMaxReplaceLength - replaced.size())
    {
        return regex::Status::kLimit;
    }
    replaced.append(text.substr(cursor));
    *out = std::move(replaced);
    return regex::Status::kMatch;
}

bool IsExcludedPath(const std::wstring& path, const std::vector<std::wstring>& excludes)
{
    if (excludes.empty())
    {
        return false;
    }
    for (const auto& exclude : excludes)
    {
        if (!exclude.empty() && registry_path::HasComponentPrefix(path, exclude))
        {
            return true;
        }
    }
    return false;
}

bool IsKeyRow(const Result& result) noexcept
{
    return result.kind == ResultKind::kKey || result.kind == ResultKind::kTraceKey;
}

std::wstring_view DisplayName(const Result& result) noexcept
{
    if (IsKeyRow(result))
    {
        return std::wstring_view();
    }
    return result.value_name.empty() ? std::wstring_view(util::Tr(L"(Default)")) : std::wstring_view(result.value_name);
}

std::wstring TypeText(const Result& result)
{
    if (IsKeyRow(result))
    {
        return util::Tr(L"Key");
    }
    if (result.kind == ResultKind::kTraceValue)
    {
        return L"TRACE";
    }
    return value_format::TypeName(result.type);
}

std::wstring SourceText(const Result& result, const std::vector<Source>& sources)
{
    if (result.source >= sources.size())
    {
        return {};
    }
    std::wstring label = SourceLabel(sources[result.source]);
    if (const wchar_t* field = MatchFieldLabel(result.match_field))
    {
        label.append(L" (").append(field).append(L")");
    }
    return label;
}

namespace
{

int CompareNumeric(uint64_t left, uint64_t right)
{
    if (left == right)
    {
        return 0;
    }
    return left < right ? -1 : 1;
}

} // namespace

int CompareLocation(const Result& left, const Result& right)
{
    int result = win32ui::CompareListText(left.key_path, right.key_path);
    if (result == 0)
    {
        result = CompareNumeric(!IsKeyRow(left), !IsKeyRow(right));
    }
    return result != 0 ? result : win32ui::CompareInsensitive(left.value_name, right.value_name);
}

namespace
{

int CompareResult(const Result& left, const Result& right, int column)
{
    switch (column)
    {
    case -1:
        return CompareLocation(left, right);
    case 1:
        return win32ui::CompareListText(DisplayName(left), DisplayName(right));
    case 3:
        return win32ui::CompareListText(left.data_text, right.data_text);
    case 4:
        return CompareNumeric(left.data_size, right.data_size);
    case 5:
        return CompareNumeric(win32ui::FileTimeTicks(left.modified), win32ui::FileTimeTicks(right.modified));
    default:
        return win32ui::CompareListText(left.key_path, right.key_path);
    }
}

} // namespace

void SortResults(std::vector<Result>* results, int column, bool ascending, const win32ui::SortKeys& earlier, const std::vector<Source>& sources)
{
    if (!results || results->size() < 2)
    {
        return;
    }
    std::map<std::pair<ResultKind, DWORD>, std::wstring> labels;
    auto label_of = [&labels](const Result& row) -> const std::wstring& {
        const auto key = std::make_pair(row.kind, row.type);
        auto found = labels.find(key);
        if (found == labels.end())
        {
            found = labels.emplace(key, TypeText(row)).first;
        }
        return found->second;
    };
    std::map<std::pair<uint16_t, MatchField>, std::wstring> source_labels;
    auto source_of = [&](const Result& row) -> const std::wstring& {
        const auto key = std::make_pair(row.source, row.match_field);
        auto found = source_labels.find(key);
        if (found == source_labels.end())
        {
            found = source_labels.emplace(key, SourceText(row, sources)).first;
        }
        return found->second;
    };
    std::stable_sort(results->begin(), results->end(), [&](const Result& left, const Result& right) {
        return win32ui::CompareSorted(column, ascending, earlier, [&](int key) {
                   return key == 2   ? win32ui::CompareListText(label_of(left), label_of(right))
                          : key == 6 ? win32ui::CompareListText(source_of(left), source_of(right))
                                     : CompareResult(left, right, key);
               }) < 0;
    });
}

namespace
{

struct Ancestor
{
    std::wstring path;
    std::shared_ptr<const Ancestor> parent;
};

enum class ClassScan
{
    kNormal,
    kMergeChildren,
    kBackingStore,
    kCheckMatch,
    kSkip,
};

struct NodeTask
{
    RegistryNode node;
    uint16_t source;
    unsigned depth = 0;
    std::shared_ptr<const Ancestor> ancestors;
    size_t observed_revision = 0;
    bool no_store_copy = false;
    ClassScan classes = ClassScan::kNormal;
    std::shared_ptr<const win32ui::UniqueHKey> parent;
};

constexpr std::wstring_view kClasses = L"SOFTWARE\\Classes";
constexpr unsigned kCycleCheckDepth = 16;

RegistryNode MergedClass(const RegistryNode& node)
{
    return {HKEY_CLASSES_ROOT, node.subkey.size() == kClasses.size() ? std::wstring() : node.subkey.substr(kClasses.size() + 1)};
}

struct ClassChildren
{
    std::vector<NodeTask> nodes;
    unsigned lists = 0;
};

void MergeClassChildren(std::vector<NodeTask>& children)
{
    struct Group
    {
        NodeTask* merged = nullptr;
        NodeTask* machine = nullptr;
        NodeTask* user = nullptr;
    };

    const auto less = [](std::wstring_view left, std::wstring_view right) { return win32ui::CompareInsensitive(left, right) < 0; };
    std::map<std::wstring_view, Group, decltype(less)> groups;
    for (auto& child : children)
    {
        auto& group = groups[registry_path::LeafView(child.node.subkey)];
        if (child.node.root == HKEY_CLASSES_ROOT)
        {
            group.merged = &child;
        }
        else if (child.node.root == HKEY_LOCAL_MACHINE)
        {
            group.machine = &child;
        }
        else
        {
            group.user = &child;
        }
    }
    // a name in both stores needs the actual merged view
    for (const auto& [name, group] : groups)
    {
        const auto [merged, machine, user] = group;
        if (!merged)
        {
            continue;
        }
        if (machine && user)
        {
            if (machine->depth + 1 < kCycleCheckDepth)
            {
                merged->classes = machine->classes = user->classes = ClassScan::kMergeChildren;
            }
            continue;
        }
        NodeTask* store = machine ? machine : user;
        if (store && merged->observed_revision == store->observed_revision && registry_path::LeafView(merged->node.subkey) == registry_path::LeafView(store->node.subkey))
        {
            store->classes = ClassScan::kBackingStore;
            merged->classes = ClassScan::kSkip;
        }
    }
    std::erase_if(children, [](const auto& child) { return child.classes == ClassScan::kSkip; });
}

std::vector<BYTE> ParseHexQuery(std::wstring_view query)
{
    if (query.starts_with(L"0x") || query.starts_with(L"0X"))
    {
        query.remove_prefix(2);
    }
    if (query.find_first_not_of(L"0123456789abcdefABCDEF \t,;-:") != std::wstring_view::npos)
    {
        return {};
    }
    std::wstring digits(query);
    std::erase_if(digits, [](wchar_t ch) { return win32ui::HexDigitValue(ch) < 0; });
    if ((digits.size() % 2) != 0)
    {
        digits.insert(digits.begin(), L'0');
    }
    std::vector<BYTE> bytes;
    win32ui::ParseHexBytes(digits, &bytes);
    return bytes;
}

bool IsBinaryType(DWORD base_type)
{
    return base_type == REG_BINARY || base_type == REG_RESOURCE_LIST || base_type == REG_FULL_RESOURCE_DESCRIPTOR ||
           base_type == REG_RESOURCE_REQUIREMENTS_LIST || base_type == REG_NONE;
}

struct DataMatch
{
    bool matched = false;
    Match match;
    std::wstring data_text;
};

DataMatch MatchValueData(const Matcher& matcher, const std::vector<BYTE>& hex_query, bool whole, DWORD type, const BYTE* data, DWORD size, std::wstring* scratch)
{
    DataMatch result;
    if (!data && size != 0)
    {
        return result;
    }
    const auto note = [&](regex::Status status) {
        if (status != regex::Status::kMatch && status != regex::Status::kNoMatch)
        {
            result.match.status = status;
        }
    };

    const DWORD base_type = value_format::NormalizeType(type);
    const bool whole_units = size % sizeof(wchar_t) == 0;
    if (whole_units && base_type == REG_MULTI_SZ)
    {
        size_t display_start = 0;
        for (const std::wstring& item : value_format::MultiStringItems({data, size}))
        {
            const Match match = matcher.Find(item);
            note(match.status);
            if (match.matched)
            {
                result.matched = true;
                result.match = match;
                result.match.start = display_start + match.start;
                result.data_text = value_format::DisplayData(type, data, size, false);
                return result;
            }
            display_start += item.size() + 1;
        }
        return result;
    }
    if (whole_units && (base_type == REG_SZ || base_type == REG_EXPAND_SZ || base_type == REG_LINK))
    {
        const std::wstring_view view = value_format::StringView({data, size});
        Match match = matcher.Find(view);
        if (!match.matched)
        {
            result.match.status = match.status;
            return result;
        }
        result.matched = true;
        result.match = match;
        std::wstring display = value_format::DisplayData(type, data, size, false);
        // match again when formatting can shift the highlight
        if (display == view)
        {
            result.data_text = std::move(display);
            return result;
        }
        const Match display_match = matcher.Find(display);
        if (display_match.matched)
        {
            result.match = display_match;
            result.data_text = std::move(display);
        }
        else
        {
            note(display_match.status);
            result.data_text = std::wstring(view);
        }
        return result;
    }

    if (IsBinaryType(base_type))
    {
        auto accept_bytes = [&](size_t byte_start, size_t byte_length) {
            result.matched = true;
            result.data_text = value_format::Data(type, data, size);
            if (byte_length > 0)
            {
                result.match.matched = true;
                result.match.start = byte_start * 3;
                result.match.length = byte_length * 3 - 1;
            }
        };

        const size_t needle = hex_query.size();
        if (needle && needle == size && std::equal(hex_query.begin(), hex_query.end(), data))
        {
            accept_bytes(0, needle);
            return result;
        }
        if (!whole && needle && needle < size)
        {
            const BYTE* end = data + size;
            const auto first = hex_query.begin();
            const auto last = hex_query.end();
            const BYTE* hit = needle <= 2 ? std::search(data, end, first, last) : std::search(data, end, std::boyer_moore_horspool_searcher(first, last));
            if (hit != end)
            {
                accept_bytes(static_cast<size_t>(hit - data), needle);
                return result;
            }
        }

        DWORD bytes = size;
        while (bytes > 0 && data[bytes - 1] == 0)
        {
            --bytes;
        }
        if (scratch)
        {
            scratch->assign(data, data + bytes);
            const Match match = matcher.Find(*scratch);
            if (match.matched)
            {
                accept_bytes(match.start, match.length);
                return result;
            }
            note(match.status);
        }

        if (size >= sizeof(wchar_t) && (size % sizeof(wchar_t)) == 0 &&
            (reinterpret_cast<uintptr_t>(data) % alignof(wchar_t)) == 0)
        {
            const std::wstring_view wide(reinterpret_cast<const wchar_t*>(data), (bytes + 1) / sizeof(wchar_t));
            const Match match = matcher.Find(wide);
            if (match.matched)
            {
                accept_bytes(match.start * sizeof(wchar_t), match.length * sizeof(wchar_t));
                return result;
            }
            note(match.status);
        }
        return result;
    }

    std::wstring text = value_format::DisplayData(type, data, size, false);
    Match match = matcher.Find(text);
    if (!match.matched)
    {
        note(match.status);
        return result;
    }
    result.matched = true;
    result.match = match;
    result.data_text = std::move(text);
    return result;
}

std::wstring NameAnomaly(uint32_t kinds, std::wstring_view name)
{
    if ((kinds & kAnomalyNulName) && name.find(L'\0') != std::wstring_view::npos)
    {
        return util::Tr(L"Null character in the name");
    }
    const auto control = [](wchar_t c) { return (c > 0 && c < 0x20) || c == 0x7F; };
    if ((kinds & kAnomalyOddName) && !name.empty() && (name.front() == L' ' || name.back() == L' ' || std::any_of(name.begin(), name.end(), control)))
    {
        return util::Tr(L"Edge spaces or control characters in the name");
    }
    return {};
}

std::wstring ValueAnomaly(uint32_t kinds, const ValueInfo& value, const BYTE* data, DWORD size)
{
    std::wstring reason = NameAnomaly(kinds, value.name);
    const DWORD type = value.type;
    if (!reason.empty())
    {
        return reason;
    }
    if ((kinds & kAnomalyUnknownType) && type > REG_QWORD)
    {
        return util::Tr(L"Unknown type");
    }
    if ((kinds & kAnomalyIntegerSize) && (((type == REG_DWORD || type == REG_DWORD_BIG_ENDIAN) && size != sizeof(DWORD)) || (type == REG_QWORD && size != sizeof(ULONGLONG))))
    {
        return util::TrLabel(L"Unexpected size", value_format::ByteCount(size));
    }
    const bool string = (kinds & kAnomalyStringEnd) && (type == REG_SZ || type == REG_EXPAND_SZ);
    const bool multi = (kinds & kAnomalyMultiString) && type == REG_MULTI_SZ;
    if (!string && !multi)
    {
        return {};
    }
    if (size == 0)
    {
        return string ? util::Tr(L"No terminating null") : util::Tr(L"No final double null");
    }
    if (size % sizeof(wchar_t))
    {
        return util::TrLabel(L"Odd size", value_format::ByteCount(size));
    }
    if (!data)
    {
        return {};
    }
    const std::wstring_view text(reinterpret_cast<const wchar_t*>(data), size / sizeof(wchar_t));
    if (string)
    {
        return text.back() ? util::Tr(L"No terminating null") : std::wstring();
    }
    if (text.back() || (text.size() >= 2 && text[text.size() - 2]))
    {
        return util::Tr(L"No final double null");
    }
    if (text.size() > 2 && (!text.front() || text.substr(0, text.size() - 1).find(std::wstring_view(L"\0\0", 2)) != std::wstring_view::npos))
    {
        return util::Tr(L"Empty item");
    }
    return {};
}

bool VirtualStoreCopy(const RegistryNode& node, std::wstring* store)
{
    std::wstring native = node.view ? std::wstring() : registry_path::BuildNative(node);
    KeyDetails details;
    if (native.empty() && RegistryStore::QueryKeyDetails(node, &details, true))
    {
        native = std::move(details.native.native_name);
    }
    *store = registry_path::VirtualStorePath(native);
    RegistryNode copy;
    KeyInfo info = {};
    return !store->empty() && registry_path::ParseRoot(*store, &copy) && RegistryStore::QueryKeyInfo(copy, &info);
}

bool IsTypeAllowed(const Criteria& criteria, DWORD type)
{
    if (criteria.allowed_types.empty())
    {
        return true;
    }
    return std::find(criteria.allowed_types.begin(), criteria.allowed_types.end(), type) !=
           criteria.allowed_types.end();
}

bool IsSizeAllowed(const Criteria& criteria, DWORD size)
{
    if (criteria.use_min_size && size < criteria.min_size)
    {
        return false;
    }
    if (criteria.use_max_size && size > criteria.max_size)
    {
        return false;
    }
    return true;
}

bool IsKeyInRange(const Criteria& criteria, const FILETIME& last_write)
{
    if (!criteria.use_modified_from && !criteria.use_modified_to)
    {
        return true;
    }
    if (last_write.dwLowDateTime == 0 && last_write.dwHighDateTime == 0)
    {
        return false;
    }
    if (criteria.use_modified_from && CompareFileTime(&last_write, &criteria.modified_from) < 0)
    {
        return false;
    }
    if (criteria.use_modified_to && CompareFileTime(&last_write, &criteria.modified_to) > 0)
    {
        return false;
    }
    return true;
}

} // namespace

namespace
{

constexpr size_t kNodeChunkSize = 24;
constexpr uint64_t kProgressKeyInterval = 256;
constexpr uint64_t kProgressTickInterval = 200;

} // namespace

void KeepRankedResult(ResultBatch* rows, Result&& result, uint64_t limit)
{
    const auto less = [](const Result& left, const Result& right) { return CompareLocation(left, right) < 0; };
    if (rows->size() == limit)
    {
        if (!less(result, rows->front()))
        {
            return;
        }
        std::pop_heap(rows->begin(), rows->end(), less);
        rows->pop_back();
    }
    rows->push_back(std::move(result));
    std::push_heap(rows->begin(), rows->end(), less);
}

void Run(const Criteria& criteria, const Matcher& base_matcher, const std::atomic_bool& cancel_flag, const BatchCallback& publish, const ProgressCallback& progress, regex::Status* status, ResultBatch* ranked, uint64_t* unread_keys)
{
    const bool match_all = criteria.query.empty();
    std::atomic<int> worst_status(static_cast<int>(regex::Status::kNoMatch));
    const std::vector<BYTE> hex_query = criteria.use_regex || match_all ? std::vector<BYTE>() : ParseHexQuery(criteria.query);
    const bool has_excludes = !criteria.exclude_paths.empty();
    const uint32_t value_anomalies = criteria.anomalies & kValueAnomalies;
    const uint32_t key_anomalies = criteria.anomalies & kKeyAnomalies;
    const bool watch_links = (key_anomalies & kAnomalyBrokenLink) && criteria.skip_links;
    const bool want_values = criteria.search_values || criteria.search_data || criteria.comment_text || criteria.default_text || value_anomalies || watch_links;
    const bool want_data = criteria.search_data || (criteria.anomalies & kDataAnomalies);
    const bool want_subkeys = criteria.recursive;
    const DWORD enum_max_data =
        criteria.use_max_size && criteria.max_size < MAXDWORD ? static_cast<DWORD>(criteria.max_size) : MAXDWORD;

    std::mutex mutex;
    std::condition_variable cv;
    std::vector<NodeTask> stack;
    std::map<std::wstring, ClassChildren> pending;
    const auto full_root = [&](HKEY root) {
        return std::ranges::any_of(criteria.start_nodes, [&](const StartNode& start) {
            return start.node.root == root && !start.source && start.node.subkey.empty() && !start.node.view;
        });
    };
    // HKCU Software\Classes is a link, skipping links would leave the user side empty
    const bool share_classes = criteria.share_classes && want_subkeys && !criteria.skip_links && !has_excludes && !criteria.anomalies && !criteria.comment_text && !criteria.default_text &&
                               full_root(HKEY_CLASSES_ROOT) && full_root(HKEY_LOCAL_MACHINE) && full_root(HKEY_CURRENT_USER);
    stack.reserve(criteria.start_nodes.size());
    for (auto start = criteria.start_nodes.rbegin(); start != criteria.start_nodes.rend(); ++start)
    {
        stack.push_back({start->node, start->source});
    }
    std::atomic<uint64_t> searched_keys(0);
    std::atomic<uint64_t> total_keys(stack.size());
    std::atomic<uint64_t> last_reported(0);
    std::atomic<uint64_t> last_reported_tick(0);
    int active = 0;
    std::atomic_bool stop(false);
    std::atomic<uint64_t> unread(0);
    std::mutex publish_mutex;

    auto should_stop = [&]() { return stop.load() || cancel_flag.load(); };

    auto request_stop = [&]() {
        std::lock_guard lock(mutex);
        stop.store(true);
        cv.notify_all();
    };

    auto report_progress = [&](bool force) {
        uint64_t searched = searched_keys.load();
        const uint64_t total = total_keys.load();
        uint64_t last = last_reported.load();
        const uint64_t now = GetTickCount64();
        const uint64_t last_tick = last_reported_tick.load();
        if (!force && searched - last < kProgressKeyInterval && now - last_tick < kProgressTickInterval &&
            total != searched)
        {
            return;
        }
        if (last_reported.compare_exchange_strong(last, searched))
        {
            last_reported_tick.store(now);
            progress(searched, total);
        }
    };

    const uint64_t max_results = criteria.max_results;
    std::mutex cutoff_mutex;
    std::atomic<uint64_t> cutoff_version{0};
    std::wstring cutoff_path;

    auto publish_batch = [&](ResultBatch& batch) -> bool {
        if (batch.empty())
        {
            return true;
        }
        bool accepted = true;
        {
            std::lock_guard<std::mutex> lock(publish_mutex);
            if (max_results > 0)
            {
                for (auto& result : batch)
                {
                    KeepRankedResult(ranked, std::move(result), max_results);
                }
                if (ranked->size() == max_results && cutoff_path != ranked->front().key_path)
                {
                    std::lock_guard<std::mutex> cutoff_lock(cutoff_mutex);
                    cutoff_path = ranked->front().key_path;
                    cutoff_version.fetch_add(1);
                }
            }
            else
            {
                accepted = publish(std::move(batch));
            }
        }
        batch.clear();
        batch.reserve(kResultBatchSize);
        if (!accepted)
        {
            request_stop();
        }
        return accepted;
    };

    auto worker = [&]() {
        const Matcher matcher(base_matcher, &cancel_flag);
        auto record_status = [&](regex::Status found) {
            if (found != regex::Status::kMatch && found != regex::Status::kNoMatch)
            {
                int previous = worst_status.load();
                while (previous == static_cast<int>(regex::Status::kNoMatch) &&
                       !worst_status.compare_exchange_weak(previous, static_cast<int>(found)))
                {
                }
            }
        };
        EnumerationScratch scratch;
        std::wstring widen_scratch;
        ResultBatch batch;
        batch.reserve(kResultBatchSize);
        std::vector<NodeTask> local;
        std::vector<NodeTask> children;
        uint64_t local_searched = 0;
        uint64_t local_tick = GetTickCount64();
        std::wstring local_cutoff;
        uint64_t local_cutoff_version = 0;

        auto flush_progress = [&](bool force) {
            if (local_searched == 0 && !force)
            {
                return;
            }
            const uint64_t now = GetTickCount64();
            if (!force && local_searched < kProgressKeyInterval && now - local_tick < kProgressTickInterval)
            {
                return;
            }
            searched_keys.fetch_add(local_searched);
            local_searched = 0;
            local_tick = now;
            report_progress(force);
        };

        for (;;)
        {
            {
                std::unique_lock<std::mutex> lock(mutex);
                cv.wait(lock, [&]() { return should_stop() || !stack.empty() || active == 0; });
                // a denied or pruned parent can leave its counterparts unpaired
                while (!should_stop() && stack.empty() && !pending.empty())
                {
                    stack = std::move(pending.begin()->second.nodes);
                    pending.erase(pending.begin());
                    total_keys.fetch_add(stack.size());
                }
                if (should_stop() || stack.empty())
                {
                    break;
                }

                const size_t take = std::min(kNodeChunkSize, stack.size());
                local.insert(local.end(), std::make_move_iterator(stack.end() - take), std::make_move_iterator(stack.end()));
                stack.erase(stack.end() - take, stack.end());
                ++active;
            }
            struct ActiveChunk
            {
                int& count;
                std::mutex& mutex;
                std::condition_variable& cv;

                ~ActiveChunk()
                {
                    std::lock_guard lock(mutex);
                    if (--count == 0)
                    {
                        cv.notify_all();
                    }
                }
            } chunk{active, mutex, cv};

            while (!local.empty() && !should_stop())
            {
                NodeTask entry = std::move(local.back());
                local.pop_back();
                ++local_searched;
                flush_progress(false);

                const RegistryNode& node = entry.node;
                std::wstring display_path;
                std::shared_ptr<const std::wstring> raw_subkey;
                auto path_text = [&]() -> const std::wstring& {
                    if (display_path.empty())
                    {
                        display_path = registry_path::Build(node);
                        if (display_path.find(registry_path::kNullSymbol) != std::wstring::npos)
                        {
                            raw_subkey = std::make_shared<const std::wstring>(node.subkey);
                        }
                    }
                    return display_path;
                };

                if (has_excludes && IsExcludedPath(path_text(), criteria.exclude_paths))
                {
                    continue;
                }
                if (max_results > 0 && cutoff_version.load(std::memory_order_relaxed) != local_cutoff_version)
                {
                    std::lock_guard<std::mutex> lock(cutoff_mutex);
                    local_cutoff = cutoff_path;
                    local_cutoff_version = cutoff_version.load();
                }
                const bool shared = entry.classes == ClassScan::kBackingStore;
                const bool paired = shared || (entry.classes == ClassScan::kMergeChildren && node.root != HKEY_CLASSES_ROOT);
                if (!local_cutoff.empty() && win32ui::CompareListText(path_text(), local_cutoff) > 0 &&
                    (!paired || win32ui::CompareListText(registry_path::Build(MergedClass(node)), local_cutoff) > 0))
                {
                    continue;
                }

                RegistryStore::KeyEnumResult enum_result;
                enum_result.value_revision = criteria.value_revision;
                std::wstring resolved_path;
                // a link cycle keeps going deeper than real trees, so shallower keys skip the name query
                if (want_subkeys && !criteria.skip_links && entry.depth >= kCycleCheckDepth)
                {
                    enum_result.resolved_path = &resolved_path;
                }
                bool key_range_checked = false;
                bool key_in_range = true;

                auto is_key_in_range = [&]() -> bool {
                    if (!criteria.use_modified_from && !criteria.use_modified_to)
                    {
                        return true;
                    }
                    if (!key_range_checked)
                    {
                        key_range_checked = true;
                        key_in_range = enum_result.info_valid && IsKeyInRange(criteria, enum_result.info.last_write);
                    }
                    return key_in_range;
                };

                children.clear();
                bool matched = false;
                bool saw_link = false;
                auto value_cb = [&](const ValueInfo& value, const BYTE* data, DWORD data_size) -> bool {
                    if (should_stop())
                    {
                        return false;
                    }
                    saw_link = saw_link || (value.type == REG_LINK && win32ui::EqualsInsensitive(value.name, L"SymbolicLinkValue"));
                    if ((criteria.skip_links && value.type == REG_LINK) || !IsTypeAllowed(criteria, value.type) ||
                        !IsSizeAllowed(criteria, data_size) || !is_key_in_range())
                    {
                        return true;
                    }
                    std::wstring anomaly;
                    if (criteria.anomalies)
                    {
                        anomaly = value_anomalies ? ValueAnomaly(value_anomalies, value, data, data_size) : std::wstring();
                        if (anomaly.empty())
                        {
                            return true;
                        }
                    }
                    Match name_match;
                    if (criteria.search_values && !match_all)
                    {
                        const std::wstring_view display_name = value.name.empty() ? std::wstring_view(util::Tr(L"(Default)")) : value.name;
                        name_match = matcher.Find(display_name);
                        record_status(name_match.status);
                    }

                    DataMatch data_match;
                    if (!name_match.matched && criteria.search_data && !match_all)
                    {
                        data_match = MatchValueData(matcher, hex_query, criteria.match_whole, value.type, data, data_size, &widen_scratch);
                        record_status(data_match.match.status);
                    }
                    MatchField extra_field = MatchField::kNone;
                    if (!name_match.matched && !data_match.matched && !match_all)
                    {
                        const auto extra = [&](const std::wstring& text, MatchField field) {
                            const Match match = matcher.Find(text);
                            record_status(match.status);
                            extra_field = match.matched ? field : MatchField::kNone;
                        };
                        if (criteria.comment_text)
                        {
                            extra(criteria.comment_text(node, entry.source, &value.name, value.type, data_size), MatchField::kComment);
                        }
                        if (extra_field == MatchField::kNone && criteria.default_text)
                        {
                            for (const auto& text : criteria.default_text(path_text(), value.name))
                            {
                                extra(text, MatchField::kDefault);
                                if (extra_field != MatchField::kNone)
                                {
                                    break;
                                }
                            }
                        }
                        if (extra_field == MatchField::kNone)
                        {
                            return true;
                        }
                    }

                    Result result;
                    result.source = entry.source;
                    result.key_path = path_text();
                    result.raw_subkey = raw_subkey;
                    result.value_name = value.name;
                    result.observed_revision = enum_result.observed_revision;
                    result.type = value.type;
                    result.data_size = data_size;
                    result.kind = ResultKind::kValue;
                    if (enum_result.info_valid)
                    {
                        result.modified = enum_result.info.last_write;
                    }
                    const bool anomalous = !anomaly.empty();
                    result.data_state = anomalous || data_match.matched ? DataState::kLoaded : DataState::kNotLoaded;
                    result.data_text = anomalous ? std::move(anomaly) : std::move(data_match.data_text);
                    if (name_match.matched)
                    {
                        result.match_field = MatchField::kName;
                        result.match_start = static_cast<uint32_t>(name_match.start);
                        result.match_length = static_cast<uint32_t>(name_match.length);
                    }
                    else
                    {
                        result.match_field = anomalous || data_match.matched ? MatchField::kData : extra_field;
                        if (!anomalous && data_match.match.matched)
                        {
                            result.match_start = static_cast<uint32_t>(data_match.match.start);
                            result.match_length = static_cast<uint32_t>(data_match.match.length);
                        }
                    }

                    matched = true;
                    batch.push_back(std::move(result));
                    return batch.size() < kResultBatchSize || publish_batch(batch);
                };

                auto subkey_cb = [&](const std::wstring& name) -> bool {
                    if (should_stop())
                    {
                        return false;
                    }
                    // relative opens can follow a link cycle past the registry depth limit
                    if (entry.depth >= 512)
                    {
                        return false;
                    }
                    if (children.empty() && !resolved_path.empty())
                    {
                        for (auto ancestor = entry.ancestors.get(); ancestor; ancestor = ancestor->parent.get())
                        {
                            if (win32ui::EqualsInsensitive(ancestor->path, resolved_path))
                            {
                                return false;
                            }
                        }
                        entry.ancestors = std::make_shared<Ancestor>(std::move(resolved_path), std::move(entry.ancestors));
                    }
                    children.push_back({registry_path::ChildNode(node, name), entry.source, entry.depth + 1, entry.ancestors, enum_result.observed_revision});
                    return true;
                };

                win32ui::UniqueHKey opened;
                const bool enumerated = RegistryStore::EnumKeyStreaming(
                    node,
                    {.values = want_values, .data = want_data, .subkeys = want_subkeys, .ordered = false, .open_link = criteria.skip_links, .parent = entry.parent.get(), .keep_open = entry.depth + 1 < kCycleCheckDepth ? &opened : nullptr},
                    &enum_result,
                    want_values ? RegistryStore::ValueStreamCallback(value_cb) : RegistryStore::ValueStreamCallback(),
                    want_subkeys && entry.classes != ClassScan::kCheckMatch ? RegistryStore::SubkeyStreamCallback(subkey_cb) : RegistryStore::SubkeyStreamCallback(),
                    enum_max_data,
                    &scratch
                );
                // keys that deny access are skipped like regedit does, listed keys that no longer open (deleted, broken links, merged class views) hold nothing to search
                const LONG error = enum_result.error;
                const bool gone = entry.depth > 0 && (error == ERROR_FILE_NOT_FOUND || error == ERROR_PATH_NOT_FOUND || error == ERROR_KEY_DELETED);
                if ((!enumerated || error != ERROR_SUCCESS) && error != ERROR_ACCESS_DENIED && !gone)
                {
                    unread.fetch_add(1);
                }

                const std::wstring_view subkey = node.subkey;
                const std::wstring_view name = subkey.empty() ? std::wstring_view(path_text()) : subkey.substr(subkey.rfind(L'\\') + 1);
                std::wstring key_anomaly;
                if (key_anomalies)
                {
                    std::wstring store;
                    if (key_anomalies & kAnomalyVirtualStore)
                    {
                        const bool machine = node.root == HKEY_LOCAL_MACHINE;
                        const bool in_scope = machine && registry_path::HasComponentPrefix(node.subkey, L"SOFTWARE");
                        const bool copy = in_scope && !entry.no_store_copy && VirtualStoreCopy(node, &store);
                        const bool prune = !machine || (!node.subkey.empty() && !copy);
                        for (NodeTask& child : children)
                        {
                            child.no_store_copy = prune;
                        }
                        if (copy)
                        {
                            key_anomaly = util::TrLabel(L"Virtual store copy", store);
                        }
                    }
                    const std::wstring name_anomaly = NameAnomaly(key_anomalies, name);
                    const bool empty_source = watch_links && !enum_result.info.subkey_count && !enum_result.info.value_count;
                    std::wstring target;
                    if (!name_anomaly.empty())
                    {
                        key_anomaly = name_anomaly;
                    }
                    else if ((key_anomalies & kAnomalyBrokenLink) && (!enumerated || saw_link || empty_source) && RegistryStore::IsBrokenLink(node, &target))
                    {
                        key_anomaly = util::TrLabel(L"Link target missing", registry_path::DisplayName(target));
                    }
                }
                const bool key_wanted = criteria.anomalies ? !key_anomaly.empty() : enumerated && enum_result.info_valid;
                if (key_wanted && (criteria.search_keys || criteria.comment_text || match_all) && is_key_in_range())
                {
                    Match key_match;
                    if (criteria.search_keys && !match_all)
                    {
                        key_match = name.find(L'\0') == std::wstring_view::npos ? matcher.Find(name) : matcher.Find(registry_path::DisplayName(name));
                        record_status(key_match.status);
                    }
                    Match comment_match;
                    if (!key_match.matched && criteria.comment_text && !match_all)
                    {
                        comment_match = matcher.Find(criteria.comment_text(node, entry.source, nullptr, 0, 0));
                        record_status(comment_match.status);
                    }
                    if (key_match.matched || comment_match.matched || match_all)
                    {
                        Result result;
                        result.source = entry.source;
                        result.key_path = path_text();
                        result.raw_subkey = raw_subkey;
                        result.kind = ResultKind::kKey;
                        result.observed_revision = entry.observed_revision;
                        result.data_state = DataState::kNotApplicable;
                        result.data_text = std::move(key_anomaly);
                        result.modified = enum_result.info_valid ? enum_result.info.last_write : FILETIME{};
                        const size_t path_start =
                            result.key_path.size() >= name.size() ? result.key_path.size() - name.size() : 0;
                        result.match_field = key_match.matched ? MatchField::kPath : comment_match.matched ? MatchField::kComment
                                                                                                           : MatchField::kData;
                        result.match_start = key_match.matched ? static_cast<uint32_t>(path_start + key_match.start) : 0u;
                        result.match_length = static_cast<uint32_t>(key_match.length);

                        matched = true;
                        batch.push_back(std::move(result));
                        if (batch.size() >= kResultBatchSize && !publish_batch(batch))
                        {
                            break;
                        }
                    }
                }

                if (opened && !children.empty())
                {
                    const auto parent = std::make_shared<const win32ui::UniqueHKey>(std::move(opened));
                    for (auto& child : children)
                    {
                        child.parent = parent;
                    }
                }
                if (shared)
                {
                    const bool split = !enumerated || entry.depth + 1 == kCycleCheckDepth;
                    if (!split)
                    {
                        for (auto& child : children)
                        {
                            child.classes = ClassScan::kBackingStore;
                        }
                    }
                    if (matched || split)
                    {
                        children.push_back({MergedClass(node), entry.source, entry.depth - 2, {}, entry.observed_revision, false, split ? ClassScan::kNormal : ClassScan::kCheckMatch});
                    }
                }
                if (share_classes && enumerated && !should_stop() &&
                    (entry.classes == ClassScan::kMergeChildren || (node.root == HKEY_CLASSES_ROOT && node.subkey.empty()) ||
                     ((node.root == HKEY_LOCAL_MACHINE || node.root == HKEY_CURRENT_USER) && entry.depth == 2 && win32ui::EqualsInsensitive(node.subkey, kClasses))))
                {
                    const auto relative = node.root == HKEY_CLASSES_ROOT ? node.subkey : MergedClass(node).subkey;
                    std::unique_lock lock(mutex);
                    auto& group = pending[relative];
                    group.nodes.insert(group.nodes.end(), std::make_move_iterator(children.begin()), std::make_move_iterator(children.end()));
                    if (++group.lists < 3)
                    {
                        continue;
                    }
                    children = std::move(group.nodes);
                    pending.erase(relative);
                    lock.unlock();
                    MergeClassChildren(children);
                }
                if (!should_stop() && want_subkeys && !children.empty())
                {
                    std::lock_guard<std::mutex> lock(mutex);
                    stack.insert(stack.end(), std::make_move_iterator(children.rbegin()), std::make_move_iterator(children.rend()));
                    total_keys.fetch_add(static_cast<uint64_t>(children.size()));
                    cv.notify_all();
                }
            }

            publish_batch(batch);
            flush_progress(false);
        }

        publish_batch(batch);
        flush_progress(true);
    };

    const unsigned int local_limit = share_classes && sizeof(void*) == 8 ? 12u : 4u;
    const unsigned int recursive_limit = criteria.remote ? 2u : local_limit;
    const unsigned int worker_count =
        std::clamp(std::thread::hardware_concurrency(), 1u, criteria.recursive ? recursive_limit : 1u);

    const auto guarded_worker = [&]() {
        try
        {
            worker();
        }
        catch (...)
        {
            worst_status.store(static_cast<int>(regex::Status::kFailed));
            request_stop();
        }
    };
    std::vector<std::thread> workers;
    workers.reserve(worker_count - 1);
    for (unsigned int i = 1; i < worker_count; ++i)
    {
        try
        {
            win32ui::NameThread(workers.emplace_back(guarded_worker).native_handle(), L"SearchWorkerThread");
        }
        catch (const std::exception&)
        {
            break;
        }
    }
    guarded_worker();
    for (auto& thread : workers)
    {
        thread.join();
    }

    report_progress(true);
    *status = static_cast<regex::Status>(worst_status.load());
    *unread_keys = unread.load();
}

} // namespace regkit::search
