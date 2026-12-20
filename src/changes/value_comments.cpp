// Copyright (C) 2026 nohuto
// SPDX-License-Identifier: AGPL-3.0-or-later

#include "changes/value_comments.h"

#include "registry/registry_path.h"
#include "registry/value_format.h"
#include "win32/file_text.h"
#include "win32/translation.h"

#include <win32ui/json/reader.h>
#include <win32ui/json/writer.h>
#include <win32ui/system/file_io.h>
#include <win32ui/system/strings.h>

#include <algorithm>
#include <tuple>
#include <unordered_set>
#include <utility>

namespace regkit::changes
{

namespace
{

constexpr wchar_t kFormat[] = L"regkit-comments";

std::wstring NormalizeKeyPath(std::wstring path)
{
    while (!path.empty() && path.back() == L'\\')
    {
        path.pop_back();
    }
    return path;
}

std::wstring KeyIdentity(std::wstring_view source, std::wstring_view path)
{
    return std::to_wstring(source.size()) + L':' + win32ui::ToLower(source) + win32ui::ToLower(path);
}

std::wstring ConditionKey(const CommentRule& rule)
{
    return (rule.key ? L"k\t" : L"v\t") + std::to_wstring(rule.name.size()) + L':' + win32ui::ToLower(rule.name) + L'\t' +
           (rule.type ? std::to_wstring(*rule.type) : L"*") + L'\t' +
           (rule.data_size ? std::to_wstring(*rule.data_size) : L"*") + L'\t' +
           std::to_wstring(static_cast<int>(rule.key_scope)) + L'\t' + KeyIdentity(rule.source, NormalizeKeyPath(rule.key_path));
}

bool KeyMatches(const CommentRule& rule, const CommentTarget& target)
{
    switch (rule.key_scope)
    {
    case CommentKeyScope::kExact:
        return win32ui::EqualsInsensitive(target.source, rule.source) && win32ui::EqualsInsensitive(target.path, rule.key_path);
    case CommentKeyScope::kRecursive:
        return registry_path::HasComponentPrefix(registry_path::DisplayName(target.mounted_path.empty() ? target.path : target.mounted_path), rule.key_path);
    default:
        return true;
    }
}

bool Matches(const CommentRule& rule, const CommentTarget& target)
{
    return (!rule.type || *rule.type == target.type) && (!rule.data_size || *rule.data_size == target.data_size) &&
           KeyMatches(rule, target);
}

auto Specificity(const CommentRule& rule)
{
    const int scope = rule.key_scope == CommentKeyScope::kExact       ? 3
                      : rule.key_scope == CommentKeyScope::kRecursive ? 2
                                                                      : 1;
    const size_t depth = rule.key_scope == CommentKeyScope::kRecursive ? rule.key_path.size() : 0;
    return std::tuple(scope, depth, static_cast<int>(rule.type.has_value()) + static_cast<int>(rule.data_size.has_value()));
}

bool ReadType(win32ui::JsonReader& reader, std::optional<DWORD>* type)
{
    if (reader.Next() == L'"')
    {
        std::wstring name;
        if (!reader.String(&name, 64))
        {
            return false;
        }
        for (const auto& label : value_format::TypeLabels())
        {
            if (win32ui::EqualsInsensitive(name, label.name))
            {
                *type = label.type;
                return true;
            }
        }
        return reader.Fail(util::Tr(L"A comment has an unknown registry type."));
    }
    uint64_t value = 0;
    if (!reader.Unsigned(&value))
    {
        return false;
    }
    if (value > MAXDWORD)
    {
        return reader.Fail(util::Tr(L"A comment type is out of range."));
    }
    *type = static_cast<DWORD>(value);
    return true;
}

bool ReadRule(win32ui::JsonReader& reader, CommentRule* rule)
{
    unsigned seen = 0;
    const auto claim = [&](unsigned bit) {
        const bool first = (seen & bit) == 0;
        seen |= bit;
        return first || reader.Fail(util::Tr(L"A comment contains a duplicate member."));
    };
    const bool read = reader.Object([&](const std::wstring& member) {
        if (member == L"name")
        {
            return claim(1) && reader.String(&rule->name, util::kMaxCommentPathLength);
        }
        if (member == L"text")
        {
            return claim(2) && reader.String(&rule->text, util::kMaxCommentTextLength);
        }
        if (member == L"type")
        {
            return claim(4) && ReadType(reader, &rule->type);
        }
        if (member == L"size")
        {
            uint64_t size = 0;
            return claim(8) && reader.Unsigned(&size) && (rule->data_size = size, true);
        }
        if (member == L"source")
        {
            return claim(32) && reader.String(&rule->source, util::kMaxCommentPathLength);
        }
        if (member == L"key" || member == L"tree")
        {
            rule->key_scope = member == L"key" ? CommentKeyScope::kExact : CommentKeyScope::kRecursive;
            return claim(16) && reader.String(&rule->key_path, util::kMaxCommentPathLength);
        }
        return reader.Fail(util::Tr(L"A comment contains an unknown member."));
    });
    if (!read || ((seen & 2) == 0 && !reader.Fail(util::Tr(L"A comment is missing its text."))))
    {
        return false;
    }
    if ((seen & 32) && rule->key_scope != CommentKeyScope::kExact)
    {
        return reader.Fail(util::Tr(L"A comment source requires an exact key."));
    }
    rule->key_path = NormalizeKeyPath(std::move(rule->key_path));
    if ((seen & 16) && rule->key_path.empty() && !rule->source.starts_with(L"offline:"))
    {
        return reader.Fail(util::Tr(L"A comment has an empty key."));
    }
    rule->key = (seen & 1) == 0;
    return !rule->key || ((seen & 12) == 0 && rule->key_scope == CommentKeyScope::kExact) ||
           reader.Fail(util::Tr(L"A key comment needs a key and can't have a name, type, size or tree."));
}
} // namespace

CommentTarget::CommentTarget(std::wstring key_path, std::wstring value_name, DWORD value_type, uint64_t size, bool is_key, const CommentRoot& root)
    : path(std::move(key_path)), name(std::move(value_name)), type(value_type), data_size(size), key(is_key), source(root.source)
{
    if (!root.mount.empty())
    {
        mounted_path = registry_path::JoinSubkey(root.mount, path);
    }
}

bool CommentTarget::Owns(const CommentRule& rule) const
{
    if (rule.key_scope != CommentKeyScope::kExact || !win32ui::EqualsInsensitive(rule.source, source))
    {
        return false;
    }
    return key ? registry_path::HasComponentPrefix(rule.key_path, path)
               : !rule.key && win32ui::EqualsInsensitive(rule.key_path, path) && win32ui::EqualsInsensitive(rule.name, name);
}

bool LoadComments(const std::wstring& path, std::vector<CommentRule>* rules, std::wstring* error)
{
    std::wstring content;
    return util::ReadStateFile(path, &content, error, util::kMaxCommentFileBytes) && (content.empty() || ParseComments(content, rules, error));
}

bool ValueComments::Save(const std::wstring& path) const
{
    const auto bytes = win32ui::WideToUtf8(SerializeComments(*this));
    return !path.empty() && bytes && bytes->size() <= util::kMaxCommentFileBytes && win32ui::WriteFileAtomic(path.c_str(), *bytes) == ERROR_SUCCESS;
}

void ValueComments::Merge(const std::vector<CommentRule>& rules)
{
    rules_.insert(rules_.end(), rules.begin(), rules.end());
    std::unordered_set<std::wstring> seen;
    std::vector<CommentRule> unique;
    for (auto rule = rules_.rbegin(); rule != rules_.rend(); ++rule)
    {
        rule->key_path = NormalizeKeyPath(std::move(rule->key_path));
        if (seen.insert(ConditionKey(*rule)).second)
        {
            unique.push_back(std::move(*rule));
        }
    }
    rules_.assign(std::make_move_iterator(unique.rbegin()), std::make_move_iterator(unique.rend()));
    Reindex();
}

void ValueComments::ApplyChanges(const ValueComments& before, const ValueComments& after, std::span<const CommentTarget> replaced)
{
    const auto reset = [&](const CommentRule& rule) {
        return std::ranges::any_of(replaced, [&](const CommentTarget& target) { return target.Owns(rule); });
    };
    std::unordered_map<std::wstring, std::wstring_view> previous;
    for (const CommentRule& rule : before.rules_)
    {
        if (!reset(rule))
        {
            previous.emplace(ConditionKey(rule), rule.text);
        }
    }
    std::vector<CommentRule> updates;
    for (const CommentRule& rule : after.rules_)
    {
        const auto found = previous.find(ConditionKey(rule));
        if (found == previous.end() || found->second != rule.text)
        {
            updates.push_back(rule);
        }
        if (found != previous.end())
        {
            previous.erase(found);
        }
    }
    std::erase_if(rules_, [&](const CommentRule& rule) { return reset(rule) || previous.contains(ConditionKey(rule)); });
    Merge(updates);
}

const CommentRule* ValueComments::Match(const CommentTarget& target) const
{
    if (target.key)
    {
        const auto match = key_index_.find(KeyIdentity(target.source, NormalizeKeyPath(target.path)));
        return match == key_index_.end() ? nullptr : &rules_[match->second];
    }
    const auto candidates = index_.find(win32ui::ToLower(target.name));
    if (candidates == index_.end())
    {
        return nullptr;
    }
    const CommentRule* best = nullptr;
    for (const size_t index : candidates->second)
    {
        const CommentRule& rule = rules_[index];
        if (Matches(rule, target) && (!best || Specificity(rule) >= Specificity(*best)))
        {
            best = &rule;
        }
    }
    return best;
}

void ValueComments::Erase(const CommentRule& rule)
{
    const std::wstring key = ConditionKey(rule);
    std::erase_if(rules_, [&](const CommentRule& existing) { return ConditionKey(existing) == key; });
    Reindex();
}

const std::vector<CommentRule>& ValueComments::rules() const noexcept
{
    return rules_;
}

void ValueComments::Reindex()
{
    index_.clear();
    key_index_.clear();
    for (size_t index = 0; index < rules_.size(); ++index)
    {
        if (rules_[index].key)
        {
            key_index_[KeyIdentity(rules_[index].source, rules_[index].key_path)] = index;
        }
        else
        {
            index_[win32ui::ToLower(rules_[index].name)].push_back(index);
        }
    }
}

bool ParseComments(std::wstring_view content, std::vector<CommentRule>* out, std::wstring* error)
{
    std::vector<CommentRule> rules;
    win32ui::JsonReader reader(content, error, 4);
    bool format = false;
    const bool read = reader.Object([&](const std::wstring& member) {
        if (member == L"format")
        {
            std::wstring value;
            format = reader.String(&value, 64) && value == kFormat;
            return format || reader.Fail(util::Tr(L"The file isn't a RegKit comments file."));
        }
        if (member == L"comments")
        {
            return reader.Array([&] { return ReadRule(reader, &rules.emplace_back()); });
        }
        return reader.Fail(util::Tr(L"The file contains an unknown member."));
    });
    if (!read || !reader.End() || (!format && !reader.Fail(util::Tr(L"The file isn't a RegKit comments file."))))
    {
        return false;
    }
    for (CommentRule& rule : rules)
    {
        if (win32ui::IsBlank(rule.text))
        {
            rule.text.clear();
        }
    }
    *out = std::move(rules);
    return true;
}

bool ValidateCatalog(const std::vector<CommentRule>& rules)
{
    for (size_t left = 0; left < rules.size(); ++left)
    {
        const CommentRule& rule = rules[left];
        if (win32ui::IsBlank(rule.text))
        {
            return false;
        }
        for (size_t right = left + 1; right < rules.size(); ++right)
        {
            const CommentRule& other = rules[right];
            if (rule.key == other.key && win32ui::EqualsInsensitive(rule.source, other.source) && win32ui::EqualsInsensitive(rule.name, other.name) &&
                Specificity(rule) == Specificity(other) && (!rule.type || !other.type || rule.type == other.type) &&
                (!rule.data_size || !other.data_size || rule.data_size == other.data_size) &&
                (rule.key_scope == CommentKeyScope::kAny || win32ui::EqualsInsensitive(rule.key_path, other.key_path)))
            {
                return false;
            }
        }
    }
    return true;
}

std::wstring SerializeComments(const ValueComments& comments)
{
    win32ui::JsonWriter writer;
    writer.BeginObject();
    writer.String(L"format", kFormat);
    writer.BeginArray(L"comments");
    for (const CommentRule& rule : comments.rules())
    {
        writer.BeginObject();
        if (!rule.key)
        {
            writer.String(L"name", rule.name);
        }
        if (rule.type && *rule.type <= REG_QWORD)
        {
            writer.String(L"type", value_format::TypeName(*rule.type));
        }
        else if (rule.type)
        {
            writer.Unsigned(L"type", *rule.type);
        }
        if (rule.data_size)
        {
            writer.Unsigned(L"size", *rule.data_size);
        }
        if (rule.key_scope != CommentKeyScope::kAny)
        {
            writer.String(rule.key_scope == CommentKeyScope::kExact ? L"key" : L"tree", rule.key_path);
        }
        if (!rule.source.empty())
        {
            writer.String(L"source", rule.source);
        }
        writer.String(L"text", rule.text);
        writer.End();
    }
    writer.End();
    writer.End();
    return writer.Take();
}

CommentRule ValueRule(const CommentTarget& target)
{
    CommentRule rule;
    rule.key = target.key;
    rule.name = target.key ? std::wstring() : target.name;
    rule.type = target.key ? std::nullopt : std::optional<DWORD>(target.type);
    rule.key_scope = CommentKeyScope::kExact;
    rule.key_path = NormalizeKeyPath(target.path);
    rule.source = target.source;
    return rule;
}

ResolvedComment ResolveComment(const ValueComments& user, const ValueComments& defaults, const CommentTarget& target)
{
    if (const auto* rule = user.Match(target))
    {
        return {true, *rule};
    }
    if (const auto* rule = defaults.Match(target))
    {
        return {false, *rule};
    }
    return {};
}

} // namespace regkit::changes
