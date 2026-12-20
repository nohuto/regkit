// Copyright (C) 2026 nohuto
// SPDX-License-Identifier: AGPL-3.0-or-later

#pragma once

#include <windows.h>

#include <cstdint>
#include <optional>
#include <span>
#include <string>
#include <string_view>
#include <unordered_map>
#include <vector>

namespace regkit::changes
{

enum class CommentKeyScope
{
    kAny,
    kExact,
    kRecursive,
};

struct CommentRule
{
    std::wstring name;
    std::optional<DWORD> type;
    std::optional<uint64_t> data_size;
    CommentKeyScope key_scope = CommentKeyScope::kAny;
    std::wstring key_path;
    std::wstring text;
    bool key = false;
    std::wstring source;
};

struct CommentRoot
{
    std::wstring source;
    std::wstring mount;
};

struct CommentTarget
{
    CommentTarget(std::wstring key_path, std::wstring value_name, DWORD value_type, uint64_t size, bool is_key, const CommentRoot& root);
    bool Owns(const CommentRule& rule) const;

    std::wstring path;
    std::wstring mounted_path;
    std::wstring name;
    DWORD type = 0;
    uint64_t data_size = 0;
    bool key = false;
    std::wstring source;
};

struct ResolvedComment
{
    bool user = false;
    CommentRule rule;
};

class ValueComments
{
  public:
    bool Save(const std::wstring& path) const;
    void Merge(const std::vector<CommentRule>& rules);
    void ApplyChanges(const ValueComments& before, const ValueComments& after, std::span<const CommentTarget> replaced);
    const CommentRule* Match(const CommentTarget& target) const;
    void Erase(const CommentRule& rule);
    const std::vector<CommentRule>& rules() const noexcept;

    bool HasKeyRules() const noexcept
    {
        return !key_index_.empty();
    }

  private:
    void Reindex();

    std::vector<CommentRule> rules_;
    std::unordered_map<std::wstring, std::vector<size_t>> index_;
    std::unordered_map<std::wstring, size_t> key_index_;
};

bool LoadComments(const std::wstring& path, std::vector<CommentRule>* rules, std::wstring* error = nullptr);
bool ParseComments(std::wstring_view content, std::vector<CommentRule>* out, std::wstring* error = nullptr);
bool ValidateCatalog(const std::vector<CommentRule>& rules);
std::wstring SerializeComments(const ValueComments& comments);
CommentRule ValueRule(const CommentTarget& target);
ResolvedComment ResolveComment(const ValueComments& user, const ValueComments& defaults, const CommentTarget& target);

} // namespace regkit::changes
