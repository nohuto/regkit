// Copyright (C) 2026 nohuto
// SPDX-License-Identifier: AGPL-3.0-or-later

#include "search/regex.h"

#include "win32/translation.h"

#include <win32ui/system/strings.h>

#include <pcre2.h>

#include <algorithm>
#include <memory>
#include <utility>
#include <vector>

namespace regkit::search::regex
{

namespace
{

PCRE2_SPTR16 Units(const wchar_t* text)
{
    static const wchar_t kEmpty[] = L"";
    return reinterpret_cast<PCRE2_SPTR16>(text ? text : kEmpty);
}

std::wstring ErrorMessage(int code)
{
    wchar_t buffer[256] = {};
    const int length = pcre2_get_error_message_16(code, reinterpret_cast<PCRE2_UCHAR16*>(buffer), std::size(buffer));
    return length > 0 ? std::wstring(buffer, static_cast<size_t>(length)) : std::wstring();
}

Status MapError(int code)
{
    switch (code)
    {
    case PCRE2_ERROR_NOMATCH:
    case PCRE2_ERROR_PARTIAL:
        return Status::kNoMatch;
    case PCRE2_ERROR_MATCHLIMIT:
    case PCRE2_ERROR_DEPTHLIMIT:
    case PCRE2_ERROR_HEAPLIMIT:
    case PCRE2_ERROR_NOMEMORY:
        return Status::kLimit;
    case PCRE2_ERROR_UTF16_ERR1:
    case PCRE2_ERROR_UTF16_ERR2:
    case PCRE2_ERROR_UTF16_ERR3:
    case PCRE2_ERROR_BADUTFOFFSET:
        return Status::kInvalidSubject;
    default:
        break;
    }
    return Status::kFailed;
}

size_t FailedScan(std::wstring_view item)
{
    if (item.starts_with(L"(?P=") || (item.size() > 1 && item.front() == L'\\' && std::wstring_view(L"Xgk123456789").find(item[1]) != item.npos))
    {
        return item.npos;
    }
    if (item.find(L'{') == item.npos)
    {
        return 0;
    }
    // a failed atom can consume its mandatory repetitions without reaching another callout
    size_t end = item.front() == L'\\' ? 2 : 1;
    if (item.front() == L'[')
    {
        end = item.rfind(L']') + 1;
    }
    else if (item.starts_with(L"\\x{") || item.starts_with(L"\\o{"))
    {
        end = item.find(L'}') + 1;
    }
    for (size_t pos = item.find_first_of(L"{#", end); pos != item.npos; pos = item.find_first_of(L"{#", pos + 1))
    {
        if (item[pos] == L'#')
        {
            pos = item.find(item.substr(0, pos).ends_with(L"(?") ? L')' : L'\n', pos);
            if (pos == item.npos)
            {
                break;
            }
            continue;
        }
        const auto limit = item.find_first_of(L",}", pos + 1);
        if (limit == item.npos)
        {
            break;
        }
        if (const auto count = win32ui::ParseUnsigned(item.substr(pos + 1, limit - pos - 1)))
        {
            return static_cast<size_t>(*count);
        }
    }
    return 0;
}

} // namespace

struct Pattern
{
    std::unique_ptr<pcre2_code_16, decltype(&pcre2_code_free_16)> code;
    bool whole;
    std::vector<size_t> retry_units;
};

struct SessionState
{
    pcre2_match_data_16* data = nullptr;
    pcre2_match_context_16* context = nullptr;
    const std::atomic_bool* cancel = nullptr;
    const Pattern* pattern = nullptr;

    struct
    {
        uint64_t steps = 0;
        size_t position = 0;
        size_t retry_units = 0;
    } budget;

    ~SessionState()
    {
        pcre2_match_data_free_16(data);
        pcre2_match_context_free_16(context);
    }
};

PatternRef Compile(const std::wstring& pattern, const Options& options, Error* error)
{
    if (error)
    {
        *error = Error();
    }
    if (pattern.empty())
    {
        return nullptr;
    }
    pcre2_compile_context_16* compile_context = pcre2_compile_context_create_16(nullptr);
    if (!compile_context)
    {
        return nullptr;
    }
    pcre2_set_max_pattern_length_16(compile_context, kMaxPatternLength);
    pcre2_set_parens_nest_limit_16(compile_context, kParensNestLimit);

    uint32_t compile_options = PCRE2_UTF | PCRE2_UCP | PCRE2_MATCH_INVALID_UTF | PCRE2_NEVER_BACKSLASH_C | PCRE2_AUTO_CALLOUT;
    if (options.ignore_case)
    {
        compile_options |= PCRE2_CASELESS;
    }
    if (options.whole)
    {
        compile_options |= PCRE2_ANCHORED | PCRE2_ENDANCHORED;
    }

    int code = 0;
    PCRE2_SIZE offset = 0;
    std::unique_ptr<pcre2_code_16, decltype(&pcre2_code_free_16)> compiled(
        pcre2_compile_16(Units(pattern.c_str()), pattern.size(), compile_options, &code, &offset, compile_context),
        pcre2_code_free_16
    );
    pcre2_compile_context_free_16(compile_context);
    if (!compiled)
    {
        if (error)
        {
            error->code = code;
            error->offset = offset;
            error->message = ErrorMessage(code);
        }
        return nullptr;
    }
    std::vector<size_t> retry_units(pattern.size() + 1);
    std::pair<std::wstring_view, std::vector<size_t>&> items(pattern, retry_units);
    auto record = [](pcre2_callout_enumerate_block_16* block, void* context) {
        auto& [text, units] = *static_cast<decltype(items)*>(context);
        units[block->pattern_position] = FailedScan(text.substr(block->pattern_position, block->next_item_length));
        return 0;
    };
    pcre2_callout_enumerate_16(compiled.get(), record, &items);
    return std::make_shared<const Pattern>(std::move(compiled), options.whole, std::move(retry_units));
}

Session::Session() noexcept = default;

Session::Session(PatternRef pattern, const std::atomic_bool* cancel)
    : pattern_(std::move(pattern))
{
    if (!pattern_)
    {
        return;
    }
    auto state = std::make_unique<SessionState>();
    state->data = pcre2_match_data_create_from_pattern_16(pattern_->code.get(), nullptr);
    state->context = pcre2_match_context_create_16(nullptr);
    if (!state->data || !state->context)
    {
        pattern_.reset();
        return;
    }
    pcre2_set_match_limit_16(state->context, kMatchLimit);
    pcre2_set_depth_limit_16(state->context, kDepthLimit);
    pcre2_set_heap_limit_16(state->context, static_cast<uint32_t>(kHeapLimitKib));
    state->cancel = cancel;
    state->pattern = pattern_.get();
    auto check = [](pcre2_callout_block_16* block, void* context) {
        auto& current = *static_cast<SessionState*>(context);
        auto& budget = current.budget;
        const bool retried = block->callout_flags != 0 || block->current_position < budget.position;
        const size_t scanned = retried ? std::min(block->subject_length, budget.retry_units) : block->current_position - budget.position;
        budget.steps += scanned / 256;
        budget.position = block->current_position;
        budget.retry_units = current.pattern->retry_units[block->pattern_position];
        if ((current.cancel && current.cancel->load()) || ++budget.steps > kMatchLimit)
        {
            return PCRE2_ERROR_MATCHLIMIT;
        }
        return 0;
    };
    pcre2_set_callout_16(state->context, check, state.get());
    state_ = std::move(state);
}

Session::~Session() = default;
Session::Session(Session&&) noexcept = default;
Session& Session::operator=(Session&&) noexcept = default;

bool Session::valid() const noexcept
{
    return pattern_ && state_;
}

Found Session::Find(std::wstring_view subject) const
{
    Found found;
    if (!valid())
    {
        found.status = Status::kFailed;
        return found;
    }
    state_->budget = {};
    const int rc =
        pcre2_match_16(pattern_->code.get(), Units(subject.data()), subject.size(), 0, 0, state_->data, state_->context);
    if (rc < 0)
    {
        found.status = MapError(rc);
        return found;
    }
    const PCRE2_SIZE* output = pcre2_get_ovector_pointer_16(state_->data);
    found.status = Status::kMatch;
    found.start = output[0];
    found.length = output[1] - output[0];
    return found;
}

Status Session::Replace(std::wstring_view subject, const std::wstring& replacement, std::wstring* out) const
{
    if (!valid() || !out)
    {
        return Status::kFailed;
    }
    uint32_t options = PCRE2_SUBSTITUTE_OVERFLOW_LENGTH | PCRE2_SUBSTITUTE_UNSET_EMPTY;
    if (!pattern_->whole)
    {
        options |= PCRE2_SUBSTITUTE_GLOBAL;
    }
    std::wstring buffer(std::min(subject.size() + replacement.size() + 32, kMaxReplaceLength + 1), L'\0');
    state_->budget = {};
    for (int attempt = 0; attempt < 2; ++attempt)
    {
        PCRE2_SIZE length = buffer.size();
        const int rc = pcre2_substitute_16(
            pattern_->code.get(),
            Units(subject.data()),
            subject.size(),
            0,
            options,
            state_->data,
            state_->context,
            Units(replacement.c_str()),
            replacement.size(),
            reinterpret_cast<PCRE2_UCHAR16*>(buffer.data()),
            &length
        );
        if (rc >= 0)
        {
            if (rc == 0)
            {
                return Status::kNoMatch;
            }
            if (length > kMaxReplaceLength)
            {
                return Status::kLimit;
            }
            buffer.resize(length);
            *out = std::move(buffer);
            return Status::kMatch;
        }
        if (rc != PCRE2_ERROR_NOMEMORY || attempt != 0)
        {
            return MapError(rc);
        }
        if (length > kMaxReplaceLength)
        {
            return Status::kLimit;
        }
        buffer.assign(length, L'\0');
    }
    return Status::kFailed;
}

std::wstring StatusText(Status status)
{
    switch (status)
    {
    case Status::kLimit:
        return util::Tr(L"The pattern needed too many steps or too much memory.");
    case Status::kInvalidSubject:
        return util::Tr(L"The text isn't valid UTF-16.");
    case Status::kFailed:
        return util::Tr(L"The pattern couldn't be applied.");
    default:
        break;
    }
    return std::wstring();
}

std::wstring ErrorText(const Error& error)
{
    if (error.message.empty())
    {
        return util::Tr(L"The find text isn't a valid regular expression.");
    }
    return util::TrDetail(L"The find text isn't a valid regular expression.", util::TrLabel(L"Position", std::to_wstring(error.offset + 1)) + L"\n" + error.message);
}

} // namespace regkit::search::regex
