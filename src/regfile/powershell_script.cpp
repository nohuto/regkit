// Copyright (C) 2026 nohuto
// SPDX-License-Identifier: AGPL-3.0-or-later

#include "regfile/reg_file.h"
#include "regfile/script_convert.h"
#include "registry/value_format.h"
#include "win32/translation.h"

#include <win32ui/system/strings.h>

#include <algorithm>
#include <climits>
#include <cwchar>
#include <cwctype>
#include <initializer_list>
#include <iterator>
#include <memory>
#include <new>
#include <span>
#include <unordered_map>
#include <utility>

namespace regkit::regfile
{
namespace
{

constexpr size_t kMaxInterpolated = 16 << 20;
constexpr wchar_t kNativeHelper[] =
    L"Add-Type -Namespace RegKit -Name Native -MemberDefinition '[DllImport(\"advapi32.dll\", CharSet = CharSet.Unicode)] "
    L"static extern int RegSetValueExW(Microsoft.Win32.SafeHandles.SafeRegistryHandle key, string name, int reserved, int type, byte[] data, int size); "
    L"public static void SetValue(Microsoft.Win32.RegistryKey key, string name, int type, byte[] data) { int status = "
    L"RegSetValueExW(key.Handle, name, 0, type, data, data.Length); if (status != 0) throw new System.ComponentModel.Win32Exception(status); }'";

struct RootProperty
{
    const wchar_t* root;
    const wchar_t* property;
};

constexpr RootProperty kRoots[] = {
    {L"HKEY_CLASSES_ROOT", L"ClassesRoot"},
    {L"HKEY_CURRENT_USER", L"CurrentUser"},
    {L"HKEY_LOCAL_MACHINE", L"LocalMachine"},
    {L"HKEY_USERS", L"Users"},
    {L"HKEY_CURRENT_CONFIG", L"CurrentConfig"},
};

struct ParseError
{
    size_t line;
    std::wstring message;
};

bool IsSingleQuote(wchar_t character)
{
    return character == L'\'' || (character >= 0x2018 && character <= 0x201B);
}

bool IsDoubleQuote(wchar_t character)
{
    return character == L'"' || (character >= 0x201C && character <= 0x201E);
}

bool IsIdentifier(wchar_t character)
{
    return iswalnum(character) || character == L'_';
}

struct Token
{
    enum class Kind
    {
        kEnd,
        kNewline,
        kString,
        kNumber,
        kVariable,
        kParameter,
        kType,
        kWord,
        kPunct,
    };
    Kind kind = Kind::kEnd;
    std::wstring text;
    std::vector<std::pair<bool, std::wstring>> parts;
    long long number = 0;
    bool wide = false;
    size_t line = 0;
};

using Kind = Token::Kind;

struct Item
{
    enum class Type
    {
        kNull,
        kString,
        kNumber,
        kList,
        kKey,
    };
    Type type = Type::kNull;
    std::wstring text;
    long long number = 0;
    bool wide = false;
    bool read_only = false;
    std::shared_ptr<bool> closed;
    std::wstring cast;
    std::vector<Item> items;

    size_t Storage() const
    {
        size_t bytes = items.size() * sizeof(Item) + text.size() * sizeof(wchar_t);
        for (const Item& item : items)
        {
            bytes += item.text.size() * sizeof(wchar_t);
        }
        return bytes;
    }
};

std::wstring VariableName(std::wstring_view text, size_t* position, size_t line)
{
    const size_t start = *position;
    if (start < text.size() && text[start] == L'{')
    {
        const size_t close = text.find(L'}', start + 1);
        if (close == std::wstring_view::npos)
        {
            throw ParseError{line, util::Tr(L"Unterminated variable name.")};
        }
        *position = close + 1;
        return std::wstring(text.substr(start + 1, close - start - 1));
    }
    size_t end = start;
    while (end < text.size() && (IsIdentifier(text[end]) || (text[end] == L':' && end + 1 < text.size() && IsIdentifier(text[end + 1]))))
    {
        ++end;
    }
    *position = end;
    return std::wstring(text.substr(start, end - start));
}

std::vector<std::pair<bool, std::wstring>> ExpandableParts(std::wstring_view body, size_t line)
{
    std::vector<std::pair<bool, std::wstring>> parts(1);
    for (size_t index = 0; index < body.size(); ++index)
    {
        const wchar_t character = body[index];
        if (character == L'`' && index + 1 < body.size())
        {
            const wchar_t next = body[++index];
            const std::wstring_view codes = L"0abefnrtv";
            const std::wstring_view values(L"\0\a\b\x1b\f\n\r\t\v", 9);
            const size_t code = codes.find(next);
            parts.back().second.push_back(code == std::wstring_view::npos ? next : values[code]);
        }
        else if (character == L'$' && index + 1 < body.size() && body[index + 1] == L'(')
        {
            throw ParseError{line, util::Tr(L"Subexpressions aren't supported.")};
        }
        else if (character == L'$' && index + 1 < body.size() && (IsIdentifier(body[index + 1]) || body[index + 1] == L'{'))
        {
            size_t end = index + 1;
            parts.emplace_back(true, VariableName(body, &end, line));
            parts.emplace_back();
            index = end - 1;
        }
        else
        {
            parts.back().second.push_back(character);
        }
    }
    return parts;
}

std::vector<Token> Tokenize(std::wstring_view text, const std::atomic_bool* cancel)
{
    std::vector<Token> tokens;
    size_t index = 0;
    size_t line = 1;
    int depth = 0;
    size_t last_end = std::wstring_view::npos;
    bool member = false;
    auto at = [&](size_t position) { return position < text.size() ? text[position] : L'\0'; };
    auto fail = [&](const std::wstring& message) { throw ParseError{line, message}; };
    auto push = [&](Kind kind, std::wstring value) -> Token& {
        // byte arrays can exhaust the 32 bit address space before the first write
        if constexpr (sizeof(void*) == 4)
        {
            if (tokens.size() >= kMaxRetained / sizeof(Token))
            {
                fail(util::Tr(L"Input is too large to decode."));
            }
        }
        Token token;
        token.kind = kind;
        token.text = std::move(value);
        token.line = line;
        tokens.push_back(std::move(token));
        return tokens.back();
    };
    auto newline_width = [&](size_t position) -> size_t {
        if (at(position) == L'\r')
        {
            return at(position + 1) == L'\n' ? 2 : 1;
        }
        return at(position) == L'\n';
    };
    auto count_lines = [&](size_t from, size_t to) {
        while (from < to)
        {
            const size_t width = newline_width(from);
            line += width != 0;
            from += width ? width : 1;
        }
    };
    while (index < text.size())
    {
        if (cancel && cancel->load())
        {
            return {};
        }
        const wchar_t character = text[index];
        const size_t start = index;
        const bool adjacent = last_end == index;
        const bool was_member = member;
        member = false;
        if (character == L' ' || character == L'\t' || character == 0xFEFF)
        {
            ++index;
            continue;
        }
        if (character == L'`' && newline_width(index + 1))
        {
            index += 1 + newline_width(index + 1);
            ++line;
            continue;
        }
        if (const size_t width = newline_width(index); width || character == L';')
        {
            const bool joins = !tokens.empty() && tokens.back().kind == Kind::kPunct && (tokens.back().text == L"|" || tokens.back().text == L",");
            if (depth == 0 && !(width && joins))
            {
                push(Kind::kNewline, {});
            }
            line += width != 0;
            index += width ? width : 1;
            continue;
        }
        if (character == L'#')
        {
            index = std::min(text.find_first_of(L"\r\n", index), text.size());
            continue;
        }
        if (character == L'<' && at(index + 1) == L'#')
        {
            const size_t close = text.find(L"#>", index + 2);
            if (close == std::wstring_view::npos)
            {
                fail(util::Tr(L"Unterminated block comment."));
            }
            count_lines(index, close);
            index = close + 2;
            continue;
        }
        const bool joined = adjacent && !tokens.empty() && (tokens.back().kind == Kind::kVariable || tokens.back().kind == Kind::kString || tokens.back().kind == Kind::kWord);
        if (joined && (character == L'$' || IsSingleQuote(character) || IsDoubleQuote(character)))
        {
            fail(util::TrLabel(L"Unexpected character", std::wstring(1, character)));
        }
        if (character == L'@' && (IsSingleQuote(at(index + 1)) || IsDoubleQuote(at(index + 1))) && newline_width(index + 2))
        {
            const bool literal = IsSingleQuote(at(index + 1));
            const size_t body = index + 2 + newline_width(index + 2);
            size_t close = body;
            while (!((literal ? IsSingleQuote(at(close)) : IsDoubleQuote(at(close))) && at(close + 1) == L'@'))
            {
                close = text.find_first_of(L"\r\n", close);
                if (close == std::wstring_view::npos)
                {
                    fail(util::Tr(L"Unterminated here-string."));
                }
                close += newline_width(close);
            }
            size_t end = close - 1;
            end -= end > body && text[end] == L'\n' && text[end - 1] == L'\r';
            const std::wstring_view content = end > body ? text.substr(body, end - body) : std::wstring_view{};
            Token& token = push(Kind::kString, std::wstring(content));
            if (!literal)
            {
                token.parts = ExpandableParts(content, line);
            }
            count_lines(index, close);
            index = close + 2;
        }
        else if (IsSingleQuote(character))
        {
            std::wstring value;
            for (++index;; ++index)
            {
                if (index >= text.size())
                {
                    fail(util::Tr(L"Unterminated string."));
                }
                if (IsSingleQuote(text[index]) && !IsSingleQuote(at(index + 1)))
                {
                    break;
                }
                index += IsSingleQuote(text[index]);
                value.push_back(text[index]);
            }
            Token& token = push(Kind::kString, value);
            count_lines(start, ++index);
            token.line = line;
        }
        else if (IsDoubleQuote(character))
        {
            std::wstring body;
            size_t end = index + 1;
            for (; end < text.size(); ++end)
            {
                if (end + 1 < text.size() && (text[end] == L'`' || (IsDoubleQuote(text[end]) && IsDoubleQuote(text[end + 1]))))
                {
                    body.push_back(L'`');
                    ++end;
                }
                else if (IsDoubleQuote(text[end]))
                {
                    break;
                }
                body.push_back(text[end]);
            }
            if (end >= text.size())
            {
                fail(util::Tr(L"Unterminated string."));
            }
            Token& token = push(Kind::kString, {});
            token.parts = ExpandableParts(body, line);
            count_lines(index, end);
            index = end + 1;
        }
        else if (character == L'$')
        {
            ++index;
            push(Kind::kVariable, VariableName(text, &index, line));
        }
        else if (character == L'[')
        {
            int nesting = 0;
            size_t end = index;
            for (; end < text.size(); ++end)
            {
                nesting += text[end] == L'[' ? 1 : text[end] == L']' ? -1
                                                                     : 0;
                if (nesting == 0)
                {
                    break;
                }
            }
            if (end >= text.size())
            {
                fail(util::Tr(L"Unterminated type name."));
            }
            push(Kind::kType, win32ui::TrimWhitespace(text.substr(index + 1, end - index - 1)));
            index = end + 1;
        }
        else if (character == L'@' && at(index + 1) == L'(')
        {
            push(Kind::kPunct, L"@(");
            ++depth;
            index += 2;
        }
        else if ((character == L':' && at(index + 1) == L':') || (character == L'.' && adjacent && !tokens.empty()))
        {
            const size_t width = character == L':' ? 2 : 1;
            push(Kind::kPunct, std::wstring(text.substr(index, width)));
            index += width;
            member = true;
        }
        else if (std::wstring_view(L"(){},=|!").find(character) != std::wstring_view::npos)
        {
            depth += character == L'(' ? 1 : character == L')' ? -1
                                                               : 0;
            push(Kind::kPunct, std::wstring(1, character));
            ++index;
        }
        else if (character == L'-' && iswalpha(at(index + 1)))
        {
            std::wstring name;
            for (++index; IsIdentifier(at(index)); ++index)
            {
                name.push_back(text[index]);
            }
            if (at(index) == L':')
            {
                name.push_back(text[index++]);
            }
            push(Kind::kParameter, name);
        }
        else if (!was_member && (iswdigit(character) || (character == L'-' && iswdigit(at(index + 1)))))
        {
            const bool negative = character == L'-';
            index += negative;
            const bool hex = at(index) == L'0' && (at(index + 1) == L'x' || at(index + 1) == L'X');
            index += hex ? 2 : 0;
            const size_t digits = index;
            while (hex ? win32ui::HexDigitValue(at(index)) >= 0 : iswdigit(at(index)) != 0)
            {
                ++index;
            }
            const bool suffix = at(index) == L'l' || at(index) == L'L';
            index += suffix;
            const std::optional<uint64_t> parsed = index == digits || IsIdentifier(at(index)) ? std::nullopt : win32ui::ParseUnsigned(text.substr(digits, index - digits - suffix), hex ? 16 : 10);
            if (!parsed)
            {
                fail(util::TrLabel(L"Unsupported number", text.substr(start, index - start + 1)));
            }
            const unsigned long long value = parsed.value_or(0);
            Token& token = push(Kind::kNumber, std::wstring(text.substr(start, index - start)));
            token.wide = suffix || (hex ? value > 0xFFFFFFFFull : value > (negative ? 0x80000000ull : 0x7FFFFFFFull));
            token.number = hex && !token.wide ? static_cast<int>(static_cast<unsigned int>(value)) : static_cast<long long>(value);
            if ((!hex && value > (negative ? 0x8000000000000000ull : 0x7FFFFFFFFFFFFFFFull)) || (hex && negative && token.number == LLONG_MIN))
            {
                fail(util::TrLabel(L"Unsupported number", token.text));
            }
            token.number = negative ? static_cast<long long>(0ull - static_cast<unsigned long long>(token.number)) : token.number;
        }
        else
        {
            std::wstring word;
            for (; index < text.size(); ++index)
            {
                const wchar_t next = text[index];
                if (iswspace(next) || std::wstring_view(L"(){},;|=\"'`$").find(next) != std::wstring_view::npos || (was_member && !IsIdentifier(next)) ||
                    (next == L':' && at(index + 1) == L':') || IsSingleQuote(next) || IsDoubleQuote(next))
                {
                    break;
                }
                word.push_back(next);
            }
            if (word.empty() || joined)
            {
                fail(util::TrLabel(L"Unexpected character", std::wstring(1, character)));
            }
            push(Kind::kWord, word);
        }
        last_end = index;
    }
    push(Kind::kNewline, {});
    push(Kind::kEnd, {});
    return tokens;
}

Item StringItem(std::wstring text)
{
    Item item;
    item.type = Item::Type::kString;
    item.text = std::move(text);
    return item;
}

Item NumberItem(long long number, bool wide)
{
    Item item;
    item.type = Item::Type::kNumber;
    item.number = number;
    item.wide = wide;
    return item;
}

Item KeyItem(std::wstring path)
{
    Item item;
    item.type = Item::Type::kKey;
    item.text = std::move(path);
    return item;
}

std::span<const Item> Elements(const Item& item)
{
    return item.type == Item::Type::kList ? std::span<const Item>(item.items) : std::span<const Item>(&item, 1);
}

std::wstring PropertyName(std::wstring name)
{
    return win32ui::EqualsInsensitive(name, L"(default)") ? std::wstring() : std::move(name);
}

struct Argument
{
    std::wstring name;
    Item value;
};

class Interpreter
{
  public:
    Interpreter(std::vector<Token> tokens, std::vector<Operation>* output)
        : tokens_(std::move(tokens)), output_(output)
    {
    }

    bool Run(const std::atomic_bool* cancel)
    {
        while (!At(Kind::kEnd))
        {
            if (cancel && cancel->load())
            {
                return false;
            }
            if (At(Kind::kNewline))
            {
                ++position_;
                continue;
            }
            if (Statement(cancel))
            {
                return !cancel || !cancel->load();
            }
            if (!At(Kind::kNewline) && !At(Kind::kEnd))
            {
                Fail(util::TrLabel(L"Unexpected token", Peek().text));
            }
        }
        return true;
    }

  private:
    enum class Condition
    {
        kNone,
        kMissing,
        kExists,
    };

    const Token& Peek(size_t ahead = 0) const
    {
        return tokens_[std::min(position_ + ahead, tokens_.size() - 1)];
    }

    bool At(Kind kind, std::wstring_view text = {}, size_t ahead = 0) const
    {
        const Token& token = Peek(ahead);
        return token.kind == kind && (text.empty() || win32ui::EqualsInsensitive(token.text, text));
    }

    const Token& Take()
    {
        const Token& token = Peek();
        position_ = std::min(position_ + 1, tokens_.size() - 1);
        return token;
    }

    [[noreturn]] void Fail(const std::wstring& message) const
    {
        throw ParseError{Peek().line, message};
    }

    void Expect(std::wstring_view punct)
    {
        if (!At(Kind::kPunct, punct))
        {
            Fail(util::TrLabel(L"Expected", punct));
        }
        Take();
    }

    void Charge(size_t* used, size_t bytes) const
    {
        if (bytes > kMaxRetained - *used)
        {
            Fail(util::Tr(L"Input is too large to decode."));
        }
        *used += bytes;
    }

    bool Statement(const std::atomic_bool* cancel)
    {
        statement_bytes_ = stored_bytes_;
        if (At(Kind::kWord, L"exit") || At(Kind::kWord, L"return"))
        {
            return true;
        }
        if (At(Kind::kWord, L"if"))
        {
            return IfStatement(cancel);
        }
        if (At(Kind::kVariable) && At(Kind::kPunct, L"=", 1))
        {
            std::wstring name = win32ui::ToLower(Take().text);
            // the block may not run, a variable it sets would apply to later lines unconditionally
            if (condition_ != Condition::kNone && name != L"null")
            {
                Fail(util::Tr(L"Only New-Item can follow if (-not (Test-Path)), and only removals can follow if (Test-Path)."));
            }
            Take();
            Item value = At(Kind::kWord) ? Command() : Expression(false);
            if (name != L"null")
            {
                const auto existing = variables_.find(name);
                if (existing == variables_.end())
                {
                    Charge(&stored_bytes_, sizeof(decltype(variables_)::value_type) + name.size() * sizeof(wchar_t));
                }
                else
                {
                    stored_bytes_ -= existing->second.Storage();
                }
                Charge(&stored_bytes_, value.Storage());
                variables_.insert_or_assign(std::move(name), std::move(value));
            }
            return false;
        }
        if (At(Kind::kWord))
        {
            Command();
            return false;
        }
        Expression(false);
        Pipeline();
        return false;
    }

    bool IfStatement(const std::atomic_bool* cancel)
    {
        if (condition_ != Condition::kNone)
        {
            Fail(util::Tr(L"Only if conditions on Test-Path are supported."));
        }
        Take();
        Expect(L"(");
        const bool negate = At(Kind::kPunct, L"!") || At(Kind::kParameter, L"not");
        if (negate)
        {
            Take();
        }
        // opening a missing key returns null
        if (!negate && At(Kind::kVariable) && At(Kind::kPunct, L")", 1))
        {
            const Item key = Primary(false);
            if (key.type != Item::Type::kKey)
            {
                Fail(util::Tr(L"Only if conditions on Test-Path are supported."));
            }
            tested_ = key.text;
        }
        else
        {
            const bool parenthesized = At(Kind::kPunct, L"(");
            if (parenthesized)
            {
                Take();
            }
            if (!At(Kind::kWord, L"Test-Path"))
            {
                Fail(util::Tr(L"Only if conditions on Test-Path are supported."));
            }
            Take();
            const std::vector<Argument> arguments = Arguments();
            for (const Argument& argument : arguments)
            {
                static constexpr std::wstring_view kKnown[] = {L"", L"path", L"literalpath", L"lp", L"pspath", L"erroraction", L"ea"};
                if (std::find(std::begin(kKnown), std::end(kKnown), argument.name) == std::end(kKnown))
                {
                    Fail(util::TrLabel(L"Unsupported parameter", L"-" + argument.name));
                }
            }
            size_t shift = 0;
            const std::vector<std::wstring> tested = TargetKeys(arguments, false, &shift);
            if (tested.size() != 1)
            {
                Fail(util::Tr(L"Only if conditions on Test-Path are supported."));
            }
            tested_ = tested.front();
            if (parenthesized)
            {
                Expect(L")");
            }
        }
        Expect(L")");
        while (At(Kind::kNewline))
        {
            Take();
        }
        Expect(L"{");
        condition_ = negate ? Condition::kMissing : Condition::kExists;
        while (!At(Kind::kPunct, L"}"))
        {
            if (cancel && cancel->load())
            {
                return true;
            }
            if (At(Kind::kEnd))
            {
                Fail(util::Tr(L"Expected '}'."));
            }
            if (At(Kind::kNewline))
            {
                Take();
                continue;
            }
            if (Statement(cancel))
            {
                Fail(util::TrLabel(L"Unexpected token", Peek().text));
            }
        }
        condition_ = Condition::kNone;
        Take();
        if (At(Kind::kWord, L"else") || At(Kind::kWord, L"elseif"))
        {
            Fail(util::Tr(L"else blocks aren't supported."));
        }
        return false;
    }

    void Pipeline()
    {
        while (At(Kind::kPunct, L"|"))
        {
            Take();
            if (!At(Kind::kWord, L"Out-Null"))
            {
                Fail(util::Tr(L"Only | Out-Null pipelines are supported."));
            }
            Take();
        }
    }

    std::vector<Argument> Arguments()
    {
        static constexpr std::wstring_view kSwitches[] = {L"force", L"recurse", L"confirm", L"passthru", L"verbose", L"whatif"};
        std::vector<Argument> arguments;
        while (!At(Kind::kNewline) && !At(Kind::kEnd) && !At(Kind::kPunct, L"|") && !At(Kind::kPunct, L")") && !At(Kind::kPunct, L"}"))
        {
            Argument argument;
            if (At(Kind::kParameter))
            {
                argument.name = win32ui::ToLower(Take().text);
                const bool colon = argument.name.back() == L':';
                if (colon)
                {
                    argument.name.pop_back();
                }
                const bool is_switch = std::find(std::begin(kSwitches), std::end(kSwitches), argument.name) != std::end(kSwitches);
                if (argument.name == L"whatif")
                {
                    Fail(util::Tr(L"-WhatIf makes no changes and can't be converted."));
                }
                if (colon)
                {
                    argument.value = Unary(true);
                }
                else if (!is_switch)
                {
                    argument.value = Expression(true);
                }
                if (is_switch && argument.name != L"force" && argument.name != L"recurse")
                {
                    continue;
                }
            }
            else
            {
                argument.value = Expression(true);
            }
            arguments.push_back(std::move(argument));
        }
        return arguments;
    }

    Item Command()
    {
        const std::wstring name = win32ui::ToLower(Take().text);
        std::vector<Argument> arguments = Arguments();
        Pipeline();
        Execute(name, arguments);
        return {};
    }

    Item Expression(bool argument_mode)
    {
        Item first = Unary(argument_mode);
        if (!At(Kind::kPunct, L","))
        {
            return first;
        }
        Item list;
        list.type = Item::Type::kList;
        list.items.push_back(std::move(first));
        while (At(Kind::kPunct, L","))
        {
            Take();
            list.items.push_back(Unary(argument_mode));
        }
        // no registry value holds a nested list, $a = $a, $a would double per line
        if (std::any_of(list.items.begin(), list.items.end(), [](const Item& item) { return item.type == Item::Type::kList; }))
        {
            Fail(util::TrLabel(L"Unexpected token", L","));
        }
        return list;
    }

    Item Unary(bool argument_mode)
    {
        if (++depth_ > 256)
        {
            Fail(util::TrLabel(L"Unexpected token", Peek().text));
        }
        Item item;
        if (At(Kind::kType) && !At(Kind::kPunct, L"::", 1))
        {
            const std::wstring type = Take().text;
            item = Cast(type, Unary(argument_mode));
        }
        else
        {
            item = Postfix(Primary(argument_mode));
        }
        --depth_;
        return item;
    }

    const Item& Variable(const std::wstring& name) const
    {
        const std::wstring lower = win32ui::ToLower(name);
        if (lower == L"true" || lower == L"false")
        {
            static const Item yes{.type = Item::Type::kNumber, .number = 1, .cast = L"bool"};
            static const Item no{.type = Item::Type::kNumber, .cast = L"bool"};
            return lower == L"true" ? yes : no;
        }
        const auto variable = variables_.find(lower);
        if (variable == variables_.end())
        {
            Fail(util::TrLabel(L"Variable can't be resolved", L"$" + name));
        }
        return variable->second;
    }

    Item Primary(bool argument_mode)
    {
        const Token& token = Take();
        switch (token.kind)
        {
        case Kind::kString:
            return token.parts.empty() ? StringItem(token.text) : Interpolate(token.parts);
        case Kind::kNumber:
            return NumberItem(token.number, token.wide);
        case Kind::kVariable:
            {
                if (win32ui::EqualsInsensitive(token.text, L"null"))
                {
                    return {};
                }
                const Item& variable = Variable(token.text);
                Charge(&statement_bytes_, variable.Storage());
                return variable;
            }
        case Kind::kWord:
            if (argument_mode)
            {
                return StringItem(token.text);
            }
            break;
        case Kind::kType:
            return StaticMember(token.text);
        case Kind::kPunct:
            if (token.text == L"(" || token.text == L"@(")
            {
                Item value;
                if (At(Kind::kWord))
                {
                    value = Command();
                }
                else if (!At(Kind::kPunct, L")"))
                {
                    value = Expression(false);
                }
                Expect(L")");
                if (token.text == L"@(" && value.type != Item::Type::kList)
                {
                    Item list;
                    list.type = Item::Type::kList;
                    if (value.type != Item::Type::kNull)
                    {
                        list.items.push_back(std::move(value));
                    }
                    return list;
                }
                return value;
            }
            break;
        default:
            break;
        }
        Fail(util::TrLabel(L"Unexpected token", token.text));
    }

    Item Interpolate(const std::vector<std::pair<bool, std::wstring>>& parts)
    {
        std::wstring text;
        for (const auto& [variable, value] : parts)
        {
            if (!variable)
            {
                text += value;
                continue;
            }
            const Item& item = Variable(value);
            if (item.type != Item::Type::kString && item.type != Item::Type::kNumber)
            {
                Fail(util::TrLabel(L"Variable can't be resolved", L"$" + value));
            }
            // $a = "$a$a" doubles per line
            const std::wstring part = Text(item);
            interpolated_ += part.size();
            if (interpolated_ > kMaxInterpolated)
            {
                Fail(util::Tr(L"Input is too large to decode."));
            }
            text += part;
        }
        return StringItem(text);
    }

    std::vector<Item> CallArguments()
    {
        std::vector<Item> arguments;
        Expect(L"(");
        while (!At(Kind::kPunct, L")"))
        {
            arguments.push_back(Unary(false));
            if (!At(Kind::kPunct, L")"))
            {
                Expect(L",");
            }
        }
        Take();
        return arguments;
    }

    std::wstring TakeMember()
    {
        Take();
        if (!At(Kind::kWord))
        {
            Fail(util::Tr(L"Expected a member name."));
        }
        return win32ui::ToLower(Take().text);
    }

    Item StaticMember(std::wstring type)
    {
        type = win32ui::ToLower(type);
        if (!At(Kind::kPunct, L"::"))
        {
            Fail(util::TrLabel(L"Unexpected type", L"[" + type + L"]"));
        }
        const std::wstring member = TakeMember();
        if (type == L"microsoft.win32.registry")
        {
            for (const RootProperty& root : kRoots)
            {
                if (win32ui::EqualsInsensitive(member, root.property))
                {
                    return KeyItem(root.root);
                }
            }
        }
        else if (type == L"microsoft.win32.registryvaluekind" || type == L"microsoft.win32.registryhive" || type == L"microsoft.win32.registryview")
        {
            return StringItem(member);
        }
        else if (type == L"microsoft.win32.registrykey" && member == L"openbasekey")
        {
            const std::vector<Item> arguments = CallArguments();
            for (const RootProperty& root : kRoots)
            {
                if (arguments.size() == 2 && win32ui::EqualsInsensitive(arguments[0].text, root.property) && win32ui::EqualsInsensitive(arguments[1].text, L"Default"))
                {
                    return KeyItem(root.root);
                }
            }
        }
        else if (type == L"regkit.native" && member == L"setvalue")
        {
            const std::vector<Item> arguments = CallArguments();
            if (arguments.size() != 4 || arguments[0].type != Item::Type::kKey || arguments[0].read_only ||
                (arguments[0].closed && *arguments[0].closed) || arguments[2].type != Item::Type::kNumber)
            {
                Fail(util::Tr(L"Invalid RegKit.Native call."));
            }
            if (condition_ != Condition::kNone)
            {
                Fail(util::Tr(L"Only New-Item can follow if (-not (Test-Path)), and only removals can follow if (Test-Path)."));
            }
            Operation operation{Operation::Kind::kValue, arguments[0].text};
            operation.value.name = Text(arguments[1]);
            operation.value.type = static_cast<DWORD>(arguments[2].number);
            operation.value.data = Bytes(arguments[3]);
            Emit(std::move(operation));
            return {};
        }
        Fail(util::TrLabel(L"Unsupported member", L"[" + type + L"]::" + member));
    }

    Item Postfix(Item item)
    {
        while (At(Kind::kPunct, L"."))
        {
            const std::wstring member = TakeMember();
            if (item.type != Item::Type::kKey || !At(Kind::kPunct, L"("))
            {
                Fail(util::TrLabel(L"Unsupported member", L"." + member));
            }
            const std::vector<Item> arguments = CallArguments();
            const bool closes = member == L"close" || member == L"dispose";
            const bool no_arguments = closes || member == L"flush";
            static constexpr std::wstring_view kChecks[] = {L"default", L"readsubtree", L"readwritesubtree"};
            const bool checked = (member == L"createsubkey" || member == L"opensubkey") && arguments.size() == 2 && arguments[1].type == Item::Type::kString &&
                                 std::find(std::begin(kChecks), std::end(kChecks), win32ui::ToLower(arguments[1].text)) != std::end(kChecks);
            if ((!no_arguments && item.closed && *item.closed) || arguments.empty() != no_arguments || arguments.size() > (member == L"setvalue" ? size_t{3} : size_t{2}) ||
                (arguments.size() == 2 && member != L"setvalue" && arguments[1].cast != L"bool" && !checked))
            {
                Fail(util::TrLabel(L"Unsupported member", L"." + member));
            }
            const std::wstring sub = arguments.empty() ? std::wstring() : Text(arguments[0]);
            const std::wstring path = sub.empty() ? item.text : item.text + L"\\" + sub;
            const bool allowed = condition_ == Condition::kMissing ? member == L"createsubkey" : member == L"deletevalue" || member == L"deletesubkeytree";
            const bool changes = member != L"opensubkey" && !no_arguments;
            if (changes && item.read_only)
            {
                Fail(util::TrLabel(L"Unsupported member", L"." + member));
            }
            if (condition_ != Condition::kNone && changes && (!allowed || !win32ui::EqualsInsensitive(member == L"deletevalue" ? item.text : path, tested_)))
            {
                Fail(util::Tr(L"Only New-Item can follow if (-not (Test-Path)), and only removals can follow if (Test-Path)."));
            }
            if (member == L"createsubkey" || member == L"opensubkey")
            {
                if (member == L"createsubkey")
                {
                    Emit({Operation::Kind::kKey, path});
                }
                item = KeyItem(path);
                item.closed = std::make_shared<bool>(false);
                item.read_only = arguments.size() == 1 ? member == L"opensubkey" : !checked && !arguments[1].number;
            }
            else if (member == L"setvalue" && arguments.size() >= 2)
            {
                // the method converts through signed integers, only a boxed int32 stays numeric without a kind
                const std::wstring kind = arguments.size() == 3 ? win32ui::ToLower(Text(arguments[2])) : std::wstring();
                const bool inferred = kind.empty() || kind == L"unknown";
                const Item& given = arguments[1];
                if (((kind == L"binary" || kind == L"none") && given.cast != L"byte[]") || (kind == L"multistring" && given.cast != L"string[]"))
                {
                    Fail(util::TrLabel(L"Unsupported member", L".setvalue"));
                }
                Item coerced;
                if (given.type == Item::Type::kString && (kind == L"dword" || kind == L"qword"))
                {
                    const std::wstring_view text = win32ui::TrimView(given.text);
                    const bool negative = text.starts_with(L'-');
                    const std::wstring_view digits = text.substr(negative || text.starts_with(L'+'));
                    const std::optional<uint64_t> magnitude = win32ui::ParseUnsigned(digits);
                    if (!magnitude || digits.find_first_not_of(L"0123456789") != std::wstring_view::npos || *magnitude > 0x7FFFFFFFFFFFFFFFull + negative)
                    {
                        Fail(util::TrLabel(L"Invalid number", given.text));
                    }
                    coerced = NumberItem(static_cast<long long>(negative ? 0ull - *magnitude : *magnitude), true);
                }
                else if ((inferred || kind == L"string" || kind == L"expandstring") && given.cast == L"bool")
                {
                    coerced = StringItem(Text(given));
                }
                else if (inferred && given.wide)
                {
                    coerced = StringItem(std::to_wstring(given.number));
                }
                const Item& data = coerced.type == Item::Type::kNull ? given : coerced;
                if (kind == L"dword" && data.type == Item::Type::kNumber && (data.number < INT_MIN || data.number > INT_MAX))
                {
                    Fail(util::Tr(L"The number doesn't fit a DWORD."));
                }
                Set(item.text, sub, data, kind);
                item = {};
            }
            else if (member == L"deletevalue")
            {
                Operation operation{Operation::Kind::kRemoveValue, item.text};
                operation.value.name = sub;
                Emit(std::move(operation));
                item = {};
            }
            // a nonrecursive deletion cannot be expressed for a key with children
            else if (member == L"deletesubkeytree")
            {
                Emit({Operation::Kind::kRemoveKey, path});
                item = {};
            }
            else if (no_arguments)
            {
                if (closes && item.closed)
                {
                    *item.closed = true;
                }
                item = {};
            }
            else
            {
                Fail(util::TrLabel(L"Unsupported member", L"." + member + L"()"));
            }
        }
        return item;
    }

    std::wstring Text(const Item& item) const
    {
        if (item.type == Item::Type::kNumber)
        {
            if (item.cast == L"bool")
            {
                return item.number ? L"True" : L"False";
            }
            return std::to_wstring(item.number);
        }
        if (item.type != Item::Type::kString)
        {
            Fail(util::Tr(L"Expected text."));
        }
        return item.text;
    }

    BYTE Byte(const Item& element) const
    {
        if (element.type != Item::Type::kNumber || element.number < 0 || element.number > 0xFF)
        {
            Fail(util::Tr(L"Byte values must be numbers from 0 to 255."));
        }
        return static_cast<BYTE>(element.number);
    }

    std::vector<BYTE> Bytes(const Item& item) const
    {
        std::vector<BYTE> bytes;
        bytes.reserve(Elements(item).size());
        for (const Item& element : Elements(item))
        {
            bytes.push_back(Byte(element));
        }
        return bytes;
    }

    Item Cast(std::wstring type, Item value)
    {
        type = win32ui::ToLower(type);
        if (win32ui::StartsWithInsensitive(type, L"system."))
        {
            type.erase(0, 7);
        }
        if (type == L"void")
        {
            return {};
        }
        if (type == L"byte[]" || type == L"string[]")
        {
            Item list;
            list.type = Item::Type::kList;
            list.cast = type;
            const bool strings = type == L"string[]";
            Charge(&statement_bytes_, value.Storage());
            list.items.reserve(Elements(value).size());
            for (const Item& element : Elements(value))
            {
                list.items.push_back(strings ? StringItem(Text(element)) : NumberItem(Byte(element), false));
            }
            return list;
        }
        if (type == L"string")
        {
            Charge(&statement_bytes_, value.Storage());
            return StringItem(Text(value));
        }
        if (value.type == Item::Type::kNumber && (type == L"int" || type == L"int32"))
        {
            if (value.number < INT_MIN || value.number > INT_MAX)
            {
                Fail(util::Tr(L"The number doesn't fit an [int]."));
            }
            return NumberItem(value.number, false);
        }
        if (value.type == Item::Type::kNumber && (type == L"long" || type == L"int64" || type == L"uint32" || type == L"uint64" || type == L"ulong"))
        {
            if ((type.starts_with(L'u') && value.number < 0) || (type == L"uint32" && value.number > UINT_MAX))
            {
                Fail(util::TrLabel(L"Invalid number", std::to_wstring(value.number)));
            }
            return NumberItem(value.number, true);
        }
        if (type == L"microsoft.win32.registryvaluekind")
        {
            return value;
        }
        Fail(util::TrLabel(L"Unsupported cast", L"[" + type + L"]"));
    }

    void Set(const std::wstring& path, const std::wstring& name, const Item& data, std::wstring kind)
    {
        if (kind.empty() || kind == L"unknown")
        {
            kind = data.type == Item::Type::kString   ? L"string"
                   : data.type == Item::Type::kNumber ? (data.wide ? L"qword" : L"dword")
                   : data.cast == L"byte[]"           ? L"binary"
                   : data.cast == L"string[]"         ? L"multistring"
                                                      : L"";
        }
        Operation operation{Operation::Kind::kValue, path};
        operation.value.name = name;
        Value& value = operation.value;
        if (kind == L"string" || kind == L"expandstring")
        {
            value.type = kind == L"string" ? REG_SZ : REG_EXPAND_SZ;
            value.data = value_format::StringData(Text(data));
        }
        else if (kind == L"dword" || kind == L"qword")
        {
            const bool qword = kind == L"qword";
            unsigned long long number = static_cast<unsigned long long>(data.number);
            if (data.type == Item::Type::kString)
            {
                const std::optional<uint64_t> parsed = win32ui::ParseUnsigned(data.text, 10, true);
                if (!parsed)
                {
                    Fail(util::TrLabel(L"Invalid number", data.text));
                }
                number = parsed.value_or(number);
            }
            if (data.type != Item::Type::kString && data.type != Item::Type::kNumber)
            {
                Fail(util::Tr(L"Expected a number."));
            }
            if (!qword && (data.type == Item::Type::kNumber ? data.number < INT_MIN || data.number > 0xFFFFFFFFll : number > 0xFFFFFFFFull))
            {
                Fail(util::Tr(L"The number doesn't fit a DWORD."));
            }
            value.type = qword ? REG_QWORD : REG_DWORD;
            value.data = value_format::UnsignedBytes(number, qword ? sizeof(ULONGLONG) : sizeof(DWORD));
        }
        else if (kind == L"binary" || kind == L"none")
        {
            value.type = kind == L"none" ? REG_NONE : REG_BINARY;
            value.data = Bytes(data);
        }
        else if (kind == L"multistring")
        {
            std::vector<std::wstring> items;
            for (const Item& element : Elements(data))
            {
                items.push_back(Text(element));
            }
            value.type = REG_MULTI_SZ;
            value.data = value_format::MultiStringData(items);
        }
        else
        {
            Fail(kind.empty() ? std::wstring(util::Tr(L"The value type can't be inferred, add -Type.")) : util::TrLabel(L"Unsupported value type", kind));
        }
        Emit(std::move(operation));
    }

    void Emit(Operation operation)
    {
        const size_t bytes = (operation.path.size() + operation.value.name.size()) * sizeof(wchar_t) + operation.value.data.size();
        Charge(&retained_, bytes);
        output_->push_back(std::move(operation));
    }

    std::vector<std::wstring> Paths(const Item& item, bool literal, bool wildcards_literal)
    {
        std::vector<std::wstring> paths;
        for (const Item& element : Elements(item))
        {
            std::wstring text = Text(element);
            if (win32ui::StartsWithInsensitive(text, L"Microsoft.PowerShell.Core\\"))
            {
                text.erase(0, 26);
            }
            if (win32ui::StartsWithInsensitive(text, L"Registry::"))
            {
                text.erase(0, 10);
            }
            else
            {
                const size_t colon = text.find(L':');
                const auto mapped = colon == std::wstring::npos ? drives_.end() : drives_.find(win32ui::ToLower(text.substr(0, colon)));
                if (mapped == drives_.end())
                {
                    Fail(util::TrDetail(L"Not a registry path", text));
                }
                text.erase(0, colon + 1);
                text = mapped->second + (text.empty() || text.front() == L'\\' ? L"" : L"\\") + text;
            }
            if (!literal)
            {
                std::replace(text.begin(), text.end(), L'/', L'\\');
                if (!wildcards_literal && text.find_first_of(L"*?[") != std::wstring::npos)
                {
                    Fail(util::Tr(L"Wildcard paths can't be converted, use -LiteralPath."));
                }
            }
            std::wstring path;
            if (!NormalizeKeyPath(text, &path))
            {
                Fail(util::TrDetail(L"Not a registry path", text));
            }
            Charge(&statement_bytes_, sizeof(std::wstring) + path.size() * sizeof(wchar_t));
            paths.push_back(std::move(path));
        }
        return paths;
    }

    std::vector<std::wstring> TargetKeys(const std::vector<Argument>& arguments, bool wildcards_literal, size_t* shift)
    {
        const Item* literal = Find(arguments, {L"literalpath", L"lp", L"pspath"}, SIZE_MAX);
        const Item* named = literal ? literal : Find(arguments, {L"path"}, SIZE_MAX);
        const Item* path = named ? named : Find(arguments, {}, 0);
        if (!path)
        {
            Fail(util::Tr(L"A -Path is required."));
        }
        *shift = named ? 1 : 0;
        return Paths(*path, literal != nullptr, wildcards_literal);
    }

    void Execute(const std::wstring& name, const std::vector<Argument>& arguments)
    {
        static constexpr std::wstring_view kIgnored[] = {L"out-null", L"write-host", L"write-output", L"write-verbose", L"write-warning", L"set-strictmode", L"add-type", L"clear-host", L"start-sleep", L"test-path"};
        if (std::find(std::begin(kIgnored), std::end(kIgnored), name) != std::end(kIgnored))
        {
            return;
        }
        const bool new_item = name == L"new-item" || name == L"ni";
        const bool set_property = name == L"set-itemproperty" || name == L"sp" || name == L"new-itemproperty";
        const bool remove_property = name == L"remove-itemproperty" || name == L"rp";
        const bool remove_item = name == L"remove-item" || name == L"ri" || name == L"del" || name == L"rm" || name == L"rd" || name == L"rmdir" || name == L"erase";
        const bool new_drive = name == L"new-psdrive" || name == L"ndr";
        if (!new_item && !set_property && !remove_property && !remove_item && !new_drive)
        {
            Fail(util::TrLabel(L"Unsupported command", name));
        }
        if ((condition_ == Condition::kMissing && !new_item) || (condition_ == Condition::kExists && !remove_property && !remove_item))
        {
            Fail(util::Tr(L"Only New-Item can follow if (-not (Test-Path)), and only removals can follow if (Test-Path)."));
        }
        if (new_drive)
        {
            const Item* drive = Find(arguments, {L"name"}, 0);
            const Item* provider = Find(arguments, {L"psprovider"}, 1);
            const Item* root = Find(arguments, {L"root"}, 2);
            if (!drive || !provider || !root || !win32ui::EqualsInsensitive(Text(*provider), L"Registry"))
            {
                Fail(util::Tr(L"Only registry drives are supported."));
            }
            const std::wstring text = Text(*root);
            constexpr std::wstring_view kPrefix = L"Registry::";
            std::wstring_view root_path = text;
            if (win32ui::StartsWithInsensitive(root_path, kPrefix))
            {
                root_path.remove_prefix(kPrefix.size());
            }
            std::wstring path;
            if (!NormalizeKeyPath(root_path, &path))
            {
                Fail(util::Tr(L"Only registry drives are supported."));
            }
            std::wstring drive_name = win32ui::ToLower(Text(*drive));
            if (drives_.contains(drive_name))
            {
                Fail(util::Tr(L"The drive name is already in use."));
            }
            Charge(&stored_bytes_, sizeof(decltype(drives_)::value_type) + (drive_name.size() + path.size()) * sizeof(wchar_t));
            drives_.emplace(std::move(drive_name), std::move(path));
            return;
        }
        size_t shift = 0;
        const std::vector<std::wstring> keys = TargetKeys(arguments, new_item, &shift);
        const Item* force_value = Find(arguments, {L"force"}, SIZE_MAX);
        if (force_value && force_value->type != Item::Type::kNull && force_value->type != Item::Type::kNumber)
        {
            Fail(util::TrLabel(L"Unsupported parameter", L"-force"));
        }
        const bool force = force_value && (force_value->type == Item::Type::kNull || force_value->number != 0);
        for (const Argument& argument : arguments)
        {
            static constexpr std::wstring_view kCommon[] = {L"", L"path", L"literalpath", L"lp", L"pspath", L"force", L"erroraction", L"ea"};
            const bool allowed = (argument.name == L"name" && !remove_item) || (argument.name == L"value" && (new_item || set_property)) ||
                                 (argument.name == L"recurse" && remove_item) || ((argument.name == L"itemtype" || argument.name == L"type") && new_item) ||
                                 ((argument.name == L"type" || argument.name == L"propertytype") && set_property);
            if (!allowed && std::ranges::find(kCommon, argument.name) == std::end(kCommon))
            {
                Fail(util::TrLabel(L"Unsupported parameter", L"-" + argument.name));
            }
        }
        const Item* leaf = new_item ? Find(arguments, {L"name"}, 1 - shift) : nullptr;
        const Item* default_value = new_item ? Find(arguments, {L"value"}, SIZE_MAX) : nullptr;
        for (const std::wstring& key : keys)
        {
            const std::wstring full = leaf ? key + L"\\" + Text(*leaf) : key;
            if (condition_ != Condition::kNone && (!win32ui::EqualsInsensitive(full, tested_) || default_value))
            {
                Fail(util::Tr(L"Only New-Item can follow if (-not (Test-Path)), and only removals can follow if (Test-Path)."));
            }
            if (new_item)
            {
                if (force && condition_ == Condition::kNone)
                {
                    Emit({Operation::Kind::kRemoveKey, full});
                }
                Emit({Operation::Kind::kKey, full});
                if (default_value)
                {
                    Set(full, std::wstring(), *default_value, L"string");
                }
            }
            else if (set_property)
            {
                const Item* property = Find(arguments, {L"name"}, 1 - shift);
                const Item* value = Find(arguments, {L"value"}, 2 - shift);
                const Item* type = Find(arguments, {L"type", L"propertytype"}, SIZE_MAX);
                if (!property || !value)
                {
                    Fail(util::Tr(L"-Name and -Value are required."));
                }
                Set(key, PropertyName(Text(*property)), *value, type ? win32ui::ToLower(Text(*type)) : std::wstring());
            }
            else if (remove_property)
            {
                const Item* property = Find(arguments, {L"name"}, 1 - shift);
                if (!property)
                {
                    Fail(util::Tr(L"-Name is required."));
                }
                for (const Item& element : Elements(*property))
                {
                    Operation operation{Operation::Kind::kRemoveValue, key};
                    operation.value.name = PropertyName(Text(element));
                    if (operation.value.name.find_first_of(L"*?[") != std::wstring::npos)
                    {
                        Fail(util::Tr(L"Wildcard value names can't be converted."));
                    }
                    Emit(std::move(operation));
                }
            }
            else
            {
                Emit({Operation::Kind::kRemoveKey, key});
            }
        }
    }

    static const Item* Find(const std::vector<Argument>& arguments, std::initializer_list<std::wstring_view> names, size_t position)
    {
        size_t positional = 0;
        for (const Argument& argument : arguments)
        {
            if (argument.name.empty() ? positional++ == position : std::find(names.begin(), names.end(), argument.name) != names.end())
            {
                return &argument.value;
            }
        }
        return nullptr;
    }

    std::vector<Token> tokens_;
    size_t position_ = 0;
    std::vector<Operation>* output_;
    std::unordered_map<std::wstring, Item> variables_;
    std::unordered_map<std::wstring, std::wstring> drives_{{L"hkcu", L"HKEY_CURRENT_USER"}, {L"hklm", L"HKEY_LOCAL_MACHINE"}};
    Condition condition_ = Condition::kNone;
    size_t stored_bytes_ = 0;
    size_t statement_bytes_ = 0;
    std::wstring tested_;
    int depth_ = 0;
    size_t interpolated_ = 0;
    size_t retained_ = 0;
};

std::wstring Hex(unsigned long long value, int width)
{
    wchar_t text[24] = {};
    swprintf_s(text, L"0x%0*llx", width, value);
    return text;
}

bool Literal(std::wstring_view text, std::wstring* output)
{
    const bool plain = std::none_of(text.begin(), text.end(), [](wchar_t character) { return character < 0x20; });
    output->assign(1, plain ? L'\'' : L'"');
    for (wchar_t character : text)
    {
        if (plain)
        {
            if (IsSingleQuote(character))
            {
                output->push_back(character);
            }
            output->push_back(character);
            continue;
        }
        const std::wstring_view values = L"\t\r\n";
        const size_t code = values.find(character);
        if (code != std::wstring_view::npos)
        {
            output->push_back(L'`');
            output->push_back(L"trn"[code]);
            continue;
        }
        if (character < 0x20)
        {
            return false;
        }
        if (character == L'`' || character == L'$' || IsDoubleQuote(character))
        {
            output->push_back(L'`');
        }
        output->push_back(character);
    }
    output->push_back(plain ? L'\'' : L'"');
    return true;
}

std::wstring ByteArray(const std::vector<BYTE>& data)
{
    if (data.empty())
    {
        return L"[byte[]]@()";
    }
    constexpr wchar_t kDigits[] = L"0123456789abcdef";
    std::wstring text = L"[byte[]](";
    text.reserve(text.size() + data.size() * 5);
    for (const BYTE byte : data)
    {
        text.append(L"0x").push_back(kDigits[byte >> 4]);
        text.push_back(kDigits[byte & 0xF]);
        text.push_back(L',');
    }
    text.back() = L')';
    return text;
}

bool DotNetValue(const Value& value, std::wstring* expression, std::wstring* kind)
{
    std::wstring text;
    switch (value.type)
    {
    case REG_SZ:
    case REG_EXPAND_SZ:
        *kind = value.type == REG_SZ ? L"String" : L"ExpandString";
        return value_format::DecodeString(value.data, &text) && value_format::StringData(text) == value.data && Literal(text, expression);
    case REG_MULTI_SZ:
        {
            const std::vector<std::wstring> items = MultiStringItems(value.data);
            if (value_format::MultiStringData(items) != value.data)
            {
                return false;
            }
            *kind = L"MultiString";
            *expression = L"[string[]]@(";
            for (size_t index = 0; index < items.size(); ++index)
            {
                if (!Literal(items[index], &text))
                {
                    return false;
                }
                expression->append(index == 0 ? L"" : L", ").append(text);
            }
            expression->push_back(L')');
            return true;
        }
    case REG_DWORD:
    case REG_QWORD:
        {
            const size_t width = value.type == REG_DWORD ? sizeof(DWORD) : sizeof(ULONGLONG);
            *kind = value.type == REG_DWORD ? L"DWord" : L"QWord";
            *expression = Hex(value_format::ReadUnsigned(value.data, width), static_cast<int>(width * 2)) + (value.type == REG_QWORD ? L"L" : L"");
            return value.data.size() == width;
        }
    case REG_BINARY:
    case REG_NONE:
        *kind = value.type == REG_BINARY ? L"Binary" : L"None";
        *expression = ByteArray(value.data);
        return true;
    default:
        return false;
    }
}

} // namespace

bool ParsePowerShell(std::wstring_view content, std::vector<Operation>* output, std::wstring* error, const std::atomic_bool* cancel)
{
    output->clear();
    try
    {
        auto tokens = Tokenize(content, cancel);
        return !tokens.empty() && Interpreter(std::move(tokens), output).Run(cancel);
    }
    catch (const ParseError& failure)
    {
        *error = LineError(failure.line, failure.message);
        return false;
    }
    catch (const std::bad_alloc&)
    {
        output->clear();
        *error = util::Tr(L"Input is too large to decode.");
        return false;
    }
}

std::wstring RenderPowerShell(const std::vector<Operation>& operations, bool admin_check, std::vector<std::wstring>* skipped, std::vector<size_t>* omitted)
{
    std::wstring body;
    bool native = false;
    const std::wstring* current = nullptr;
    bool may_be_null = false;
    for (size_t index = 0; index < operations.size(); ++index)
    {
        const Operation& operation = operations[index];
        const size_t split = operation.path.find(L'\\');
        const std::wstring_view root_name = std::wstring_view(operation.path).substr(0, split);
        const std::wstring sub = split == std::wstring::npos ? std::wstring() : operation.path.substr(split + 1);
        std::wstring root = L"[Microsoft.Win32.Registry]::";
        for (const RootProperty& entry : kRoots)
        {
            root += root_name == entry.root ? entry.property : L"";
        }
        std::wstring sub_literal;
        std::wstring name;
        const bool remove_key = operation.kind == Operation::Kind::kRemoveKey;
        const bool invalid = !Literal(sub, &sub_literal) || !Literal(operation.value.name, &name);
        if (invalid || (remove_key && sub.empty()))
        {
            skipped->push_back(Describe(operation, invalid ? util::Tr(L"contains control characters") : util::Tr(L"a root key can't be deleted")));
            if (omitted)
            {
                omitted->push_back(index);
            }
            continue;
        }
        if (remove_key)
        {
            body += root + L".DeleteSubKeyTree(" + sub_literal + L", $false)\r\n";
            current = nullptr;
            continue;
        }
        // a value deletion must not create its key
        const bool opens = operation.kind == Operation::Kind::kRemoveValue && !sub.empty();
        if (!current || *current != operation.path || (may_be_null && !opens))
        {
            body += L"$key = " + root;
            if (!sub.empty())
            {
                body += opens ? L".OpenSubKey(" + sub_literal + L", $true)" : L".CreateSubKey(" + sub_literal + L")";
            }
            body += L"\r\n";
            current = &operation.path;
            may_be_null = opens;
        }
        if (operation.kind == Operation::Kind::kRemoveValue)
        {
            const std::wstring call = L"$key.DeleteValue(" + name + L", $false)";
            body += may_be_null ? L"if ($key) { " + call + L" }\r\n" : call + L"\r\n";
        }
        else if (operation.kind == Operation::Kind::kValue)
        {
            std::wstring expression;
            std::wstring kind;
            if (DotNetValue(operation.value, &expression, &kind))
            {
                body += L"$key.SetValue(" + name + L", " + expression + L", '" + kind + L"')\r\n";
            }
            else
            {
                native = true;
                body += L"[RegKit.Native]::SetValue($key, " + name + L", " + Hex(operation.value.type, 1) + L", " + ByteArray(operation.value.data) + L")\r\n";
            }
        }
    }
    return std::wstring(admin_check && NeedsAdmin(operations) ? L"#Requires -RunAsAdministrator\r\n" : L"") + L"$ErrorActionPreference = 'Stop'\r\n" +
           (native ? kNativeHelper : L"") + (native ? L"\r\n" : L"") + body;
}

} // namespace regkit::regfile
