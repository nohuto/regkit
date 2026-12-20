// Copyright (C) 2026 nohuto
// SPDX-License-Identifier: AGPL-3.0-or-later

#include "regfile/reg_file.h"

#include "regfile/script_convert.h"
#include "registry/key_algorithms.h"
#include "registry/registry_path.h"
#include "registry/value_format.h"
#include "registry/virtual_registry.h"
#include "win32/translation.h"

#include <win32ui/system/error_text.h>
#include <win32ui/system/file_io.h>
#include <win32ui/system/strings.h>

#include <algorithm>
#include <cstring>
#include <cwctype>
#include <map>
#include <set>
#include <utility>

namespace regkit::regfile
{
namespace
{

constexpr std::wstring_view kHexDigits = L"0123456789abcdefABCDEF";

size_t ParseQuoted(std::wstring_view text, std::wstring* output)
{
    if (!text.starts_with(L'"'))
    {
        return std::wstring_view::npos;
    }
    output->clear();
    bool escaped = false;
    for (size_t index = 1; index < text.size(); ++index)
    {
        const wchar_t character = text[index];
        if (escaped)
        {
            switch (character)
            {
            case L'n':
                output->push_back(L'\n');
                break;
            case L'r':
                output->push_back(L'\r');
                break;
            case L't':
                output->push_back(L'\t');
                break;
            case L'0':
                output->push_back(L'\0');
                break;
            case L'\\':
            case L'"':
                output->push_back(character);
                break;
            // reg.exe skips a value with an unknown escape
            default:
                return std::wstring_view::npos;
            }
            escaped = false;
        }
        else if (character == L'\\')
        {
            escaped = true;
        }
        else if (character == L'"')
        {
            return index + 1;
        }
        else
        {
            output->push_back(character);
        }
    }
    return std::wstring_view::npos;
}

std::wstring Escape(std::wstring_view text)
{
    std::wstring output;
    output.reserve(text.size());
    for (wchar_t character : text)
    {
        if (character == L'\r' || character == L'\n')
        {
            output.append(character == L'\r' ? L"\\r" : L"\\n");
            continue;
        }
        if (character == L'\\' || character == L'"')
        {
            output.push_back(L'\\');
        }
        output.push_back(character);
    }
    return output;
}

void AppendHexLine(std::wstring* output, std::wstring_view prefix, const std::vector<BYTE>& data)
{
    constexpr size_t kHexLineLimit = 77;
    constexpr wchar_t kDigits[] = L"0123456789abcdef";
    output->append(prefix);
    size_t line = prefix.size();
    for (size_t index = 0; index < data.size(); ++index)
    {
        output->push_back(kDigits[data[index] >> 4]);
        output->push_back(kDigits[data[index] & 0x0F]);
        if (index + 1 == data.size())
        {
            break;
        }
        output->push_back(L',');
        line += 3;
        if (line >= kHexLineLimit)
        {
            output->append(L"\\\r\n  ");
            line = 2;
        }
    }
    output->append(L"\r\n");
}

std::wstring ValueNamePrefix(std::wstring_view name)
{
    return name.empty() ? L"@=" : L"\"" + Escape(name) + L"\"=";
}

constexpr std::wstring_view kRegFileHeader = L"Windows Registry Editor Version 5.00\r\n";

} // namespace

void Writer::AppendValue(const Value& value)
{
    const std::wstring name = ValueNamePrefix(value.name);
    std::wstring text;
    if (value.type == REG_SZ && value_format::DecodeString(value.data, &text) && value_format::StringData(text) == value.data &&
        text.find_first_of(L"\r\n") == std::wstring::npos)
    {
        output_.append(name).append(L"\"").append(Escape(text)).append(L"\"\r\n");
        return;
    }
    if (value.type == REG_DWORD && value.data.size() == sizeof(DWORD))
    {
        DWORD number = 0;
        std::memcpy(&number, value.data.data(), sizeof(number));
        wchar_t dword[24] = {};
        swprintf_s(dword, L"dword:%08x\r\n", number);
        output_.append(name).append(dword);
        return;
    }
    wchar_t code[16] = {};
    swprintf_s(code, L"hex(%x):", value.type);
    AppendHexLine(&output_, name + (value.type == REG_BINARY ? L"hex:" : code), value.data);
}

Writer::Writer()
    : output_(kRegFileHeader)
{
}

void Writer::AppendKeyHeader(std::wstring_view prefix, std::wstring_view path)
{
    output_.append(L"\r\n").append(prefix).append(path).append(L"]\r\n");
}

void Writer::AppendRemovedKey(std::wstring_view path)
{
    AppendKeyHeader(L"[-", path);
}

void Writer::AppendRemovedValue(std::wstring_view name)
{
    output_.append(ValueNamePrefix(name)).append(L"-\r\n");
}

void Writer::AppendKey(std::wstring_view path)
{
    AppendKeyHeader(L"[", path);
}

std::wstring Writer::Finish() &&
{
    output_ += L"\r\n";
    return std::move(output_);
}

namespace
{

template <typename Visit>
LONG VisitRegistryTree(HKEY root, const std::wstring& subkey, const std::wstring& display_path, REGSAM view, bool recurse, std::vector<std::wstring>* skipped, bool report_volatility, Visit visit)
{
    if (subkey.find(L'\0') != std::wstring::npos)
    {
        return ERROR_INVALID_NAME;
    }

    struct Pending
    {
        std::wstring subkey;
        std::wstring display;
        bool volatile_parent = false;
        size_t depth = 0;
    };

    std::vector<Pending> pending{{subkey, display_path}};
    while (!pending.empty())
    {
        const Pending current = std::move(pending.back());
        pending.pop_back();
        registry_backend::KeyContents contents;
        bool is_volatile = current.volatile_parent;
        const LONG status = current.depth > kMaxVirtualKeyDepth
                                ? ERROR_CANT_RESOLVE_FILENAME
                                : registry_backend::ReadKeyContents(root, current.subkey, view, true, &contents, report_volatility && !is_volatile ? &is_volatile : nullptr);
        if (status != ERROR_SUCCESS)
        {
            if (current.depth == 0)
            {
                return status;
            }
            if (skipped)
            {
                skipped->push_back(Describe({Operation::Kind::kKey, current.display}, win32ui::FormatWin32Error(static_cast<DWORD>(status))));
            }
            continue;
        }
        if (is_volatile && !current.volatile_parent)
        {
            skipped->push_back(Describe({Operation::Kind::kKey, current.display}, util::Tr(L"only the volatile flag of it and its subkeys")));
        }
        SkipNullNames(current.display, &contents.values, &contents.subkeys, skipped);
        if (const LONG error = visit(current.display, contents))
        {
            return error;
        }
        for (auto child = contents.subkeys.rbegin(); recurse && child != contents.subkeys.rend(); ++child)
        {
            pending.push_back({registry_path::JoinSubkey(current.subkey, *child), current.display + L"\\" + *child, is_volatile, current.depth + 1});
        }
    }
    return ERROR_SUCCESS;
}

} // namespace

void SkipNullNames(std::wstring_view display_path, std::vector<Value>* values, std::vector<std::wstring>* subkeys, std::vector<std::wstring>* skipped)
{
    const auto unaddressable = [&](const std::wstring& name, Operation::Kind kind) {
        if (!registry_backend::HasNull(name))
        {
            return false;
        }
        if (skipped)
        {
            Operation operation{kind, std::wstring(display_path)};
            if (kind == Operation::Kind::kValue)
            {
                operation.value.name = name;
            }
            else
            {
                operation.path += L"\\" + name;
            }
            skipped->push_back(Describe(operation, util::Tr(L"the name contains a null character")));
        }
        return true;
    };
    std::erase_if(*values, [&](const Value& value) { return unaddressable(value.name, Operation::Kind::kValue); });
    if (subkeys)
    {
        std::erase_if(*subkeys, [&](const std::wstring& name) { return unaddressable(name, Operation::Kind::kKey); });
    }
}

LONG Writer::WriteRegistryTree(HANDLE file, HKEY root, const std::wstring& subkey, const std::wstring& display_path, REGSAM view, std::vector<std::wstring>* skipped, bool* write_failed)
{
    *write_failed = false;
    output_.insert(0, 1, L'\uFEFF');
    auto flush = [&]() -> LONG {
        const DWORD bytes = static_cast<DWORD>(output_.size() * sizeof(wchar_t));
        DWORD written = 0;
        if (!WriteFile(file, output_.data(), bytes, &written, nullptr))
        {
            *write_failed = true;
            return static_cast<LONG>(GetLastError());
        }
        output_.clear();
        *write_failed = written != bytes;
        return *write_failed ? ERROR_WRITE_FAULT : ERROR_SUCCESS;
    };
    const LONG status = VisitRegistryTree(root, subkey, display_path, view, true, skipped, false, [&](const std::wstring& display, const registry_backend::KeyContents& contents) -> LONG {
        AppendKey(display);
        for (const Value& value : contents.values)
        {
            AppendValue(value);
            if (output_.size() >= 65536)
            {
                if (const LONG error = flush())
                {
                    return error;
                }
            }
        }
        return output_.size() >= 65536 ? flush() : ERROR_SUCCESS;
    });
    output_ += L"\r\n";
    return status == ERROR_SUCCESS ? flush() : status;
}

LONG ReadRegistryOperations(HKEY root, const std::wstring& subkey, const std::wstring& display_path, REGSAM view, bool recurse, std::vector<Operation>* output, std::vector<std::wstring>* skipped)
{
    return VisitRegistryTree(root, subkey, display_path, view, recurse, skipped, skipped != nullptr, [&](const std::wstring& display, registry_backend::KeyContents& contents) {
        output->push_back({Operation::Kind::kKey, display});
        for (Value& value : contents.values)
        {
            output->push_back({Operation::Kind::kValue, display, std::move(value)});
        }
        return ERROR_SUCCESS;
    });
}

namespace
{

// legacy hex strings use the system code page
std::vector<BYTE> AnsiToUtf16(const std::vector<BYTE>& data)
{
    const std::wstring text = win32ui::MultiByteToWide(std::string_view(reinterpret_cast<const char*>(data.data()), data.size()), CP_ACP);
    std::vector<BYTE> output(text.size() * sizeof(wchar_t));
    std::memcpy(output.data(), text.data(), output.size());
    return output;
}

// the general hex parser accepts punctuation that registry import rejects
bool ParseHexList(std::wstring_view text, std::vector<BYTE>* data)
{
    data->clear();
    data->reserve(text.size() / 3 + 1);
    int digits = 0;
    int byte = 0;
    bool spaced = false;
    for (const wchar_t character : text)
    {
        const int digit = win32ui::HexDigitValue(character);
        if (digit >= 0)
        {
            if (spaced || ++digits > 2)
            {
                return false;
            }
            byte = byte * 16 + digit;
        }
        else if (character == L',' && digits > 0)
        {
            data->push_back(static_cast<BYTE>(byte));
            digits = 0;
            byte = 0;
            spaced = false;
        }
        else if (character == L' ' || character == L'\t')
        {
            spaced = digits > 0;
        }
        else
        {
            return false;
        }
    }
    if (digits > 0)
    {
        data->push_back(static_cast<BYTE>(byte));
    }
    return true;
}

bool ParseValueData(std::wstring_view data_text, bool ansi, Value* value)
{
    if (data_text.front() == L'"')
    {
        std::wstring text;
        if (ParseQuoted(data_text, &text) != data_text.size())
        {
            return false;
        }
        value->type = REG_SZ;
        value->data = value_format::StringData(text);
        return true;
    }
    if (data_text.starts_with(L"dword:"))
    {
        const std::wstring_view digits = win32ui::TrimView(data_text.substr(6));
        if (digits.empty() || digits.size() > 8 || digits.find_first_not_of(kHexDigits) != std::wstring_view::npos)
        {
            return false;
        }
        value->type = REG_DWORD;
        value->data = value_format::UnsignedBytes(win32ui::ParseUnsigned(digits, 16).value_or(0), sizeof(DWORD));
        return true;
    }
    const size_t colon = data_text.find(L':');
    if (!data_text.starts_with(L"hex") || colon == std::wstring::npos)
    {
        return false;
    }
    value->type = REG_BINARY;
    if (colon != 3)
    {
        if (data_text[3] != L'(' || data_text[colon - 1] != L')')
        {
            return false;
        }
        const std::wstring_view type = data_text.substr(4, colon - 5);
        if (type.empty() || type.size() > 8 || type.find_first_not_of(kHexDigits) != std::wstring_view::npos)
        {
            return false;
        }
        value->type = static_cast<DWORD>(win32ui::ParseUnsigned(type, 16).value_or(0));
    }
    if (!ParseHexList(data_text.substr(colon + 1), &value->data))
    {
        return false;
    }
    if (ansi && (value->type == REG_SZ || value->type == REG_EXPAND_SZ || value->type == REG_MULTI_SZ))
    {
        value->data = AnsiToUtf16(value->data);
    }
    return true;
}

template <typename Visit>
bool VisitOperations(std::wstring_view content, const std::atomic_bool* cancel, std::wstring* error, Visit visit)
{
    size_t number = 0;
    size_t entry = 0;
    auto fail = [&](std::wstring_view line) {
        if (error)
        {
            line = win32ui::TrimView(line);
            std::wstring detail = LineError(entry, line.substr(0, 80));
            if (line.size() > 80)
            {
                detail += L"...";
            }
            *error = util::TrDetail(L"The file contains an entry RegKit can't parse.", detail);
        }
        return false;
    };

    bool ansi = false;
    bool in_key = false;
    std::wstring logical;
    auto handle = [&](std::wstring_view raw) {
        const std::wstring_view line = win32ui::TrimView(raw);
        if (line.empty() || line.front() == L';' || win32ui::StartsWithInsensitive(line, L"Windows Registry Editor") || win32ui::StartsWithInsensitive(line, L"REGEDIT4"))
        {
            return true;
        }
        const size_t close = line.rfind(L']');
        if (line.front() == L'[' && close != std::wstring::npos)
        {
            // a closing bracket or trailing space can be part of a key name
            std::wstring path(line.substr(1, close - 1));
            const bool removed = path.starts_with(L'-');
            if (removed)
            {
                path.erase(0, 1);
            }
            if (path.empty() || iswspace(path.front()))
            {
                return fail(line);
            }
            if (path.front() != L'\\' && (path.ends_with(L'\\') || path.find(L"\\\\") != std::wstring::npos))
            {
                path = registry_path::Join(registry_path::Split(path));
            }
            // native import skips abbreviated roots that normalization would accept
            const std::wstring normalized = registry_path::Normalize(path);
            const std::wstring_view root = std::wstring_view(path).substr(0, path.find(L'\\'));
            if (!root.empty() && !normalized.empty() && !win32ui::EqualsInsensitive(root, std::wstring_view(normalized).substr(0, normalized.find(L'\\'))))
            {
                return fail(line);
            }
            in_key = !removed;
            return visit({removed ? Operation::Kind::kRemoveKey : Operation::Kind::kKey, std::move(path)});
        }
        if (!in_key)
        {
            return fail(logical);
        }
        Operation operation{Operation::Kind::kValue};
        const size_t end = line.front() == L'@' ? 1 : ParseQuoted(line, &operation.value.name);
        const size_t equals = line.find_first_not_of(L" \t", end);
        if (equals == std::wstring::npos || line[equals] != L'=')
        {
            return fail(logical);
        }
        const std::wstring_view data_text = win32ui::TrimView(line.substr(equals + 1));
        if (data_text == L"-")
        {
            operation.kind = Operation::Kind::kRemoveValue;
        }
        else if (data_text.empty() || !ParseValueData(data_text, ansi, &operation.value))
        {
            return fail(logical);
        }
        return visit(std::move(operation));
    };

    bool continuing = false;
    bool quoted = false;
    bool escaped = false;
    for (size_t start = 0; start < content.size();)
    {
        if (cancel && cancel->load())
        {
            return false;
        }
        size_t end = content.find(L'\n', start);
        const bool has_newline = end != std::wstring_view::npos;
        if (!has_newline)
        {
            end = content.size();
        }
        std::wstring_view physical = content.substr(start, end - start);
        const bool crlf = !physical.empty() && physical.back() == L'\r';
        if (crlf)
        {
            physical.remove_suffix(1);
        }
        start = end + 1;
        if (logical.empty())
        {
            entry = number + 1;
        }
        if (++number == 1)
        {
            const std::wstring header = win32ui::TrimWhitespace(physical);
            ansi = header == L"REGEDIT4";
            if (!ansi && header != L"Windows Registry Editor Version 5.00")
            {
                return fail(header);
            }
            continue;
        }
        if (continuing)
        {
            const size_t first = physical.find_first_not_of(L" \t");
            physical.remove_prefix(first == std::wstring_view::npos ? physical.size() : first);
            // reg.exe skips comment lines inside a continued value
            if (physical.starts_with(L';'))
            {
                continue;
            }
        }
        const size_t scanned = logical.size();
        logical.append(physical);
        size_t length = logical.size();
        const size_t first = logical.find_first_not_of(L" \t");
        if (quoted || (first != std::wstring::npos && logical[first] != L'[' && logical[first] != L';'))
        {
            for (size_t index = scanned; index < logical.size(); ++index)
            {
                if (escaped)
                {
                    escaped = false;
                }
                else if (quoted && logical[index] == L'\\')
                {
                    escaped = true;
                }
                else if (!quoted && logical[index] == L';')
                {
                    length = index;
                    break;
                }
                else if (logical[index] == L'"')
                {
                    quoted = !quoted;
                }
            }
        }
        // native export writes line feeds as crlf, other exporters wrap strings with a backslash and two spaces
        if (quoted && has_newline)
        {
            if (!logical.empty() && logical.back() == L'\\' && content.substr(start, 2) == L"  ")
            {
                logical.pop_back();
                escaped = !escaped;
                start += 2;
                continuing = false;
                continue;
            }
            logical.push_back(L'\n');
            continuing = false;
            continue;
        }
        while (length && (logical[length - 1] == L' ' || logical[length - 1] == L'\t'))
        {
            --length;
        }
        continuing = !quoted && length && logical[length - 1] == L'\\' && logical[first] != L';' && logical[first] != L'[';
        if (continuing)
        {
            logical.resize(length - 1);
            continue;
        }
        if (!handle(std::wstring_view(logical).substr(0, length)))
        {
            return false;
        }
        logical.clear();
        quoted = false;
        escaped = false;
    }
    return logical.empty() || handle(logical);
}

} // namespace

std::wstring LineError(size_t line, std::wstring_view message)
{
    return std::wstring(util::Tr(L"Line")).append(L" ").append(std::to_wstring(line)).append(L": ").append(message);
}

bool ParseOperations(std::wstring_view content, std::vector<Operation>* output, const std::atomic_bool* cancel, std::wstring* error)
{
    if (!output)
    {
        return false;
    }
    output->clear();
    size_t retained = 0;
    return VisitOperations(content, cancel, error, [&](Operation&& operation) {
        if (operation.kind == Operation::Kind::kValue || operation.kind == Operation::Kind::kRemoveValue)
        {
            operation.path = output->back().path;
        }
        const size_t bytes = sizeof(Operation) + (operation.path.size() + operation.value.name.size()) * sizeof(wchar_t) + operation.value.data.size();
        if (bytes > kMaxRetained - retained)
        {
            output->clear();
            if (error)
            {
                *error = util::Tr(L"Input is too large to decode.");
            }
            return false;
        }
        retained += bytes;
        output->push_back(std::move(operation));
        return true;
    });
}

bool Parse(std::wstring_view content, Document* output, const std::atomic_bool* cancel, std::wstring* error)
{
    if (!output)
    {
        return false;
    }
    output->keys.clear();
    output->key_order.clear();
    std::map<std::wstring, size_t> positions;
    size_t indexed = 0;
    Key* current = nullptr;
    const bool parsed = VisitOperations(content, cancel, error, [&](Operation&& operation) {
        if (operation.kind == Operation::Kind::kKey || operation.kind == Operation::Kind::kRemoveKey)
        {
            auto [iterator, inserted] = output->keys.try_emplace(win32ui::ToLower(operation.path));
            if (inserted)
            {
                output->key_order.push_back(std::move(operation.path));
            }
            current = &iterator->second;
            if (operation.kind == Operation::Kind::kKey)
            {
                current->recreated = current->removed;
                current->created_parent = true;
                return true;
            }
            current->values.clear();
            current->removed_values.clear();
            current->removed = true;
            current->recreated = false;
            for (; indexed < output->key_order.size(); ++indexed)
            {
                positions.emplace(win32ui::ToLower(output->key_order[indexed]), indexed);
            }
            const std::wstring prefix = iterator->first + L"\\";
            auto child = positions.lower_bound(prefix);
            while (child != positions.end() && child->first.starts_with(prefix))
            {
                const auto descendant = output->keys.extract(child->first);
                current->created_parent |= descendant.mapped().created_parent;
                output->key_order[child->second].clear();
                child = positions.erase(child);
            }
        }
        else if (operation.kind == Operation::Kind::kRemoveValue)
        {
            current->values.erase(win32ui::ToLower(operation.value.name));
            current->removed_values.push_back(std::move(operation.value.name));
        }
        else
        {
            current->values[win32ui::ToLower(operation.value.name)] = std::move(operation.value);
        }
        return true;
    });
    if (!parsed)
    {
        output->keys.clear();
        output->key_order.clear();
    }
    else if (output->key_order.size() != output->keys.size())
    {
        std::erase(output->key_order, L"");
    }
    return parsed;
}

bool ReadText(const std::wstring& path, std::wstring* content, std::wstring* error, const std::atomic_bool* cancel)
{
    // parsing peaks at 3 to 8 times file size, 32 bit processes run out above about 600 MiB
    constexpr uint64_t kMaxBytes = sizeof(void*) == 8 ? 1024ull << 20 : 256ull << 20;
    win32ui::TextEncoding encoding = win32ui::TextEncoding::kUtf16;
    const DWORD code = win32ui::ReadTextFile(path.c_str(), content, kMaxBytes, true, &encoding, cancel);
    if (code == ERROR_CANCELLED || (cancel && cancel->load()))
    {
        return false;
    }
    // reg.exe reads a .reg file without a BOM as ANSI, also when its bytes are valid UTF-8
    if (code == ERROR_SUCCESS && encoding == win32ui::TextEncoding::kUtf8 && (content->starts_with(L"REGEDIT4") || content->starts_with(L"Windows Registry Editor")) &&
        std::any_of(content->begin(), content->end(), [](wchar_t character) { return character > 0x7F; }))
    {
        *content = win32ui::MultiByteToWide(win32ui::WideToUtf8(*content).value_or(std::string()), CP_ACP);
    }
    if (code == ERROR_SUCCESS && !content->empty())
    {
        return true;
    }
    if (error)
    {
        *error = code == ERROR_FILE_TOO_LARGE ? util::TrDetail(L"The file is larger than RegKit can load.", path)
                 : code == ERROR_SUCCESS      ? util::TrDetail(L"The file has no registry changes.", path)
                                              : util::TrDetail(L"Failed to read registry file.", win32ui::FileReadErrorText(code) + L"\r\n" + path);
    }
    return false;
}

bool Load(const std::wstring& path, Document* output, std::wstring* error, const std::atomic_bool* cancel)
{
    std::wstring content;
    return ReadText(path, &content, error, cancel) && Parse(content, output, cancel, error);
}

std::wstring RenderReg(const std::vector<Operation>& operations, std::vector<std::wstring>* skipped, std::vector<size_t>* omitted)
{
    Writer writer;
    const std::wstring* current = nullptr;
    const bool track_keys = std::ranges::any_of(operations, [](const Operation& operation) { return operation.kind == Operation::Kind::kRemoveValue; });
    std::set<std::wstring> created;
    for (size_t index = 0; index < operations.size(); ++index)
    {
        const Operation& operation = operations[index];
        if (operation.kind == Operation::Kind::kRemoveKey)
        {
            if (!created.empty())
            {
                const std::wstring prefix = win32ui::ToLower(operation.path) + L"\\";
                const size_t before = created.size();
                auto child = created.lower_bound(prefix);
                while (child != created.end() && child->starts_with(prefix))
                {
                    child = created.erase(child);
                }
                if (created.size() != before && operation.path.find(L'\\') != std::wstring::npos)
                {
                    created.insert(registry_path::Parent(prefix) + L"\\");
                }
            }
            writer.AppendRemovedKey(operation.path);
            current = nullptr;
            continue;
        }
        if (!current || *current != operation.path)
        {
            if (track_keys && operation.path.find(L'\\') != std::wstring::npos)
            {
                const std::wstring path = win32ui::ToLower(operation.path) + L"\\";
                const auto found = created.lower_bound(path);
                if (operation.kind == Operation::Kind::kRemoveValue && (found == created.end() || !found->starts_with(path)))
                {
                    skipped->push_back(Describe(operation, util::Tr(L"deleting the value would create a missing key")));
                    if (omitted)
                    {
                        omitted->push_back(index);
                    }
                    continue;
                }
                created.insert(found, path);
            }
            writer.AppendKey(operation.path);
            current = &operation.path;
        }
        if (operation.kind == Operation::Kind::kValue)
        {
            writer.AppendValue(operation.value);
        }
        else if (operation.kind == Operation::Kind::kRemoveValue)
        {
            writer.AppendRemovedValue(operation.value.name);
        }
    }
    return std::move(writer).Finish();
}

bool LoadVirtualRoots(const std::wstring& path, std::vector<std::shared_ptr<VirtualRegistryData>>* roots, std::wstring* error, const std::atomic_bool* cancel)
{
    roots->clear();
    Document document;
    if (!Load(path, &document, error, cancel))
    {
        return false;
    }
    std::unordered_map<std::wstring, VirtualRegistryData*> by_root;
    for (const auto& source_path : document.key_order)
    {
        if (cancel && cancel->load())
        {
            return false;
        }
        const std::wstring normalized = registry_path::Normalize(source_path);
        const std::wstring_view key_path = normalized.empty() ? source_path : normalized;
        const std::wstring_view root_name = key_path.substr(0, key_path.find(L'\\'));
        const auto source = document.keys.find(win32ui::ToLower(source_path));
        if (root_name.empty() || source == document.keys.end())
        {
            continue;
        }
        VirtualRegistryData*& data = by_root[win32ui::ToLower(root_name)];
        if (!data)
        {
            data = roots->emplace_back(std::make_shared<VirtualRegistryData>()).get();
            data->root = std::make_unique<VirtualRegistryKey>();
            data->root->name = root_name;
        }
        // normalization trims trailing spaces from key names
        const size_t source_slash = source_path.find(L'\\');
        const std::vector<std::wstring> parts = registry_path::Split(source_slash == std::wstring::npos ? L"" : std::wstring_view(source_path).substr(source_slash + 1));
        if (parts.size() > kMaxVirtualKeyDepth)
        {
            *error = util::TrDetail(L"Invalid key name.", source_path);
            return false;
        }
        VirtualRegistryKey* target = data->root.get();
        VirtualRegistryKey* parent = nullptr;
        for (const std::wstring& part : parts)
        {
            auto& child = target->children[win32ui::ToLower(part)];
            if (!child)
            {
                child = std::make_unique<VirtualRegistryKey>();
                child->name = part;
            }
            parent = target;
            target = child.get();
        }
        Key& key = source->second;
        target->values.merge(key.values);
        target->removed_values.insert(target->removed_values.end(), key.removed_values.begin(), key.removed_values.end());
        target->removed |= key.removed;
        target->create |= !key.removed || key.recreated;
        // removing a subtree keeps any ancestors created along the way
        if (!target->create && key.created_parent && parts.size() > 1)
        {
            parent->create = true;
        }
    }
    return true;
}

} // namespace regkit::regfile
