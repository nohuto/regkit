// Copyright (C) 2026 nohuto
// SPDX-License-Identifier: AGPL-3.0-or-later

#include "cli/reg_command.h"

#include "regfile/reg_exe_syntax.h"
#include "regfile/reg_file.h"
#include "regfile/registry_transfer.h"
#include "regfile/script_convert.h"
#include "registry/key_algorithms.h"
#include "registry/registry_path.h"
#include "registry/value_format.h"
#include "win32/registry_native.h"
#include "win32/registry_view.h"
#include "win32/translation.h"

#include <win32ui/handle_owner.h>
#include <win32ui/system/console.h>
#include <win32ui/system/error_text.h>
#include <win32ui/system/file_io.h>
#include <win32ui/system/paths.h>
#include <win32ui/system/process_launch.h>
#include <win32ui/system/process_token.h>
#include <win32ui/system/strings.h>

#include <sddl.h>

#include <algorithm>
#include <filesystem>
#include <iterator>
#include <numeric>
#include <optional>
#include <ranges>
#include <utility>

namespace regkit::cli
{

namespace
{

constexpr int kOk = 0;
constexpr int kFailed = 1;

DWORD g_output_error = ERROR_SUCCESS;

bool Print(std::wstring text)
{
    if (g_output_error == ERROR_SUCCESS)
    {
        g_output_error = win32ui::WriteConsoleText(win32ui::ConsoleStream::kOutput, text.append(L"\r\n"));
    }
    return g_output_error == ERROR_SUCCESS;
}

bool PrintError(const std::wstring& text)
{
    const bool prefixed = text.starts_with(L"ERROR: ");
    return win32ui::WriteConsoleText(win32ui::ConsoleStream::kError, (prefixed ? text : L"ERROR: " + text) + L"\r\n") == ERROR_SUCCESS;
}

int Fail(LONG status)
{
    PrintError(status == ERROR_FILE_NOT_FOUND ? L"The system was unable to find the specified registry key or value." : win32ui::FormatWin32Error(static_cast<DWORD>(status)));
    return kFailed;
}

int CommandResult(LONG status = ERROR_SUCCESS)
{
    if (status != ERROR_SUCCESS)
    {
        return Fail(status);
    }
    Print(L"The operation completed successfully.");
    Print(L"");
    return kOk;
}

struct KeyRef
{
    HKEY root = nullptr;
    std::wstring subkey;
    std::wstring display;
    win32ui::UniqueHKey connection;
    HKEY hive = nullptr;
    std::wstring machine;
};

bool ParseKey(const std::wstring& text, KeyRef* key, bool local_only = false)
{
    std::wstring_view view = text;
    std::wstring machine;
    if (view.starts_with(L"\\\\"))
    {
        view.remove_prefix(2);
        const size_t end = view.find(L'\\');
        if (end == 0)
        {
            PrintError(util::Tr(L"Invalid key name."));
            return false;
        }
        machine = std::wstring(view.substr(0, end));
        view = end == std::wstring_view::npos ? std::wstring_view() : view.substr(end + 1);
    }
    view.remove_prefix(std::min(view.size(), view.find_first_not_of(L'\\')));
    const size_t split = view.find(L'\\');
    const std::wstring_view root_name = split == std::wstring_view::npos ? view : view.substr(0, split);
    const HKEY root = registry_path::RootFromName(root_name);
    if (!root || (local_only && !machine.empty() && machine != L"."))
    {
        PrintError(util::TrDetail(L"Invalid key name.", text));
        return false;
    }
    key->root = root;
    key->hive = root;
    wchar_t local[MAX_COMPUTERNAME_LENGTH + 1] = {};
    DWORD local_size = static_cast<DWORD>(_countof(local));
    key->machine = !machine.empty() && machine != L"." && !win32ui::EqualsInsensitive(machine, L"localhost") ? machine : GetComputerNameW(local, &local_size) ? std::wstring(local, local_size)
                                                                                                                                                              : std::wstring();
    key->subkey = split == std::wstring_view::npos ? std::wstring() : std::wstring(view.substr(split + 1));
    key->display = registry_path::JoinSubkey(registry_path::RootName(root), key->subkey);
    key->connection.reset();
    if (!machine.empty() && machine != L".")
    {
        if (root != HKEY_LOCAL_MACHINE && root != HKEY_USERS)
        {
            PrintError(L"A remote machine was specified, the root key must be HKLM or HKU.");
            return false;
        }
        const LONG status = RegConnectRegistryW((L"\\\\" + machine).c_str(), root, key->connection.put());
        if (status != ERROR_SUCCESS)
        {
            Fail(status);
            return false;
        }
        key->root = key->connection.get();
        key->display = L"\\\\" + machine + L"\\" + key->display;
    }
    return true;
}

using reg_exe::IsSwitch;
using reg_exe::Options;

// reg query displays unknown types as none
std::wstring TypeName(DWORD type)
{
    return type > REG_QWORD || type == REG_RESOURCE_REQUIREMENTS_LIST ? L"REG_NONE" : value_format::TypeName(type);
}

bool ParseOptions(const std::vector<std::wstring>& args, Options* options, std::vector<std::wstring>* positional, std::initializer_list<std::wstring_view> allowed, reg_exe::Verb verb = reg_exe::Verb::kOther)
{
    std::wstring error;
    const bool parsed = reg_exe::ParseOptions(args, options, positional, verb, &error);
    for (const std::wstring& name : options->switches)
    {
        const wchar_t* usage = nullptr;
        if ((name == L"se" || (verb == reg_exe::Verb::kAdd && name == L"s")) && options->separator.size() != 1)
        {
            usage = name == L"se" ? util::Tr(L"Type \"REG QUERY /?\" for usage.") : util::Tr(L"Type \"REG ADD /?\" for usage.");
        }
        else if ((name == L"reg:32" || name == L"reg:64") && win32ui::EqualsInsensitive(args.front(), L"load"))
        {
            usage = util::Tr(L"Type \"REG LOAD /?\" for usage.");
        }
        if (usage)
        {
            std::wstring message = util::TrDetail(L"Invalid syntax.", usage);
            message.insert(message.find(L'\n'), 1, L'\r');
            PrintError(message);
            return false;
        }
        if (parsed && std::find(allowed.begin(), allowed.end(), name) == allowed.end())
        {
            PrintError(L"Invalid option: /" + name);
            return false;
        }
    }
    if (!parsed)
    {
        PrintError(error);
    }
    return parsed;
}

std::wstring FormatData(DWORD type, const BYTE* data, DWORD size, const std::wstring& separator = L"\\0")
{
    switch (type)
    {
    case REG_SZ:
    case REG_EXPAND_SZ:
        return value_format::StringText({data, size});
    case REG_MULTI_SZ:
        return win32ui::JoinLines(value_format::MultiStringItems({data, size}), separator);
    case REG_DWORD:
    case REG_DWORD_BIG_ENDIAN:
    case REG_QWORD:
        // reg query displays big endian dwords as little endian
        return win32ui::ToLower(win32ui::FormatHex(value_format::ReadUnsigned({data, size}, type == REG_QWORD ? 8 : 4)));
    default:
        return win32ui::HexBytes({data, size}, L'\0', true);
    }
}

KeyRef ChildRef(const KeyRef& parent, const std::wstring& name)
{
    return {
        .root = parent.root,
        .subkey = registry_path::JoinSubkey(parent.subkey, name),
        .display = parent.display + L"\\" + name,
    };
}

std::wstring ValueName(const RegistryValue& value)
{
    return value.name.empty() ? std::wstring(L"(Default)") : value.name;
}

using registry_backend::KeyContents;

void SelectValue(const Options& options, std::vector<RegistryValue>* values)
{
    if (options.has_value)
    {
        const std::wstring wanted = options.default_value ? std::wstring() : options.value_name;
        std::erase_if(*values, [&](const RegistryValue& value) { return !win32ui::EqualsInsensitive(value.name, wanted); });
    }
}

bool WildcardMatch(std::wstring_view text, std::wstring_view pattern)
{
    size_t t = 0;
    size_t p = 0;
    size_t star = std::wstring_view::npos;
    size_t resume = 0;
    while (t < text.size())
    {
        if (p < pattern.size() && pattern[p] == L'*')
        {
            star = p++;
            resume = t;
        }
        else if (p < pattern.size() && (pattern[p] == L'?' || pattern[p] == text[t]))
        {
            ++t;
            ++p;
        }
        else if (star != std::wstring_view::npos)
        {
            p = star + 1;
            t = ++resume;
        }
        else
        {
            return false;
        }
    }
    while (p < pattern.size() && pattern[p] == L'*')
    {
        ++p;
    }
    return p == pattern.size();
}

struct Query
{
    const Options& options;
    std::wstring pattern = L"*" + (options.case_sensitive ? options.find : win32ui::ToLowerText(options.find)) + L"*";
    std::vector<DWORD> types;
    bool search_keys = false;
    bool search_names = false;
    bool search_data = false;
    size_t matches = 0;
    bool found_value = false;
    bool search = false;
    bool started = false;
    bool skipped = false;

    bool Matches(const std::wstring& text) const
    {
        if (options.exact)
        {
            return options.case_sensitive ? text == options.find : win32ui::EqualsInsensitive(text, options.find);
        }
        return WildcardMatch(options.case_sensitive ? text : win32ui::ToLowerText(text), pattern);
    }

    bool Matches(const RegistryValue& value)
    {
        if (search_names && Matches(value.name))
        {
            return true;
        }
        if (!search_data)
        {
            return false;
        }
        if (!types.empty() && options.data_only)
        {
            return true;
        }
        if ((value.type == REG_DWORD || value.type == REG_QWORD) && value.data.size() >= (value.type == REG_DWORD ? 4u : 8u))
        {
            unsigned long long number = 0;
            memcpy(&number, value.data.data(), value.type == REG_DWORD ? 4 : 8);
            if (!Matches(std::to_wstring(number)))
            {
                return false;
            }
        }
        else if (!Matches(FormatData(value.type, value.data.data(), static_cast<DWORD>(value.data.size()), options.separator)))
        {
            return false;
        }
        matches += !types.empty();
        return true;
    }
};

void PrintHeader(const KeyRef& key)
{
    Print(L"");
    Print(key.display);
}

LONG QueryKey(const KeyRef& key, Query& query, bool name_matched)
{
    const Options& options = query.options;
    const auto wanted_type = [&](DWORD type) {
        return query.types.empty() || std::find(query.types.begin(), query.types.end(), type) != query.types.end();
    };
    KeyContents contents;
    win32ui::UniqueHKey handle;
    const bool single = options.has_value && !options.recurse;
    const REGSAM access = single ? KEY_QUERY_VALUE : registry_backend::kKeyReadAccess;
    LONG status = util::OpenRegistryPath(key.root, key.subkey, access | options.view, false, &handle);
    if (status != ERROR_SUCCESS)
    {
        return status;
    }
    if (single)
    {
        RegistryValue value{options.value_name};
        status = registry_backend::ReadValue(registry_backend::RegistryKeyHandle(std::move(handle)), value.name, &value.type, &value.data);
        if (status != ERROR_SUCCESS && status != ERROR_FILE_NOT_FOUND)
        {
            return status;
        }
        if (status == ERROR_SUCCESS && wanted_type(value.type))
        {
            contents.values.push_back(std::move(value));
        }
    }
    else
    {
        RegistryStore::KeyEnumResult result;
        registry_backend::EnumerateKey(
            registry_backend::RegistryKeyHandle(std::move(handle)),
            true,
            true,
            true,
            &result,
            [&](const ValueInfo& info, const BYTE* data, DWORD size) {
                if (wanted_type(info.type) && (!options.has_value || win32ui::EqualsInsensitive(info.name, options.value_name)))
                {
                    contents.values.push_back({info.name, info.type, data ? std::vector<BYTE>(data, data + size) : std::vector<BYTE>()});
                }
                return true;
            },
            [&](const std::wstring& name) {
                contents.subkeys.push_back(name);
                return true;
            },
            MAXDWORD,
            nullptr
        );
        if (result.error != ERROR_SUCCESS)
        {
            return result.error;
        }
    }
    const bool root = !std::exchange(query.started, true);
    if (root)
    {
        Print(L"");
    }
    const bool typed_key = name_matched && options.keys_only && !query.types.empty();
    if (options.has_find && !options.has_value && !typed_key)
    {
        std::erase_if(contents.values, [&](const RegistryValue& value) { return !query.Matches(value); });
    }
    const bool unset_default = options.default_value && !query.search && contents.values.empty();
    if (unset_default)
    {
        contents.values.push_back({L"", REG_SZ});
    }
    const bool listing = !query.search && !options.has_value;
    const bool key_hit = name_matched && query.types.empty();
    if ((listing && !root) || key_hit || !contents.values.empty())
    {
        Print(key.display);
        for (const RegistryValue& value : contents.values)
        {
            const std::wstring type = TypeName(value.type) + (options.verbose ? L" (" + std::to_wstring(static_cast<LONG>(value.type)) + L")" : std::wstring());
            Print(L"    " + ValueName(value) + L"    " + type + L"    " + (unset_default ? L"(value not set)" : FormatData(value.type, value.data.data(), static_cast<DWORD>(value.data.size()), options.separator)));
        }
        if (!options.keys_only || !contents.values.empty())
        {
            Print(L"");
        }
    }
    query.found_value = query.found_value || !contents.values.empty();
    query.matches += contents.values.size() + key_hit;
    if (listing && !options.recurse)
    {
        for (const auto& child : contents.subkeys)
        {
            Print(ChildRef(key, child).display);
        }
        return ERROR_SUCCESS;
    }
    for (const auto& child : contents.subkeys)
    {
        const bool child_matched = options.has_find && query.search_keys && query.Matches(child);
        const KeyRef child_key = ChildRef(key, child);
        if (!options.recurse)
        {
            if (child_matched && query.types.empty())
            {
                Print(child_key.display);
                ++query.matches;
            }
            continue;
        }
        const LONG child_status = QueryKey(child_key, query, child_matched);
        if (child_status != ERROR_SUCCESS)
        {
            if (child_matched && query.types.empty())
            {
                Print(child_key.display);
                Print(L"");
                ++query.matches;
            }
            PrintError(L"Skipped " + regfile::Describe({regfile::Operation::Kind::kKey, child_key.display}, win32ui::FormatWin32Error(static_cast<DWORD>(child_status))));
            query.skipped = true;
        }
    }
    return ERROR_SUCCESS;
}

int CmdQuery(const std::vector<std::wstring>& args)
{
    Options options;
    std::vector<std::wstring> positional;
    if (!ParseOptions(args, &options, &positional, {L"v", L"ve", L"s", L"se", L"f", L"k", L"d", L"c", L"e", L"t", L"z", L"reg:32", L"reg:64"}, reg_exe::Verb::kQuery))
    {
        return kFailed;
    }
    if (positional.empty())
    {
        PrintError(L"reg query requires a key name.");
        return kFailed;
    }
    if (positional.size() > 1 || (options.value_names && !options.has_find) || ((options.keys_only || options.data_only || options.case_sensitive || options.exact) && !options.has_find))
    {
        PrintError(L"Invalid syntax.");
        return kFailed;
    }
    KeyRef key;
    if (!ParseKey(positional[0], &key))
    {
        return kFailed;
    }
    Query query{options};
    for (const auto field : std::views::split(options.type_text, L','))
    {
        DWORD type = REG_NONE;
        if (!reg_exe::ParseType(std::wstring_view(field.begin(), field.end()), &type))
        {
            PrintError(L"Invalid type: " + options.type_text);
            return kFailed;
        }
        query.types.push_back(type);
    }
    const bool scoped = options.keys_only || options.value_names || options.data_only;
    query.search_keys = !options.has_value && (options.keys_only || (!scoped && query.types.empty()));
    query.search_names = !scoped || options.value_names;
    query.search_data = !scoped || options.data_only;
    query.search = options.has_find || !query.types.empty() || (options.has_value && options.recurse);
    const LONG status = QueryKey(key, query, false);
    if (status != ERROR_SUCCESS)
    {
        return Fail(status);
    }
    if (query.search)
    {
        Print(L"End of search: " + std::to_wstring(query.matches) + L" match(es) found.");
        return query.matches && !query.skipped ? kOk : kFailed;
    }
    if (options.has_value && !query.found_value)
    {
        Print(L"");
        return Fail(ERROR_FILE_NOT_FOUND);
    }
    return query.skipped ? kFailed : kOk;
}

LONG Confirm(const wchar_t* question, std::wstring_view detail)
{
    HANDLE input = GetStdHandle(STD_INPUT_HANDLE);
    if (!input || GetFileType(input) == FILE_TYPE_UNKNOWN)
    {
        // attaching can replace redirected standard handles
        const HANDLE output = GetStdHandle(STD_OUTPUT_HANDLE);
        const HANDLE error = GetStdHandle(STD_ERROR_HANDLE);
        if (!AttachConsole(ATTACH_PARENT_PROCESS))
        {
            return ERROR_REQUIRES_INTERACTIVE_WINDOWSTATION;
        }
        if (GetFileType(output) != FILE_TYPE_UNKNOWN && !SetStdHandle(STD_OUTPUT_HANDLE, output))
        {
            return GetLastError();
        }
        if (GetFileType(error) != FILE_TYPE_UNKNOWN && !SetStdHandle(STD_ERROR_HANDLE, error))
        {
            return GetLastError();
        }
        input = GetStdHandle(STD_INPUT_HANDLE);
    }
    DWORD mode = 0;
    if (!GetConsoleMode(input, &mode))
    {
        return ERROR_REQUIRES_INTERACTIVE_WINDOWSTATION;
    }
    const win32ui::UniqueFile console(CreateFileW(L"CONOUT$", GENERIC_WRITE, FILE_SHARE_READ | FILE_SHARE_WRITE, nullptr, OPEN_EXISTING, 0, nullptr));
    if (!console)
    {
        return GetLastError();
    }
    std::wstring prompt(detail);
    prompt.append(L"\r\n").append(util::Tr(question)).append(L" ");
    for (;;)
    {
        const DWORD error = win32ui::WriteConsoleText(console.get(), prompt);
        if (error != ERROR_SUCCESS)
        {
            return static_cast<LONG>(error);
        }
        wchar_t answer[32] = {};
        DWORD count = 0;
        if (!ReadConsoleW(input, answer, _countof(answer), &count, nullptr) || !count || count == _countof(answer) || answer[0] == 26)
        {
            return ERROR_HANDLE_EOF;
        }
        const std::wstring line = win32ui::TrimWhitespace(std::wstring_view(answer, count));
        if (win32ui::EqualsInsensitive(line, L"y") || win32ui::EqualsInsensitive(line, L"yes"))
        {
            return ERROR_SUCCESS;
        }
        if (win32ui::EqualsInsensitive(line, L"n") || win32ui::EqualsInsensitive(line, L"no"))
        {
            return ERROR_CANCELLED;
        }
    }
}

LONG ConfirmValue(const registry_backend::RegistryKeyHandle& key, const std::wstring& name, std::wstring_view path)
{
    DWORD size = 0;
    const LONG status = key.GetValue(name, nullptr, nullptr, &size);
    if (status == ERROR_FILE_NOT_FOUND)
    {
        return ERROR_SUCCESS;
    }
    if (status != ERROR_SUCCESS)
    {
        return status;
    }
    std::wstring detail(path);
    detail.append(L"\r\n").append(name.empty() ? util::Tr(L"(Default)") : name);
    return Confirm(util::TrNoop(L"Value exists. Overwrite (Yes/No)?"), detail);
}

int CancelCommand(LONG status)
{
    if (status != ERROR_CANCELLED)
    {
        return Fail(status);
    }
    Print(util::Tr(L"The operation was canceled by the user."));
    return kOk;
}

int CmdAdd(const std::vector<std::wstring>& args)
{
    Options options;
    std::vector<std::wstring> positional;
    if (!ParseOptions(args, &options, &positional, {L"v", L"ve", L"t", L"s", L"d", L"f", L"reg:32", L"reg:64"}, reg_exe::Verb::kAdd))
    {
        return kFailed;
    }
    if (positional.empty())
    {
        PrintError(L"reg add requires a key name.");
        return kFailed;
    }
    if (positional.size() > 1)
    {
        PrintError(L"Invalid syntax.");
        return kFailed;
    }
    KeyRef key;
    if (!ParseKey(positional[0], &key))
    {
        return kFailed;
    }

    DWORD value_type = REG_SZ;
    std::vector<BYTE> value_data;
    if (!options.type_text.empty() && !reg_exe::ParseType(options.type_text, &value_type))
    {
        PrintError(L"Invalid type: " + options.type_text);
        return kFailed;
    }
    std::wstring error;
    if (!reg_exe::BuildData(value_type, options.data, options.separator, &value_data, &error))
    {
        PrintError(error);
        return kFailed;
    }

    win32ui::UniqueHKey handle;
    LONG status = util::CreateRegistryKey(key.root, key.subkey, KEY_WRITE | KEY_QUERY_VALUE | options.view, REG_OPTION_NON_VOLATILE, &handle, nullptr);
    if (status != ERROR_SUCCESS)
    {
        return Fail(status);
    }
    const registry_backend::RegistryKeyHandle target(std::move(handle));
    if (!options.force)
    {
        status = ConfirmValue(target, options.value_name, key.display);
        if (status != ERROR_SUCCESS)
        {
            return CancelCommand(status);
        }
    }
    return CommandResult(target.SetValue(options.value_name, value_type, value_data.data(), static_cast<DWORD>(value_data.size())));
}

int CmdDelete(const std::vector<std::wstring>& args)
{
    Options options;
    std::vector<std::wstring> positional;
    if (!ParseOptions(args, &options, &positional, {L"v", L"ve", L"va", L"f", L"reg:32", L"reg:64"}))
    {
        return kFailed;
    }
    if (positional.empty())
    {
        PrintError(L"reg delete requires a key name.");
        return kFailed;
    }
    if (positional.size() > 1)
    {
        PrintError(L"Invalid syntax.");
        return kFailed;
    }
    KeyRef key;
    if (!ParseKey(positional[0], &key))
    {
        return kFailed;
    }

    if (!options.force)
    {
        std::wstring detail = key.display;
        if (options.has_value)
        {
            detail.append(L"\r\n").append(options.value_name.empty() ? util::Tr(L"(Default)") : options.value_name);
        }
        const wchar_t* question = options.all_values  ? util::TrNoop(L"Delete all values (Yes/No)?")
                                  : options.has_value ? util::TrNoop(L"Delete the registry value (Yes/No)?")
                                                      : util::TrNoop(L"Delete this key and all its subkeys (Yes/No)?");
        const LONG status = Confirm(question, detail);
        if (status != ERROR_SUCCESS)
        {
            CancelCommand(status);
            return kFailed;
        }
    }

    if (options.has_value || options.all_values)
    {
        KeyContents contents;
        LONG status = options.all_values ? registry_backend::ReadKeyContents(key.root, key.subkey, options.view, false, &contents) : ERROR_SUCCESS;
        win32ui::UniqueHKey handle;
        if (status == ERROR_SUCCESS)
        {
            status = util::OpenRegistryPath(key.root, key.subkey, KEY_SET_VALUE | options.view, false, &handle);
        }
        if (!options.all_values)
        {
            contents.values.push_back({options.default_value ? std::wstring() : options.value_name});
        }
        const registry_backend::RegistryKeyHandle target(std::move(handle));
        for (size_t index = 0; status == ERROR_SUCCESS && index < contents.values.size(); ++index)
        {
            status = target.DeleteValue(contents.values[index].name);
        }
        return CommandResult(status);
    }

    if (key.subkey.empty())
    {
        PrintError(L"Refusing to delete a registry root.");
        return kFailed;
    }
    win32ui::UniqueHKey target;
    LONG status = util::OpenRegistryPath(
        key.root,
        key.subkey,
        DELETE | KEY_ENUMERATE_SUB_KEYS | KEY_QUERY_VALUE | options.view,
        true,
        &target
    );
    if (status == ERROR_SUCCESS)
    {
        status = util::DeleteRegistryTree(target.get(), options.view);
    }
    return CommandResult(status);
}

LONG CopyTree(const KeyRef& from, const KeyRef& to, const Options& options)
{
    KeyContents contents;
    LONG status = registry_backend::ReadKeyContents(from.root, from.subkey, options.view, true, &contents);
    win32ui::UniqueHKey created;
    if (status == ERROR_SUCCESS)
    {
        const REGSAM access = KEY_WRITE | options.view | (options.force ? 0 : KEY_QUERY_VALUE);
        status = util::CreateRegistryKey(to.root, to.subkey, access, REG_OPTION_NON_VOLATILE, &created, nullptr);
    }
    const registry_backend::RegistryKeyHandle target(std::move(created));
    for (size_t index = 0; status == ERROR_SUCCESS && index < contents.values.size(); ++index)
    {
        const RegistryValue& value = contents.values[index];
        if (!options.force)
        {
            const LONG confirm = ConfirmValue(target, value.name, to.display);
            if (confirm == ERROR_CANCELLED)
            {
                continue;
            }
            if (confirm != ERROR_SUCCESS)
            {
                return confirm;
            }
        }
        status = target.SetValue(value.name, value.type, value.data.data(), static_cast<DWORD>(value.data.size()));
    }
    for (size_t index = 0; options.recurse && status == ERROR_SUCCESS && index < contents.subkeys.size(); ++index)
    {
        const auto& name = contents.subkeys[index];
        const KeyRef child{.root = target.get(), .subkey = name, .display = registry_path::JoinSubkey(to.display, name)};
        status = CopyTree(ChildRef(from, name), child, options);
    }
    return status;
}

int CmdCopy(const std::vector<std::wstring>& args)
{
    Options options;
    std::vector<std::wstring> positional;
    if (!ParseOptions(args, &options, &positional, {L"s", L"f", L"reg:32", L"reg:64"}))
    {
        return kFailed;
    }
    if (positional.size() != 2)
    {
        PrintError(positional.size() < 2 ? L"reg copy requires a source and a destination key." : L"Invalid syntax.");
        return kFailed;
    }
    KeyRef from;
    KeyRef to;
    if (!ParseKey(positional[0], &from) || !ParseKey(positional[1], &to))
    {
        return kFailed;
    }
    bool classes_unreadable = false;
    const auto copy_path = [&](const KeyRef& key) {
        std::wstring root = registry_path::BuildNative({key.hive});
        if (root.empty())
        {
            root = registry_path::RootName(key.hive);
        }
        auto parts = registry_path::Split(key.subkey);
        constexpr std::wstring_view kClasses = L"_Classes";
        if (key.hive == HKEY_USERS && !parts.empty() && win32ui::StartsWithInsensitive(parts.front(), L"S-1-") && win32ui::EndsWithInsensitive(parts.front(), kClasses))
        {
            const std::wstring user = parts.front().substr(0, parts.front().size() - kClasses.size());
            win32ui::UniqueLocal<PSID> sid;
            if (ConvertStringSidToSidW(user.c_str(), sid.put()))
            {
                const RegistryNode classes{key.root, user + L"\\Software\\Classes", {}, options.view};
                std::wstring target;
                const LinkStatus status = RegistryStore::QuerySymbolicLinkTarget(classes, &target);
                const bool unreadable = status != LinkStatus::kNone && target.empty();
                if (unreadable || win32ui::EqualsInsensitive(target, registry_path::JoinSubkey(root, parts.front())))
                {
                    classes_unreadable |= unreadable;
                    parts.front() = classes.subkey;
                }
            }
        }
        return registry_path::JoinSubkey(root, registry_path::Join(parts));
    };
    const std::wstring source = copy_path(from);
    const std::wstring destination = copy_path(to);
    if (win32ui::EqualsInsensitive(from.machine, to.machine) &&
        (options.recurse ? registry_path::HasComponentPrefix(destination, source) : win32ui::EqualsInsensitive(source, destination)))
    {
        if (classes_unreadable)
        {
            return Fail(ERROR_CANTREAD);
        }
        PrintError(L"The registry entry cannot be copied onto itself or into its own subkey.");
        return kFailed;
    }
    return CommandResult(CopyTree(from, to, options));
}

LONG WriteOutput(const std::wstring& path, bool overwrite, const auto& write)
{
    const std::wstring target = win32ui::ExtendedPath(path.c_str());
    const std::wstring staged = win32ui::JoinPath(win32ui::ParentDirectory(target), win32ui::RandomFileSuffix(L".part"));
    win32ui::UniqueFile file(CreateFileW(staged.c_str(), GENERIC_WRITE, 0, nullptr, CREATE_NEW, FILE_ATTRIBUTE_NORMAL, nullptr));
    if (!file)
    {
        return static_cast<LONG>(GetLastError());
    }
    LONG status = write(staged, std::move(file));
    const DWORD flags = MOVEFILE_WRITE_THROUGH | (overwrite ? MOVEFILE_REPLACE_EXISTING : 0);
    int retries = 0;
    while (status == ERROR_SUCCESS && !MoveFileExW(staged.c_str(), target.c_str(), flags))
    {
        const DWORD error = GetLastError();
        bool transient = error == ERROR_SHARING_VIOLATION;
        if (error == ERROR_ACCESS_DENIED)
        {
            const DWORD attributes = GetFileAttributesW(target.c_str());
            transient = attributes == INVALID_FILE_ATTRIBUTES || !(attributes & (FILE_ATTRIBUTE_READONLY | FILE_ATTRIBUTE_DIRECTORY));
        }
        if (!overwrite || !transient || retries == 20)
        {
            status = static_cast<LONG>(error);
            break;
        }
        ++retries;
        Sleep(25);
    }
    if (status != ERROR_SUCCESS)
    {
        DeleteFileW(staged.c_str());
    }
    return status;
}

int ExportKeyToFile(const KeyRef& key, const std::wstring& path, REGSAM view, bool overwrite)
{
    std::vector<std::wstring> skipped;
    LONG status = ERROR_SUCCESS;
    bool write_failed = false;
    const LONG written = WriteOutput(path, overwrite, [&](const std::wstring&, win32ui::UniqueFile file) {
        status = regfile::Writer().WriteRegistryTree(file.get(), key.root, key.subkey, key.display, view, &skipped, &write_failed);
        if (status == ERROR_SUCCESS && !FlushFileBuffers(file.get()))
        {
            return static_cast<LONG>(GetLastError());
        }
        return status;
    });
    for (const std::wstring& entry : skipped)
    {
        PrintError(L"Skipped " + entry);
    }
    if (status != ERROR_SUCCESS && !write_failed)
    {
        PrintError(status == ERROR_FILE_NOT_FOUND ? L"The key doesn't exist: " + key.display : win32ui::FormatWin32Error(static_cast<DWORD>(status)));
        return kFailed;
    }
    if (written != ERROR_SUCCESS)
    {
        PrintError(util::TrError(L"The output file couldn't be written.", static_cast<DWORD>(written)) + L"\n" + path);
        return kFailed;
    }
    return skipped.empty() ? kOk : kFailed;
}

int CmdExportOrSave(const std::vector<std::wstring>& args)
{
    Options options;
    std::vector<std::wstring> positional;
    if (!ParseOptions(args, &options, &positional, {L"f", L"y", L"reg:32", L"reg:64"}))
    {
        return kFailed;
    }
    const bool save = win32ui::EqualsInsensitive(args.front(), L"save");
    if (positional.size() < 2)
    {
        PrintError(save ? L"reg save requires a key name and a file name." : L"reg export requires a key name and a file name.");
        return kFailed;
    }
    if (!save && positional.size() > 2)
    {
        PrintError(L"Invalid syntax.");
        return kFailed;
    }
    KeyRef key;
    if (!ParseKey(positional[0], &key, true))
    {
        return kFailed;
    }
    if (!options.force && !win32ui::IsMissing(positional[1].c_str()))
    {
        const LONG status = Confirm(util::TrNoop(L"File already exists. Overwrite (Yes/No)?"), positional[1]);
        if (status != ERROR_SUCCESS)
        {
            return CancelCommand(status);
        }
        options.force = true;
    }
    if (!save)
    {
        const int result = ExportKeyToFile(key, positional[1], options.view, options.force);
        return result == kOk ? CommandResult() : result;
    }
    const LONG status = WriteOutput(positional[1], options.force, [&](const std::wstring& output, win32ui::UniqueFile file) {
        file.reset();
        return SaveKeyToHive(key.root, key.subkey, options.view, output);
    });
    return CommandResult(status);
}

int CmdImport(const std::vector<std::wstring>& args)
{
    Options options;
    std::vector<std::wstring> positional;
    if (!ParseOptions(args, &options, &positional, {L"reg:32", L"reg:64"}))
    {
        return kFailed;
    }
    if (positional.size() != 1)
    {
        PrintError(positional.empty() ? L"reg import requires a file name." : L"Invalid syntax.");
        return kFailed;
    }
    std::wstring error;
    if (!ImportRegFileFromPath(positional[0], &error, options.view))
    {
        PrintError(error.empty() ? L"Import failed." : error);
        return kFailed;
    }
    return CommandResult();
}

int CmdRestore(const std::vector<std::wstring>& args)
{
    Options options;
    std::vector<std::wstring> positional;
    if (!ParseOptions(args, &options, &positional, {L"reg:32", L"reg:64"}))
    {
        return kFailed;
    }
    if (positional.size() < 2)
    {
        PrintError(L"reg restore requires a key name and a file name.");
        return kFailed;
    }
    KeyRef key;
    if (!ParseKey(positional[0], &key, true))
    {
        return kFailed;
    }
    return CommandResult(RestoreKeyFromHive(key.root, key.subkey, options.view, positional[1]));
}

int CmdHive(const std::vector<std::wstring>& args)
{
    Options options;
    std::vector<std::wstring> positional;
    if (!ParseOptions(args, &options, &positional, {}))
    {
        return kFailed;
    }
    const bool load = win32ui::EqualsInsensitive(args.front(), L"load");
    const size_t count = load ? 2 : 1;
    if (positional.size() != count)
    {
        const wchar_t* missing = load ? L"reg load requires a key name and a file name." : L"reg unload requires a key name.";
        PrintError(positional.size() < count ? missing : L"Invalid syntax.");
        return kFailed;
    }
    KeyRef key;
    if (!ParseKey(positional[0], &key, true))
    {
        return kFailed;
    }
    const win32ui::PrivilegeScope privileges({SE_RESTORE_NAME, SE_BACKUP_NAME});
    return CommandResult(load ? RegLoadKeyW(key.root, key.subkey.c_str(), positional[1].c_str()) : RegUnLoadKeyW(key.root, key.subkey.c_str()));
}

struct Compare
{
    const Options& options;
    bool differs = false;

    void Line(wchar_t mark, const KeyRef& key, const RegistryValue* value)
    {
        const bool equal = mark == L'=';
        differs = differs || !equal;
        const wchar_t output = options.compare_output;
        if (output == L'n' || (output == L'd' && equal) || (output == L's' && !equal))
        {
            return;
        }
        std::wstring line(1, mark);
        if (value)
        {
            line += L" Value: " + key.display + L"  " + ValueName(*value) + L" " + TypeName(value->type) + L" " + FormatData(value->type, value->data.data(), static_cast<DWORD>(value->data.size()));
        }
        else
        {
            line += L" Key: " + key.display;
        }
        Print(line);
    }
};

template <typename Item, typename Name>
class NameIndex
{
  public:
    NameIndex(const std::vector<Item>& items, Name name)
        : items_(items), name_(name), order_(items.size())
    {
        std::iota(order_.begin(), order_.end(), size_t{0});
        std::sort(order_.begin(), order_.end(), [&](size_t a, size_t b) { return win32ui::CompareInsensitive(name_(items_[a]), name_(items_[b])) < 0; });
    }

    const Item* Find(const std::wstring& name) const
    {
        const auto found = std::lower_bound(order_.begin(), order_.end(), name, [&](size_t index, const std::wstring& key) {
            return win32ui::CompareInsensitive(name_(items_[index]), key) < 0;
        });
        return found != order_.end() && win32ui::CompareInsensitive(name_(items_[*found]), name) == 0 ? &items_[*found] : nullptr;
    }

  private:
    const std::vector<Item>& items_;
    Name name_;
    std::vector<size_t> order_;
};

int CompareKeys(const KeyRef& left, const KeyRef& right, Compare& compare, bool top)
{
    const Options& options = compare.options;
    KeyContents left_contents;
    KeyContents right_contents;
    const LONG left_status = registry_backend::ReadKeyContents(left.root, left.subkey, options.view, true, &left_contents);
    const LONG right_status = registry_backend::ReadKeyContents(right.root, right.subkey, options.view, true, &right_contents);
    for (const LONG status : {left_status, right_status})
    {
        if (status != ERROR_SUCCESS)
        {
            return Fail(status);
        }
    }
    SelectValue(options, &left_contents.values);
    SelectValue(options, &right_contents.values);
    if (top && options.has_value && (left_contents.values.empty() || right_contents.values.empty()))
    {
        return Fail(ERROR_FILE_NOT_FOUND);
    }
    const auto value_name = [](const RegistryValue& value) -> const std::wstring& { return value.name; };
    const NameIndex left_values(left_contents.values, value_name);
    const NameIndex right_values(right_contents.values, value_name);
    for (const RegistryValue& value : left_contents.values)
    {
        const RegistryValue* other = right_values.Find(value.name);
        if (other && other->type == value.type && other->data == value.data)
        {
            compare.Line(L'=', left, &value);
            continue;
        }
        compare.Line(L'<', left, &value);
        if (other)
        {
            compare.Line(L'>', right, other);
        }
    }
    for (const RegistryValue& value : right_contents.values)
    {
        if (!left_values.Find(value.name))
        {
            compare.Line(L'>', right, &value);
        }
    }
    if (!options.recurse)
    {
        return kOk;
    }
    const auto key_name = [](const std::wstring& name) -> const std::wstring& { return name; };
    const NameIndex left_keys(left_contents.subkeys, key_name);
    const NameIndex right_keys(right_contents.subkeys, key_name);
    for (const std::wstring& child : left_contents.subkeys)
    {
        if (right_keys.Find(child))
        {
            compare.Line(L'=', ChildRef(left, child), nullptr);
            if (CompareKeys(ChildRef(left, child), ChildRef(right, child), compare, false) == kFailed)
            {
                return kFailed;
            }
        }
    }
    for (const std::wstring& child : left_contents.subkeys)
    {
        if (!right_keys.Find(child))
        {
            compare.Line(L'<', ChildRef(left, child), nullptr);
        }
    }
    for (const std::wstring& child : right_contents.subkeys)
    {
        if (!left_keys.Find(child))
        {
            compare.Line(L'>', ChildRef(right, child), nullptr);
        }
    }
    return kOk;
}

int CmdCompare(const std::vector<std::wstring>& args)
{
    Options options;
    std::vector<std::wstring> positional;
    if (!ParseOptions(args, &options, &positional, {L"v", L"ve", L"oa", L"od", L"os", L"on", L"s", L"reg:32", L"reg:64"}))
    {
        return kFailed;
    }
    if (positional.size() != 2)
    {
        PrintError(positional.size() < 2 ? L"reg compare requires two key names." : L"Invalid syntax.");
        return kFailed;
    }
    KeyRef left;
    KeyRef right;
    if (!ParseKey(positional[0], &left))
    {
        return kFailed;
    }
    std::wstring second = positional[1];
    if (second.starts_with(L"\\\\") && second.find(L'\\', 2) == std::wstring::npos)
    {
        second += L"\\" + registry_path::JoinSubkey(registry_path::RootName(left.hive), left.subkey);
    }
    if (!ParseKey(second, &right))
    {
        return kFailed;
    }
    if (win32ui::EqualsInsensitive(left.display, right.display))
    {
        PrintError(L"The registry entry is being compared with itself.");
        return kFailed;
    }
    Compare compare{options};
    if (CompareKeys(left, right, compare, true) == kFailed)
    {
        return kFailed;
    }
    Print(L"");
    Print(compare.differs ? L"Result Compared:  Different" : L"Result Compared:  Identical");
    CommandResult();
    return compare.differs ? 2 : kOk;
}

struct ControlFlag
{
    const wchar_t* name;
    ULONG bit;
};

constexpr ControlFlag kControlFlags[] = {
    {L"DONT_VIRTUALIZE", util::kKeyDontVirtualize},
    {L"DONT_SILENT_FAIL", util::kKeyDontSilentFail},
    {L"RECURSE_FLAG", util::kKeyRecurseFlag},
};

LONG ApplyFlags(const KeyRef& key, const Options& options, std::optional<ULONG> set)
{
    win32ui::UniqueHKey handle;
    LONG status = util::OpenRegistryPath(key.root, key.subkey, KEY_QUERY_VALUE | KEY_ENUMERATE_SUB_KEYS | (set ? KEY_SET_VALUE : 0) | options.view, false, &handle);
    if (status != ERROR_SUCCESS)
    {
        return status;
    }
    if (set)
    {
        status = util::SetKeyControlFlags(handle.get(), *set);
    }
    else
    {
        ULONG flags = 0;
        status = util::QueryKeyControlFlags(handle.get(), &flags);
        if (status != ERROR_SUCCESS)
        {
            return status;
        }
        PrintHeader(key);
        for (const ControlFlag& flag : kControlFlags)
        {
            Print(std::wstring(L"\tREG_KEY_") + flag.name + ((flags & flag.bit) ? L": SET" : L": CLEAR"));
        }
    }
    if (status != ERROR_SUCCESS || !options.recurse)
    {
        return status;
    }
    KeyContents contents;
    status = registry_backend::ReadKeyContents(key.root, key.subkey, options.view, false, &contents);
    for (size_t index = 0; status == ERROR_SUCCESS && index < contents.subkeys.size(); ++index)
    {
        status = ApplyFlags(ChildRef(key, contents.subkeys[index]), options, set);
    }
    return status;
}

int CmdFlags(const std::vector<std::wstring>& args)
{
    Options options;
    std::vector<std::wstring> positional;
    if (!ParseOptions(args, &options, &positional, {L"s", L"reg:32", L"reg:64"}))
    {
        return kFailed;
    }
    const bool set_verb = positional.size() > 1 && win32ui::EqualsInsensitive(positional[1], L"SET");
    if (positional.empty() || (!set_verb && positional.size() > 1 && (positional.size() > 2 || !win32ui::EqualsInsensitive(positional[1], L"QUERY"))))
    {
        PrintError(L"Invalid syntax.");
        return kFailed;
    }
    KeyRef key;
    if (!ParseKey(positional[0], &key, true))
    {
        return kFailed;
    }
    const std::wstring_view first = std::wstring_view(key.subkey).substr(0, key.subkey.find(L'\\'));
    if (key.connection || key.root != HKEY_LOCAL_MACHINE || !win32ui::EqualsInsensitive(first, L"Software"))
    {
        PrintError(L"This operation can only be performed on subkeys of HKLM\\Software.");
        return kFailed;
    }
    std::optional<ULONG> set;
    if (set_verb)
    {
        set = 0;
        for (size_t index = 2; index < positional.size(); ++index)
        {
            const auto flag = std::find_if(std::begin(kControlFlags), std::end(kControlFlags), [&](const ControlFlag& entry) { return win32ui::EqualsInsensitive(positional[index], entry.name); });
            if (flag == std::end(kControlFlags))
            {
                PrintError(L"Invalid syntax.");
                return kFailed;
            }
            *set |= flag->bit;
        }
    }
    const LONG status = ApplyFlags(key, options, set);
    if (status != ERROR_SUCCESS)
    {
        return Fail(status);
    }
    if (!set)
    {
        Print(L"");
    }
    CommandResult();
    return !set && g_output_error != ERROR_SUCCESS ? kFailed : kOk;
}

int CmdConvert(const std::vector<std::wstring>& args)
{
    Options options;
    std::vector<std::wstring> positional;
    if (!ParseOptions(args, &options, &positional, {L"y"}))
    {
        return kFailed;
    }
    regfile::Format format = regfile::Format::kReg;
    if (positional.size() != 2 || !regfile::FormatFromPath(positional[1], &format))
    {
        PrintError(L"Usage: convert <input> <output> [/y], both .reg, .bat, .cmd or .ps1.");
        return kFailed;
    }
    std::error_code file_error;
    if (win32ui::EqualsInsensitive(positional[0], positional[1]) || std::filesystem::equivalent(positional[0], positional[1], file_error))
    {
        PrintError(util::Tr(L"The output file can't be the input file."));
        return kFailed;
    }
    if (!options.force && !win32ui::IsMissing(positional[1].c_str()))
    {
        PrintError(positional[1] + L" already exists. Use /y to overwrite.");
        return kFailed;
    }
    regfile::Format input = regfile::Format::kReg;
    if (!regfile::FormatFromPath(positional[0], &input))
    {
        PrintError(util::TrDetail(L"Unsupported file type, use .reg, .bat, .cmd or .ps1.", positional[0]));
        return kFailed;
    }
    std::vector<regfile::Operation> operations;
    std::wstring error;
    if (!regfile::ReadOperations(positional[0], input, &operations, &error))
    {
        PrintError(error);
        return kFailed;
    }
    std::vector<std::wstring> skipped;
    const std::wstring text = regfile::RenderOperations(format, operations, true, &skipped);
    for (const std::wstring& entry : skipped)
    {
        PrintError(L"Skipped " + entry);
    }
    const LONG status = WriteOutput(positional[1], options.force, [&](const std::wstring& output, win32ui::UniqueFile file) {
        file.reset();
        return static_cast<LONG>(regfile::SaveRendered(output, format, text));
    });
    if (status != ERROR_SUCCESS)
    {
        PrintError(L"Failed to write " + positional[1]);
        return kFailed;
    }
    if (!skipped.empty())
    {
        return kFailed;
    }
    return CommandResult();
}

void PrintUsage()
{
    Print(L"RegKit command line\n"
          L"\n"
          L"regedit compatible:\n"
          L"  regkit file.reg                 import a .reg file (asks first)\n"
          L"  regkit /s file.reg              import without prompting\n"
          L"  regkit /e file.reg <key>        export a key\n"
          L"  regkit /a file.reg <key>        same as /e, kept for compatibility\n"
          L"  regkit /c /m /l:file /r:file    accepted and ignored (legacy)\n"
          L"\n"
          L"reg.exe compatible (the leading \"reg\" is optional):\n"
          L"  add <key> [/v name | /ve] [/t type] [/s sep] [/d data] [/f]\n"
          L"  delete <key> [/v name | /ve | /va] [/f]\n"
          L"  query <key> [/v [name] | /ve] [/s] [/f data [/k] [/d] [/c] [/e]]\n"
          L"        [/t type[,type]] [/z] [/se separator]\n"
          L"  copy <src> <dst> [/s] [/f]\n"
          L"  export <key> <file.reg> [/f | /y]\n"
          L"  import <file.reg>\n"
          L"  save <key> <file.hiv> [/f | /y] restore <key> <file.hiv>\n"
          L"  load <key> <file.hiv>           unload <key>\n"
          L"  compare <key1> <key2> [/v name | /ve] [/oa | /od | /os | /on] [/s]\n"
          L"  flags <HKLM\\Software\\key> [QUERY | SET [DONT_VIRTUALIZE]\n"
          L"        [DONT_SILENT_FAIL] [RECURSE_FLAG]] [/s]\n"
          L"  /reg:32 | /reg:64               pick the registry view\n"
          L"  --system | --ti | --backup-restore <command>\n"
          L"                                    run the command as SYSTEM, as TrustedInstaller\n"
          L"                                    or with the backup and restore privileges,\n"
          L"                                    combinable, needs an elevated terminal\n"
          L"\n"
          L"RegKit additions:\n"
          L"  regkit <key>                    open the window at that key\n"
          L"  regkit --goto <key>             same, explicit form\n"
          L"  regkit --edit-reg file.reg      open a .reg file in a tab\n"
          L"  regkit convert <in> <out> [/y]  convert between .reg, .bat, .cmd and .ps1\n"
          L"  regkit --install-edit-context-menu\n"
          L"                                    add the Edit with RegKit context menu\n"
          L"  regkit --uninstall-edit-context-menu\n"
          L"                                    remove this executable's context menu\n"
          L"  regkit --install-regedit-replacement [--override]\n"
          L"                                    replace RegEdit with this executable\n"
          L"                                    fails if another program owns RegEdits\n"
          L"                                    Debugger entry, --override replaces it anyway\n"
          L"  regkit --uninstall-regedit-replacement\n"
          L"                                    remove this executable's replacement\n"
          L"  regkit --setting key=value      change a settings.ini entry (repeatable)\n"
          L"  regkit --restart-admin          relaunch elevated (UAC prompt)\n"
          L"  regkit --restart-system         relaunch as SYSTEM\n"
          L"  regkit --restart-ti             relaunch as TrustedInstaller\n"
          L"  regkit --restart-user           start without applying the Always Run as...\n"
          L"  regkit --help                   show this text\n"
          L"\n"
          L"Key names accept HKLM, HKCU, HKCR, HKU, HKCC and their full forms,\n"
          L"and \\\\machine\\HKLM or \\\\machine\\HKU for a remote registry.");
}

using VerbHandler = int (*)(const std::vector<std::wstring>&);

VerbHandler FindVerb(const std::wstring& verb)
{
    struct Verb
    {
        const wchar_t* name;
        VerbHandler run;
    };

    static constexpr Verb kVerbs[] = {
        {L"query", CmdQuery},
        {L"add", CmdAdd},
        {L"delete", CmdDelete},
        {L"copy", CmdCopy},
        {L"export", CmdExportOrSave},
        {L"import", CmdImport},
        {L"save", CmdExportOrSave},
        {L"restore", CmdRestore},
        {L"load", CmdHive},
        {L"unload", CmdHive},
        {L"compare", CmdCompare},
        {L"flags", CmdFlags},
        {L"convert", CmdConvert},
    };
    const auto found = std::ranges::find_if(kVerbs, [&](const Verb& entry) { return win32ui::EqualsInsensitive(verb, entry.name); });
    return found == std::end(kVerbs) ? nullptr : found->run;
}

bool HasBackupRestorePrivileges()
{
    win32ui::UniqueHandle token;
    if (!OpenThreadToken(GetCurrentThread(), TOKEN_QUERY, TRUE, token.put()))
    {
        return false;
    }
    for (const wchar_t* name : {SE_BACKUP_NAME, SE_RESTORE_NAME})
    {
        PRIVILEGE_SET required = {1, PRIVILEGE_SET_ALL_NECESSARY};
        BOOL enabled = FALSE;
        if (!LookupPrivilegeValueW(nullptr, name, &required.Privilege[0].Luid) || !PrivilegeCheck(token.get(), &required, &enabled) || !enabled)
        {
            return false;
        }
    }
    return true;
}

int RunWithRights(VerbHandler run, const std::vector<std::wstring>& args, const std::wstring& option, DWORD (*impersonate)(), bool backup_restore)
{
    if (run == CmdImport && backup_restore)
    {
        return Fail(ERROR_NOT_SUPPORTED);
    }
    if (!win32ui::IsProcessPrivileged())
    {
        PrintError(option + L" needs an elevated terminal.");
        return kFailed;
    }
    std::optional<win32ui::PrivilegeScope> privileges;
    if (backup_restore && !impersonate)
    {
        privileges.emplace(std::initializer_list<const wchar_t*>{SE_BACKUP_NAME, SE_RESTORE_NAME});
    }
    if (impersonate)
    {
        if (const DWORD error = impersonate(); error != ERROR_SUCCESS)
        {
            return Fail(static_cast<LONG>(error));
        }
    }
    const bool ready = !backup_restore || (impersonate ? HasBackupRestorePrivileges() : privileges->held());
    util::SetBackupRestoreMode(backup_restore && ready);
    const int result = ready ? run(args) : Fail(ERROR_PRIVILEGE_NOT_HELD);
    if (impersonate && !RevertToSelf())
    {
        ExitProcess(kFailed);
    }
    return result;
}
} // namespace

bool Execute(const std::vector<std::wstring>& args, int* exit_code)
{
    if (args.empty() || !exit_code)
    {
        return false;
    }

    DWORD (*impersonate)() = nullptr;
    bool backup_restore = false;
    size_t first = 0;
    for (; first < args.size(); ++first)
    {
        if (win32ui::EqualsInsensitive(args[first], L"--system"))
        {
            impersonate = win32ui::ImpersonateSystem;
        }
        else if (win32ui::EqualsInsensitive(args[first], L"--ti"))
        {
            impersonate = win32ui::ImpersonateTrustedInstaller;
        }
        else if (win32ui::EqualsInsensitive(args[first], L"--backup-restore"))
        {
            backup_restore = true;
        }
        else
        {
            break;
        }
    }
    std::vector<std::wstring> verb_args(args.begin() + static_cast<ptrdiff_t>(first), args.end());
    if (!verb_args.empty() && win32ui::EqualsInsensitive(verb_args[0], L"reg"))
    {
        verb_args.erase(verb_args.begin());
    }
    const VerbHandler run = verb_args.empty() ? nullptr : FindVerb(verb_args[0]);
    const size_t help = run ? 1 : 0;
    if (help < verb_args.size())
    {
        const auto& arg = verb_args[help];
        if (IsSwitch(arg, L"?") || IsSwitch(arg, L"h") || IsSwitch(arg, L"-help") || IsSwitch(arg, L"help"))
        {
            PrintUsage();
            *exit_code = g_output_error == ERROR_SUCCESS ? kOk : kFailed;
            return true;
        }
    }
    if (run)
    {
        *exit_code = first == 0 ? run(verb_args) : RunWithRights(run, verb_args, args[0], impersonate, backup_restore);
        if (g_output_error != ERROR_SUCCESS && (run == CmdQuery || run == CmdCompare))
        {
            *exit_code = kFailed;
        }
        return true;
    }

    for (size_t i = 0; i < args.size(); ++i)
    {
        if (IsSwitch(args[i], L"m") || IsSwitch(args[i], L"c") || win32ui::StartsWithInsensitive(args[i], L"/l:") || win32ui::StartsWithInsensitive(args[i], L"/r:"))
        {
            continue;
        }
        if (IsSwitch(args[i], L"s") && i + 1 < args.size())
        {
            std::wstring error;
            if (!ImportRegFileFromPath(args[i + 1], &error))
            {
                PrintError(error.empty() ? L"Import failed." : error);
                *exit_code = kFailed;
            }
            else
            {
                *exit_code = kOk;
            }
            return true;
        }
        if ((IsSwitch(args[i], L"e") || IsSwitch(args[i], L"a")) && i + 1 < args.size())
        {
            KeyRef key;
            *exit_code = kFailed;
            if (i + 2 >= args.size())
            {
                PrintError(L"Exporting the whole registry isn't supported, name a key.");
            }
            else if (ParseKey(args[i + 2], &key, true))
            {
                *exit_code = ExportKeyToFile(key, args[i + 1], win32::kDefaultRegistryView, true);
            }
            return true;
        }
        break;
    }
    return false;
}

bool PrintErrorToTerminal(const std::wstring& text)
{
    return win32ui::AttachTerminal() && PrintError(text);
}

} // namespace regkit::cli
