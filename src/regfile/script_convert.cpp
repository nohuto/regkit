// Copyright (C) 2026 nohuto
// SPDX-License-Identifier: AGPL-3.0-or-later

#include "regfile/script_convert.h"

#include "regfile/reg_file.h"
#include "registry/registry_path.h"
#include "registry/value_format.h"
#include "win32/registry_native.h"
#include "win32/translation.h"

#include <win32ui/system/error_text.h>
#include <win32ui/system/file_io.h>
#include <win32ui/system/strings.h>

#include <algorithm>
#include <utility>

namespace regkit::regfile
{

bool FormatFromPath(std::wstring_view path, Format* format)
{
    if (win32ui::EndsWithInsensitive(path, L".reg"))
    {
        *format = Format::kReg;
    }
    else if (win32ui::EndsWithInsensitive(path, L".bat") || win32ui::EndsWithInsensitive(path, L".cmd"))
    {
        *format = Format::kBatch;
    }
    else if (win32ui::EndsWithInsensitive(path, L".ps1"))
    {
        *format = Format::kPowerShell;
    }
    else
    {
        return false;
    }
    return true;
}

const wchar_t* FormatExtension(Format format)
{
    return format == Format::kBatch ? L".bat" : format == Format::kPowerShell ? L".ps1"
                                                                              : L".reg";
}

bool ReadOperations(const std::wstring& path, Format format, std::vector<Operation>* operations, std::wstring* error)
{
    std::wstring content;
    if (!ReadText(path, &content, error) || !ParseText(content, format, operations, error))
    {
        return false;
    }
    if (operations->empty())
    {
        *error = util::TrDetail(L"The file has no registry changes.", path);
        return false;
    }
    return true;
}

bool ParseText(std::wstring_view content, Format format, std::vector<Operation>* operations, std::wstring* error, const std::atomic_bool* cancel)
{
    if (format == Format::kBatch)
    {
        return ParseBatch(content, operations, error, cancel);
    }
    const bool parsed = format == Format::kReg ? ParseOperations(content, operations, cancel, error) : ParsePowerShell(content, operations, error, cancel);
    if (!parsed)
    {
        return false;
    }
    for (Operation& operation : *operations)
    {
        if (cancel && cancel->load())
        {
            return false;
        }
        std::wstring normalized;
        if (!NormalizeKeyPath(operation.path, &normalized))
        {
            *error = util::TrDetail(L"Unsupported root key.", operation.path);
            return false;
        }
        operation.path = std::move(normalized);
    }
    return true;
}

bool ReadRegistry(const std::wstring& key_path, REGSAM view, bool recursive, std::vector<Operation>* operations, std::wstring* error, std::vector<std::wstring>* skipped)
{
    std::wstring path;
    if (!NormalizeKeyPath(registry_path::Normalize(key_path), &path))
    {
        *error = util::Tr(L"Enter a key under HKLM, HKCU, HKCR, HKU or HKCC.");
        return false;
    }
    const size_t split = path.find(L'\\');
    const std::wstring subkey = split == std::wstring::npos ? std::wstring() : path.substr(split + 1);
    const LONG status = ReadRegistryOperations(registry_path::RootFromName(path.substr(0, split)), subkey, path, view, recursive, operations, skipped);
    if (status != ERROR_SUCCESS)
    {
        *error = win32ui::FormatWin32Error(static_cast<DWORD>(status)) + L"\n" + path;
        return false;
    }
    return true;
}

bool SelectKey(const std::wstring& key_path, bool recursive, std::vector<Operation>* operations, std::wstring* error)
{
    std::wstring key;
    if (!NormalizeKeyPath(key_path, &key))
    {
        *error = util::TrDetail(L"Invalid key name.", key_path);
        return false;
    }
    for (Operation& operation : *operations)
    {
        // a deleted ancestor deletes the selected key too
        if (operation.kind == Operation::Kind::kRemoveKey && registry_path::HasComponentPrefix(key, operation.path))
        {
            operation.path = key;
        }
    }
    std::erase_if(*operations, [&](const Operation& operation) {
        return recursive ? !registry_path::HasComponentPrefix(operation.path, key) : !win32ui::EqualsInsensitive(operation.path, key);
    });
    if (operations->empty())
    {
        *error = util::TrDetail(L"The file has no changes for this key.", key);
        return false;
    }
    return true;
}

std::wstring RenderOperations(Format format, const std::vector<Operation>& operations, bool admin_check, std::vector<std::wstring>* skipped, std::vector<size_t>* omitted)
{
    switch (format)
    {
    case Format::kBatch:
        return RenderBatch(operations, admin_check, skipped, omitted);
    case Format::kPowerShell:
        return RenderPowerShell(operations, admin_check, skipped, omitted);
    case Format::kReg:
        break;
    }
    return RenderReg(operations, skipped, omitted);
}

DWORD SaveRendered(const std::wstring& path, Format format, const std::wstring& text)
{
    const bool ascii = std::all_of(text.begin(), text.end(), [](wchar_t character) { return character < 0x80; });
    return win32ui::WriteTextFileAtomic(path.c_str(), text, format == Format::kReg || (format == Format::kPowerShell && !ascii) ? win32ui::TextEncoding::kUtf16 : win32ui::TextEncoding::kUtf8);
}

bool NormalizeKeyPath(std::wstring_view text, std::wstring* path)
{
    text = text.substr(0, text.find_last_not_of(L'\\') + 1);
    const size_t split = text.find(L'\\');
    const HKEY root = registry_path::RootFromName(text.substr(0, split));
    if (!util::IsLocalRoot(root))
    {
        return false;
    }
    *path = registry_path::RootName(root);
    if (split != std::wstring_view::npos)
    {
        path->append(text.substr(split));
    }
    if (text.find(L"\\\\") != std::wstring_view::npos)
    {
        *path = registry_path::Join(registry_path::Split(*path));
    }
    return true;
}

// regedit imports run elevated
bool NeedsAdmin(const std::vector<Operation>& operations)
{
    return std::any_of(operations.begin(), operations.end(), [](const Operation& operation) {
        return !registry_path::HasComponentPrefix(operation.path, L"HKEY_CURRENT_USER");
    });
}

std::vector<std::wstring> MultiStringItems(const std::vector<BYTE>& data)
{
    const std::vector<std::wstring> empty_item{std::wstring()};
    return data == value_format::MultiStringData(empty_item) ? empty_item : value_format::MultiStringItems(data);
}

std::wstring Describe(const Operation& operation, std::wstring_view reason)
{
    std::wstring text = registry_path::Format(operation.path, registry_path::Style::kAbbreviated);
    if (operation.kind == Operation::Kind::kValue || operation.kind == Operation::Kind::kRemoveValue)
    {
        text += L" : " + (operation.value.name.empty() ? std::wstring(util::Tr(L"(Default)")) : operation.value.name);
    }
    return registry_path::DisplayName(text) + L" (" + std::wstring(reason) + L")";
}

} // namespace regkit::regfile
