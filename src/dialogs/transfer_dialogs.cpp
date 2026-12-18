// Copyright (C) 2026 nohuto
// SPDX-License-Identifier: AGPL-3.0-or-later

#include "dialogs/transfer_dialogs.h"

#include "dialogs/export_dialog.h"
#include "regfile/reg_file.h"
#include "regfile/registry_transfer.h"
#include "regfile/script_convert.h"
#include "registry/key_algorithms.h"
#include "registry/registry_path.h"
#include "registry/registry_store.h"
#include "ui/feedback.h"
#include "win32/file_text.h"
#include "win32/process_rights.h"
#include "win32/registry_native.h"
#include "win32/registry_view.h"
#include "win32/shell_paths.h"
#include "win32/text_transform.h"
#include "win32/translation.h"

#include <win32ui/handle_owner.h>
#include <win32ui/system/error_text.h>

#include <algorithm>
#include <utility>
#include <vector>

namespace regkit
{

namespace
{

bool ValidateExportKey(const RegistryNode& node, std::wstring* error)
{
    if (!util::IsLocalRoot(node.root))
    {
        *error = util::Tr(L"Export supports the standard root keys only.");
        return false;
    }
    if (registry_backend::HasNull(node.subkey))
    {
        *error = win32ui::FormatWin32Error(ERROR_INVALID_NAME) + L"\n" + registry_path::Build(node);
        return false;
    }
    return true;
}

bool PublishExport(HWND owner, const editors::ExportRequest& options, HKEY key, const std::wstring& text, std::wstring* error)
{
    const std::wstring target = options.overwrite && !key ? options.path : win32ui::ExtendedPath(options.path.c_str());
    const std::wstring staged = options.overwrite ? target : win32ui::JoinPath(win32ui::ParentDirectory(target), win32ui::RandomFileSuffix(L".part"));
    DWORD status = key ? static_cast<DWORD>(SaveKeyToHive(key, L"", 0, staged)) : regfile::SaveRendered(staged, options.format, text);
    if (status == ERROR_SUCCESS)
    {
        if (options.overwrite || MoveFileExW(staged.c_str(), target.c_str(), MOVEFILE_WRITE_THROUGH))
        {
            return true;
        }
        status = GetLastError();
        if (status == ERROR_ALREADY_EXISTS || status == ERROR_FILE_EXISTS)
        {
            if (!ui::ConfirmOverwrite(owner, options.path))
            {
                DeleteFileW(staged.c_str());
                return false;
            }
            if (MoveFileExW(staged.c_str(), target.c_str(), MOVEFILE_REPLACE_EXISTING | MOVEFILE_WRITE_THROUGH))
            {
                return true;
            }
            status = GetLastError();
        }
        DeleteFileW(staged.c_str());
    }
    *error = key ? HiveTransferError(static_cast<LONG>(status), options.path) : util::TrError(L"Failed to write the exported registry file.", status) + L"\n" + options.path;
    return false;
}

LONG OpenExportKey(HKEY root, const std::wstring& subkey, REGSAM view, REGSAM access, win32ui::UniqueHKey* key, bool* is_volatile)
{
    size_t start = 0;
    for (;;)
    {
        const size_t end = subkey.find(L'\\', start);
        const bool last = end == std::wstring::npos;
        const std::wstring part = subkey.substr(start, end - start);
        win32ui::UniqueHKey child;
        const LONG status = util::OpenRegistryPath(root, part, (last ? access : KEY_QUERY_VALUE) | view, true, &child);
        if (!last && status == ERROR_ACCESS_DENIED)
        {
            // link sources have no children, one child rules out a link without querying values
            const LONG opened = util::OpenRegistryPath(root, part, KEY_ENUMERATE_SUB_KEYS | view, true, &child);
            if (opened != ERROR_SUCCESS)
            {
                return opened;
            }
            wchar_t name[registry_backend::kMaxKeyNameLength + 1];
            DWORD length = ARRAYSIZE(name);
            if (RegEnumKeyExW(child.get(), 0, name, &length, nullptr, nullptr, nullptr, nullptr) != ERROR_SUCCESS)
            {
                return ERROR_ACCESS_DENIED;
            }
        }
        else
        {
            if (status != ERROR_SUCCESS)
            {
                return status;
            }
            const auto flags = util::QueryKeyFlags(child.get());
            if (!flags && !subkey.empty())
            {
                return ERROR_NOT_SUPPORTED;
            }
            if (flags.value_or(0) & util::kKeyFlagLink)
            {
                return ERROR_SYMLINK_CLASS_DISABLED;
            }
            if (last && is_volatile)
            {
                *is_volatile = (flags.value_or(0) & util::kKeyFlagVolatile) != 0;
            }
        }
        *key = std::move(child);
        if (last)
        {
            return ERROR_SUCCESS;
        }
        root = key->get();
        start = end + 1;
    }
}

bool ReadExport(RegistryNode node, bool recurse, const std::vector<std::wstring>& names, std::vector<regfile::Operation>* operations, std::vector<std::wstring>* skipped, std::wstring* error)
{
    using Kind = regfile::Operation::Kind;
    struct Branch
    {
        win32ui::UniqueHKey key;
        size_t length;
        bool is_volatile;
        std::vector<std::wstring> children;
    };
    std::vector<Branch> parents;
    for (bool top = true; top || !parents.empty(); top = false)
    {
        HKEY root = node.root;
        bool volatile_parent = false;
        std::wstring relative;
        if (!top)
        {
            Branch& parent = parents.back();
            if (parent.children.empty())
            {
                parents.pop_back();
                continue;
            }
            root = parent.key.get();
            volatile_parent = parent.is_volatile;
            relative = std::move(parent.children.back());
            parent.children.pop_back();
            node.subkey.resize(parent.length);
            node.subkey = registry_path::JoinSubkey(node.subkey, relative);
        }
        const std::wstring display = registry_path::Build(node);
        win32ui::UniqueHKey key;
        bool is_volatile = false;
        LONG status = OpenExportKey(root, top ? node.subkey : relative, ViewOf(node), registry_backend::kKeyReadAccess, &key, &is_volatile);
        registry_backend::KeyContents contents;
        if (status == ERROR_SUCCESS)
        {
            win32ui::UniqueHKey reader;
            if (recurse)
            {
                status = util::OpenRegistryPath(key.get(), L"", registry_backend::kKeyReadAccess | ViewOf(node), true, &reader);
            }
            if (status == ERROR_SUCCESS)
            {
                status = registry_backend::ReadKeyContents(recurse ? std::move(reader) : std::move(key), true, &contents);
            }
        }
        if (status != ERROR_SUCCESS)
        {
            if (top && status != ERROR_SYMLINK_CLASS_DISABLED)
            {
                if (error)
                {
                    *error = win32ui::FormatWin32Error(status) + L"\n" + display;
                }
                return false;
            }
            const std::wstring reason = status == ERROR_SYMLINK_CLASS_DISABLED ? util::Tr(L"registry symbolic link") : win32ui::FormatWin32Error(status);
            skipped->push_back(regfile::Describe({Kind::kKey, display}, reason));
            continue;
        }
        if (top && node.root == HKEY_LOCAL_MACHINE && registry_path::InVolatileHive(L"\\REGISTRY\\MACHINE\\" + node.subkey))
        {
            is_volatile = true;
        }
        if (is_volatile && !volatile_parent && names.empty())
        {
            skipped->push_back(regfile::Describe({Kind::kKey, display}, util::Tr(L"only the volatile flag of it and its subkeys")));
        }
        if (!names.empty())
        {
            std::erase_if(contents.values, [&](const RegistryValue& value) {
                return std::none_of(names.begin(), names.end(), [&](const std::wstring& name) { return util::EqualsInsensitive(name, value.name); });
            });
            if (contents.values.size() != names.size())
            {
                for (const auto& name : names)
                {
                    if (std::none_of(contents.values.begin(), contents.values.end(), [&](const RegistryValue& value) { return util::EqualsInsensitive(name, value.name); }))
                    {
                        skipped->push_back(regfile::Describe({Kind::kValue, display, {name}}, util::Tr(L"the selected value was not found")));
                    }
                }
            }
            if (contents.values.empty())
            {
                continue;
            }
        }
        regfile::SkipNullNames(display, &contents.values, recurse ? &contents.subkeys : nullptr, skipped);
        operations->push_back({Kind::kKey, display});
        for (auto& value : contents.values)
        {
            operations->push_back({Kind::kValue, display, std::move(value)});
        }
        if (recurse && !contents.subkeys.empty())
        {
            std::ranges::reverse(contents.subkeys);
            parents.push_back({std::move(key), node.subkey.size(), volatile_parent || is_volatile, std::move(contents.subkeys)});
        }
    }
    return true;
}

}

bool ExportRegFile(HWND owner, const RegistryNode& node, bool allow_hive, std::wstring* error, std::wstring* saved_path, win32::OpenAfter* open_after)
{
    static win32::OpenAfter last_open_after = win32::OpenAfter::kNone;
    const std::wstring key_path = registry_path::Build(node);
    editors::ExportRequest options;
    options.path = DefaultExportPath(key_path, L".reg");
    options.open_after = last_open_after;
    options.allow_hive = allow_hive;
    if (!editors::ChooseExport(owner, &options))
    {
        return false;
    }
    if (!ValidateExportKey(node, error))
    {
        return false;
    }
    if (options.hive)
    {
        win32ui::UniqueHKey key;
        const LONG opened = OpenExportKey(node.root, node.subkey, ViewOf(node), KEY_READ, &key, nullptr);
        if (opened != ERROR_SUCCESS)
        {
            *error = opened == ERROR_SYMLINK_CLASS_DISABLED ? util::TrDetail(L"A registry link cannot be verified in a hive export.", key_path) : win32ui::FormatWin32Error(opened) + L"\n" + key_path;
            return false;
        }
        if (!PublishExport(owner, options, key.get(), {}, error))
        {
            return false;
        }
        *saved_path = options.path;
        *open_after = win32::OpenAfter::kNone;
        return true;
    }
    last_open_after = options.open_after;
    std::vector<regfile::Operation> operations;
    std::vector<std::wstring> skipped;
    if (!ReadExport(node, options.include_subkeys, {}, &operations, &skipped, error))
    {
        return false;
    }
    if (operations.empty())
    {
        *error = skipped.front();
        return false;
    }
    const std::wstring text = regfile::RenderOperations(options.format, operations, true, &skipped);
    if (!skipped.empty() && !ui::ConfirmConversionSkips(owner, skipped, util::Tr(L"Export")))
    {
        return false;
    }
    if (!PublishExport(owner, options, nullptr, text, error))
    {
        return false;
    }
    *saved_path = options.path;
    *open_after = options.open_after;
    return true;
}

bool ExportRegFileSelection(HWND owner, const RegistryNode& base, const std::vector<std::wstring>& value_names, const std::vector<std::wstring>& subkey_names, size_t* key_count, size_t* value_count, std::wstring* error, std::wstring* saved_path, win32::OpenAfter* open_after)
{
    const std::wstring first_name =
        !value_names.empty() ? (value_names.front().empty() ? L"Default" : value_names.front()) : subkey_names.front();
    editors::ExportRequest options;
    if (!ui::ReportUnlessCancelled(
            owner,
            win32::ChooseFileToSave(owner, regfile::kConvertFilter, ExportFileName(first_name, L".reg"), &options.path, open_after, true)
        ))
    {
        return false;
    }
    if (!regfile::FormatFromPath(options.path, &options.format))
    {
        options.path = util::EnsureFileExtension(options.path, L".reg");
    }
    if (options.format != regfile::Format::kReg && open_after && *open_after == win32::OpenAfter::kRegKit)
    {
        *open_after = win32::OpenAfter::kEditor;
    }

    std::vector<regfile::Operation> operations;
    std::vector<std::wstring> skipped;
    const bool roots = !base.root && base.root_name.empty() && base.subkey.empty();
    if ((!roots || !value_names.empty()) && !ValidateExportKey(base, error))
    {
        return false;
    }
    if (!value_names.empty() && !ReadExport(base, false, value_names, &operations, &skipped, error))
    {
        return false;
    }
    const size_t values = operations.empty() ? 0 : operations.size() - 1;
    std::vector<size_t> keys;
    for (const auto& subkey : subkey_names)
    {
        if (subkey.empty())
        {
            continue;
        }
        RegistryNode node = registry_path::ChildNode(base, subkey);
        if (roots)
        {
            node.root = registry_path::RootFromName(subkey);
            node.subkey.clear();
        }
        if (!ValidateExportKey(node, error))
        {
            return false;
        }
        const size_t before = operations.size();
        if (!ReadExport(std::move(node), true, {}, &operations, &skipped, error))
        {
            return false;
        }
        if (operations.size() != before)
        {
            keys.push_back(before);
        }
    }
    if (operations.empty())
    {
        *error = skipped.empty() ? util::Tr(L"No data to export.") : skipped.front();
        return false;
    }
    std::vector<size_t> omitted;
    const std::wstring text = regfile::RenderOperations(options.format, operations, true, &skipped, &omitted);
    if (!skipped.empty() && !ui::ConfirmConversionSkips(owner, skipped, util::Tr(L"Export")))
    {
        return false;
    }
    size_t emitted_values = values;
    size_t emitted_keys = keys.size();
    for (const size_t index : omitted)
    {
        if (index > 0 && index <= values)
        {
            --emitted_values;
        }
        else if (std::ranges::binary_search(keys, index))
        {
            --emitted_keys;
        }
    }
    if (!PublishExport(owner, options, nullptr, text, error))
    {
        return false;
    }
    *value_count = emitted_values;
    *key_count = emitted_keys;
    *saved_path = std::move(options.path);
    return true;
}

bool UnloadHive(HKEY root, const std::wstring& subkey, std::wstring* error)
{
    if (subkey.find(L'\0') != std::wstring::npos)
    {
        *error = win32ui::FormatWin32Error(ERROR_INVALID_NAME);
        return false;
    }
    const util::PrivilegeScope privileges({SE_RESTORE_NAME, SE_BACKUP_NAME});
    if (!privileges.held())
    {
        if (error)
        {
            *error = util::Tr(L"Unloading a hive needs the backup and restore privileges. Run RegKit elevated.");
        }
        return false;
    }
    const LONG result = RegUnLoadKeyW(root, subkey.c_str());
    if (result != ERROR_SUCCESS && error)
    {
        *error = win32ui::FormatWin32Error(result);
    }
    return result == ERROR_SUCCESS;
}

}
