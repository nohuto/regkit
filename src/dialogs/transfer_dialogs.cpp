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

bool ResolveExportKey(const std::wstring& key_path, REGSAM view, RegistryNode* node, std::wstring* error)
{
    const size_t split = key_path.find(L'\\');
    if (!registry_path::ParseRoot(key_path.substr(0, split), node) || !node->root)
    {
        if (error)
        {
            *error = util::Tr(L"Export supports the standard root keys only.");
        }
        return false;
    }
    if (split != std::wstring::npos)
    {
        node->subkey = key_path.substr(split + 1);
        if (node->subkey.find(registry_path::kNullSymbol) != std::wstring::npos)
        {
            if (error)
            {
                *error = win32ui::FormatWin32Error(ERROR_INVALID_NAME) + L"\n" + key_path;
            }
            return false;
        }
    }
    node->view = view;
    return true;
}

bool SaveExport(const std::wstring& path, regfile::Format format, const std::wstring& text, std::wstring* error)
{
    if (regfile::SaveRendered(path, format, text))
    {
        return true;
    }
    if (error)
    {
        *error = util::TrDetail(L"Failed to write the exported registry file.", path);
    }
    return false;
}

LONG OpenExportKey(const RegistryNode& node, REGSAM access, win32ui::UniqueHKey* key, bool* is_volatile)
{
    const LONG status = util::OpenRegistryPath(node.root, node.subkey, access | ViewOf(node), true, key);
    if (status != ERROR_SUCCESS)
    {
        return status;
    }
    const auto flags = util::QueryKeyFlags(key->get());
    if (!flags && !node.subkey.empty())
    {
        return ERROR_NOT_SUPPORTED;
    }
    if (flags.value_or(0) & util::kKeyFlagLink)
    {
        return ERROR_SYMLINK_CLASS_DISABLED;
    }
    if (is_volatile)
    {
        *is_volatile = (flags.value_or(0) & util::kKeyFlagVolatile) ||
                       (node.root == HKEY_LOCAL_MACHINE && registry_path::InVolatileHive(L"\\REGISTRY\\MACHINE\\" + node.subkey));
    }
    return ERROR_SUCCESS;
}

bool ReadExport(RegistryNode node, bool recurse, const std::vector<std::wstring>& names, std::vector<regfile::Operation>* operations, std::vector<std::wstring>* skipped, std::wstring* error)
{
    using Kind = regfile::Operation::Kind;
    std::vector<std::pair<std::wstring, bool>> pending{{node.subkey, false}};
    for (bool top = true; !pending.empty(); top = false)
    {
        node.subkey = std::move(pending.back().first);
        const bool volatile_parent = pending.back().second;
        pending.pop_back();
        const std::wstring display = registry_path::Build(node);
        win32ui::UniqueHKey key;
        bool is_volatile = false;
        LONG status = ERROR_INVALID_NAME;
        if (node.subkey.find(L'\0') == std::wstring::npos)
        {
            status = OpenExportKey(node, registry_backend::kKeyReadAccess, &key, &is_volatile);
        }
        registry_backend::KeyContents contents;
        if (status == ERROR_SUCCESS)
        {
            status = registry_backend::ReadKeyContents(std::move(key), true, &contents);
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
        for (auto child = contents.subkeys.rbegin(); recurse && child != contents.subkeys.rend(); ++child)
        {
            pending.emplace_back(registry_path::JoinSubkey(node.subkey, *child), volatile_parent || is_volatile);
        }
    }
    return true;
}

}

bool ExportRegFile(HWND owner, const std::wstring& key_path, REGSAM view, bool allow_hive, std::wstring* error, std::wstring* saved_path, win32::OpenAfter* open_after)
{
    static win32::OpenAfter last_open_after = win32::OpenAfter::kNone;
    editors::ExportRequest request;
    request.path = DefaultExportPath(key_path, L".reg");
    request.open_after = last_open_after;
    request.allow_hive = allow_hive;
    editors::ExportResult options;
    if (!editors::ChooseExport(owner, request, &options))
    {
        return false;
    }
    RegistryNode node;
    if (!ResolveExportKey(key_path, view, &node, error))
    {
        return false;
    }
    if (options.hive)
    {
        win32ui::UniqueHKey key;
        const LONG opened = OpenExportKey(node, KEY_READ, &key, nullptr);
        if (opened != ERROR_SUCCESS)
        {
            *error = opened == ERROR_SYMLINK_CLASS_DISABLED ? util::TrDetail(L"A registry link cannot be verified in a hive export.", key_path) : win32ui::FormatWin32Error(opened) + L"\n" + key_path;
            return false;
        }
        const LONG saved = SaveKeyToHive(key.get(), L"", 0, options.path);
        if (saved != ERROR_SUCCESS)
        {
            *error = HiveTransferError(saved, options.path);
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
    if (!options.overwrite && !ui::ConfirmOverwrite(owner, options.path, {}))
    {
        return false;
    }
    if (!SaveExport(options.path, options.format, text, error))
    {
        return false;
    }
    *saved_path = options.path;
    *open_after = options.open_after;
    return true;
}

bool ExportRegFileSelection(HWND owner, const std::wstring& base_key_path, REGSAM view, const std::vector<std::wstring>& value_names, const std::vector<std::wstring>& subkey_names, std::wstring* error, std::wstring* saved_path, win32::OpenAfter* open_after)
{
    if (value_names.empty() && subkey_names.empty())
    {
        if (error)
        {
            *error = util::Tr(L"No data to export.");
        }
        return false;
    }
    const std::wstring first_name =
        !value_names.empty() ? (value_names.front().empty() ? L"Default" : value_names.front()) : subkey_names.front();
    std::wstring path;
    if (!ui::ReportUnlessCancelled(
            owner,
            win32::ChooseFileToSave(owner, regfile::kConvertFilter, ExportFileName(first_name, L".reg"), &path, open_after, true)
        ))
    {
        return false;
    }
    regfile::Format format = regfile::Format::kReg;
    if (!regfile::FormatFromPath(path, &format))
    {
        path = util::EnsureFileExtension(path, L".reg");
    }
    // scripts have no RegKit view
    if (format != regfile::Format::kReg && open_after && *open_after == win32::OpenAfter::kRegKit)
    {
        *open_after = win32::OpenAfter::kEditor;
    }

    std::vector<regfile::Operation> operations;
    std::vector<std::wstring> skipped;
    RegistryNode base;
    if ((!base_key_path.empty() || !value_names.empty()) && !ResolveExportKey(base_key_path, view, &base, error))
    {
        return false;
    }
    if (!value_names.empty() && !ReadExport(base, false, value_names, &operations, &skipped, error))
    {
        return false;
    }
    for (const auto& subkey : subkey_names)
    {
        if (subkey.empty())
        {
            continue;
        }
        RegistryNode node = registry_path::ChildNode(base, subkey);
        if (base_key_path.empty() && !ResolveExportKey(subkey, view, &node, error))
        {
            return false;
        }
        if (!ReadExport(std::move(node), true, {}, &operations, &skipped, error))
        {
            return false;
        }
    }
    if (operations.empty())
    {
        *error = skipped.empty() ? util::Tr(L"No data to export.") : skipped.front();
        return false;
    }
    const std::wstring text = regfile::RenderOperations(format, operations, true, &skipped);
    if (!skipped.empty() && !ui::ConfirmConversionSkips(owner, skipped, util::Tr(L"Export")))
    {
        return false;
    }
    *saved_path = path;
    return SaveExport(path, format, text, error);
}

bool UnloadHive(HWND, HKEY root, const std::wstring& subkey, std::wstring* error)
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
