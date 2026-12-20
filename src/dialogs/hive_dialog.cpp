// Copyright (C) 2026 nohuto
// SPDX-License-Identifier: AGPL-3.0-or-later

#include "dialogs/hive_dialog.h"

#include "dialogs/query_prompts.h"
#include "dialogs/transfer_dialogs.h"
#include "resource.h"
#include "ui/autocomplete.h"
#include "ui/feedback.h"
#include "win32/translation.h"

#include <win32ui/dialog/autocomplete.h>
#include <win32ui/dialog/dialog_window.h>
#include <win32ui/dialog/file_dialog.h>
#include <win32ui/system/error_text.h>
#include <win32ui/system/paths.h>
#include <win32ui/system/process_token.h>
#include <win32ui/window.h>

#include <cwctype>

namespace regkit
{

namespace
{

INT_PTR CALLBACK DialogProc(HWND dialog, UINT message, WPARAM wparam, LPARAM lparam)
{
    auto* root = reinterpret_cast<HKEY*>(GetWindowLongPtrW(dialog, DWLP_USER));
    if (message == WM_INITDIALOG)
    {
        root = reinterpret_cast<HKEY*>(lparam);
        SetWindowLongPtrW(dialog, DWLP_USER, lparam);
        const bool users = *root == HKEY_USERS;
        CheckDlgButton(dialog, IDC_LOAD_HIVE_HKLM, users ? BST_UNCHECKED : BST_CHECKED);
        CheckDlgButton(dialog, IDC_LOAD_HIVE_HKU, users ? BST_CHECKED : BST_UNCHECKED);
        return TRUE;
    }
    if (message != WM_COMMAND || !root)
    {
        return FALSE;
    }
    const int id = LOWORD(wparam);
    if (id == IDC_LOAD_HIVE_BROWSE && HIWORD(wparam) == BN_CLICKED)
    {
        std::wstring path = win32ui::DialogItemText(dialog, IDC_LOAD_HIVE_PATH);
        if (ui::ReportUnlessCancelled(dialog, win32ui::ChooseFileToOpen(dialog, {.filters = ui::kHiveFileFilter}, &path)))
        {
            SetDlgItemTextW(dialog, IDC_LOAD_HIVE_PATH, path.c_str());
            if (win32ui::DialogItemText(dialog, IDC_LOAD_HIVE_NAME).empty())
            {
                SetDlgItemTextW(dialog, IDC_LOAD_HIVE_NAME, win32ui::FileBaseName(path).c_str());
            }
        }
        return TRUE;
    }
    if (id == IDOK)
    {
        const std::wstring file = win32ui::DialogItemText(dialog, IDC_LOAD_HIVE_PATH);
        if (file.empty())
        {
            ui::ShowError(dialog, util::Tr(L"Select a hive file."));
            return TRUE;
        }
        const std::wstring key_name = win32ui::DialogItemText(dialog, IDC_LOAD_HIVE_NAME);
        if (key_name.empty())
        {
            ui::ShowError(dialog, util::Tr(L"Enter a key name for the loaded hive."));
            return TRUE;
        }
        if (key_name.find(L'\\') != std::wstring::npos)
        {
            ui::ShowError(dialog, util::Tr(L"The key name can't contain a backslash."));
            return TRUE;
        }
        *root = IsDlgButtonChecked(dialog, IDC_LOAD_HIVE_HKU) == BST_CHECKED ? HKEY_USERS : HKEY_LOCAL_MACHINE;
        const win32ui::PrivilegeScope privileges({SE_RESTORE_NAME, SE_BACKUP_NAME});
        if (!privileges.held())
        {
            ui::ShowError(dialog, util::Tr(L"Loading a hive needs the backup and restore privileges. Run RegKit elevated."));
            return TRUE;
        }
        const LONG result = RegLoadKeyW(*root, key_name.c_str(), file.c_str());
        if (result != ERROR_SUCCESS)
        {
            ui::ShowError(dialog, win32ui::FormatWin32Error(result));
            return TRUE;
        }
        win32ui::EndDialogWindow(dialog, IDOK);
        return TRUE;
    }
    if (id == IDCANCEL)
    {
        win32ui::EndDialogWindow(dialog, IDCANCEL);
        return TRUE;
    }
    return FALSE;
}

} // namespace

bool LoadHive(HWND owner, HKEY* root)
{
    HKEY selected = *root;
    if (win32ui::RunProcDialog(owner, MAKEINTRESOURCEW(IDD_LOAD_HIVE), DialogProc, reinterpret_cast<LPARAM>(&selected)) != IDOK)
    {
        return false;
    }
    *root = selected;
    return true;
}

} // namespace regkit

namespace regkit::editors
{

namespace
{

INT_PTR CALLBACK SymbolicLinkDialogProc(HWND dlg, UINT msg, WPARAM wparam, LPARAM lparam)
{
    auto* state = reinterpret_cast<SymbolicLinkResult*>(GetWindowLongPtrW(dlg, DWLP_USER));
    switch (msg)
    {
    case WM_INITDIALOG:
        {
            state = reinterpret_cast<SymbolicLinkResult*>(lparam);
            SetWindowLongPtrW(dlg, DWLP_USER, lparam);
            SetDlgItemTextW(dlg, IDC_SYMLINK_NAME, state->name.c_str());
            SetDlgItemTextW(dlg, IDC_SYMLINK_TARGET, state->target.c_str());
            win32ui::AttachAutoComplete(GetDlgItem(dlg, IDC_SYMLINK_TARGET), appearance::SuggestKeys);
            return TRUE;
        }
    case WM_COMMAND:
        switch (LOWORD(wparam))
        {
        case IDOK:
            {
                if (state)
                {
                    state->name = win32ui::DialogItemText(dlg, IDC_SYMLINK_NAME);
                    state->target = win32ui::DialogItemText(dlg, IDC_SYMLINK_TARGET);
                    if (state->name.empty() || state->target.empty())
                    {
                        ui::ShowWarning(dlg, util::Tr(L"Enter a link name and a target key."));
                        return TRUE;
                    }
                    if (state->name.find(L'\\') != std::wstring::npos)
                    {
                        ui::ShowWarning(dlg, util::Tr(L"The link name can't contain a backslash."));
                        return TRUE;
                    }
                }
                win32ui::EndDialogWindow(dlg, IDOK);
                return TRUE;
            }
        case IDC_SYMLINK_BROWSE:
            {
                std::wstring selected;
                if (state && query_prompts::ShowRegistryKey(dlg, &selected) && !selected.empty())
                {
                    if (iswspace(selected.back()))
                    {
                        selected = L"\"" + selected + L"\"";
                    }
                    SetDlgItemTextW(dlg, IDC_SYMLINK_TARGET, selected.c_str());
                }
                return TRUE;
            }
        case IDCANCEL:
            win32ui::EndDialogWindow(dlg, IDCANCEL);
            return TRUE;
        default:
            break;
        }
        break;
    default:
        break;
    }
    return FALSE;
}

} // namespace

bool PromptSymbolicLink(HWND owner, const std::wstring& suggested_name, SymbolicLinkResult* result)
{
    if (!result)
    {
        return false;
    }
    result->name = suggested_name;
    return win32ui::RunProcDialog(owner, MAKEINTRESOURCEW(IDD_NEW_SYMLINK), SymbolicLinkDialogProc, reinterpret_cast<LPARAM>(result)) == IDOK;
}

} // namespace regkit::editors
