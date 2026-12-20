// Copyright (C) 2026 nohuto
// SPDX-License-Identifier: AGPL-3.0-or-later

#include "dialogs/export_dialog.h"

#include "regfile/registry_transfer.h"
#include "resource.h"
#include "ui/feedback.h"
#include "win32/file_dialog.h"
#include "win32/translation.h"

#include <win32ui/dialog/combo_box.h>
#include <win32ui/dialog/dialog_window.h>
#include <win32ui/dialog/file_dialog.h>
#include <win32ui/system/file_io.h>
#include <win32ui/system/paths.h>
#include <win32ui/system/strings.h>
#include <win32ui/window.h>

#include <algorithm>
#include <iterator>
#include <utility>

namespace regkit::editors
{

namespace
{

constexpr regfile::Format kTextFormats[] = {regfile::Format::kReg, regfile::Format::kBatch, regfile::Format::kPowerShell};

bool HiveSelected(HWND dialog)
{
    return SendDlgItemMessageW(dialog, IDC_EXPORT_FORMAT, CB_GETCURSEL, 0, 0) == static_cast<LRESULT>(std::size(kTextFormats));
}

regfile::Format TextFormat(HWND dialog)
{
    const LRESULT index = SendDlgItemMessageW(dialog, IDC_EXPORT_FORMAT, CB_GETCURSEL, 0, 0);
    return index > 0 && index < static_cast<LRESULT>(std::size(kTextFormats)) ? kTextFormats[index] : regfile::Format::kReg;
}

void ApplyFormat(HWND dialog)
{
    const bool hive = HiveSelected(dialog);
    const regfile::Format format = TextFormat(dialog);
    EnableWindow(GetDlgItem(dialog, IDC_EXPORT_RANGE_KEY), !hive);
    EnableWindow(GetDlgItem(dialog, IDC_EXPORT_OPEN_AFTER), !hive);
    if (hive)
    {
        CheckRadioButton(dialog, IDC_EXPORT_RANGE_BRANCH, IDC_EXPORT_RANGE_KEY, IDC_EXPORT_RANGE_BRANCH);
    }
    const HWND open_after = GetDlgItem(dialog, IDC_EXPORT_OPEN_AFTER);
    const LRESULT choice = SendMessageW(open_after, CB_GETCURSEL, 0, 0);
    std::vector<std::wstring> choices = {util::Tr(L"Don't open"), util::Tr(L"In text editor")};
    if (format == regfile::Format::kReg)
    {
        choices.push_back(util::Tr(L"In RegKit"));
    }
    win32ui::SetComboItems(open_after, choices);
    win32ui::SetComboIndex(open_after, static_cast<int>(std::clamp<LRESULT>(choice, 0, static_cast<LRESULT>(choices.size()) - 1)));
    std::wstring path = win32ui::DialogItemText(dialog, IDC_EXPORT_PATH);
    regfile::Format current = regfile::Format::kReg;
    const bool text_path = regfile::FormatFromPath(path, &current);
    const bool hive_path = win32ui::EndsWithInsensitive(path, L".hiv");
    const bool matches = hive ? hive_path : text_path && current == format;
    if ((text_path || hive_path) && !matches)
    {
        path = win32ui::ReplaceFileExtension(std::move(path), hive ? L".hiv" : regfile::FormatExtension(format));
        SetDlgItemTextW(dialog, IDC_EXPORT_PATH, path.c_str());
    }
}

INT_PTR CALLBACK DialogProc(HWND dialog, UINT message, WPARAM wparam, LPARAM lparam)
{
    auto* value = reinterpret_cast<ExportRequest*>(GetWindowLongPtrW(dialog, DWLP_USER));
    if (message == WM_INITDIALOG)
    {
        value = reinterpret_cast<ExportRequest*>(lparam);
        SetWindowLongPtrW(dialog, DWLP_USER, lparam);
        SetDlgItemTextW(dialog, IDC_EXPORT_PATH, value->path.c_str());
        CheckDlgButton(dialog, IDC_EXPORT_RANGE_BRANCH, value->include_subkeys ? BST_CHECKED : BST_UNCHECKED);
        CheckDlgButton(dialog, IDC_EXPORT_RANGE_KEY, value->include_subkeys ? BST_UNCHECKED : BST_CHECKED);
        const HWND open_after = GetDlgItem(dialog, IDC_EXPORT_OPEN_AFTER);
        win32ui::SetComboItems(open_after, {util::Tr(L"Don't open"), util::Tr(L"In text editor"), util::Tr(L"In RegKit")});
        win32ui::SetComboIndex(open_after, static_cast<int>(value->open_after));
        const HWND format = GetDlgItem(dialog, IDC_EXPORT_FORMAT);
        std::vector<std::wstring> formats = {util::Tr(L"Registry File (.reg)"), util::Tr(L"Batch File"), util::Tr(L"PowerShell Script")};
        if (value->allow_hive)
        {
            formats.push_back(util::Tr(L"Registry Hive File"));
        }
        win32ui::SetComboItems(format, formats);
        win32ui::SetComboIndex(format, 0);
        return TRUE;
    }
    if (message != WM_COMMAND || !value)
    {
        return FALSE;
    }
    const int id = LOWORD(wparam);
    if (id == IDC_EXPORT_FORMAT && HIWORD(wparam) == CBN_SELCHANGE)
    {
        ApplyFormat(dialog);
        return TRUE;
    }
    if (id == IDC_EXPORT_BROWSE && HIWORD(wparam) == BN_CLICKED)
    {
        std::wstring path = win32ui::DialogItemText(dialog, IDC_EXPORT_PATH);
        const std::span<const COMDLG_FILTERSPEC> filter = HiveSelected(dialog) ? std::span<const COMDLG_FILTERSPEC>(ui::kHiveFileFilter) : std::span(regfile::kFormatFilters).subspan(static_cast<size_t>(TextFormat(dialog)), 1);
        const DWORD chosen = win32ui::ChooseFileToSave(dialog, {.filters = filter, .initial_name = path, .overwrite_prompt = false}, &path);
        if (ui::ReportUnlessCancelled(dialog, chosen))
        {
            SetDlgItemTextW(dialog, IDC_EXPORT_PATH, path.c_str());
        }
        return TRUE;
    }
    if (id == IDOK)
    {
        value->hive = HiveSelected(dialog);
        value->format = TextFormat(dialog);
        value->path = win32ui::DialogItemText(dialog, IDC_EXPORT_PATH);
        regfile::Format typed = regfile::Format::kReg;
        if (!value->hive && !(regfile::FormatFromPath(value->path, &typed) && typed == value->format))
        {
            value->path = win32ui::EnsureFileExtension(value->path, regfile::FormatExtension(value->format));
        }
        if (value->path.empty())
        {
            ui::ShowError(dialog, util::Tr(L"Select a destination file."));
            return TRUE;
        }
        value->overwrite = !win32ui::IsMissing(value->path.c_str());
        if (value->overwrite && !ui::ConfirmOverwrite(dialog, value->path))
        {
            return TRUE;
        }
        value->include_subkeys = IsDlgButtonChecked(dialog, IDC_EXPORT_RANGE_BRANCH) == BST_CHECKED;
        value->open_after = static_cast<win32::OpenAfter>(std::max<LRESULT>(0, SendDlgItemMessageW(dialog, IDC_EXPORT_OPEN_AFTER, CB_GETCURSEL, 0, 0)));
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

bool ChooseExport(HWND owner, ExportRequest* request)
{
    return win32ui::RunProcDialog(owner, MAKEINTRESOURCEW(IDD_EXPORT_OPTIONS), DialogProc, reinterpret_cast<LPARAM>(request)) == IDOK;
}

bool PublishExport(HWND owner, const ExportRequest& request, HKEY key, const std::wstring& text, DWORD* error)
{
    const std::wstring target = request.overwrite && !key ? request.path : win32ui::ExtendedPath(request.path.c_str());
    const std::wstring staged = request.overwrite ? target : win32ui::JoinPath(win32ui::ParentDirectory(target), win32ui::RandomFileSuffix(L".part"));
    *error = key ? static_cast<DWORD>(SaveKeyToHive(key, L"", 0, staged)) : regfile::SaveRendered(staged, request.format, text);
    if (*error != ERROR_SUCCESS || request.overwrite)
    {
        return *error == ERROR_SUCCESS;
    }
    if (MoveFileExW(staged.c_str(), target.c_str(), MOVEFILE_WRITE_THROUGH))
    {
        return true;
    }
    *error = GetLastError();
    if (*error == ERROR_ALREADY_EXISTS || *error == ERROR_FILE_EXISTS)
    {
        *error = ERROR_SUCCESS;
        if (ui::ConfirmOverwrite(owner, request.path) && (!request.validate || request.validate()))
        {
            if (MoveFileExW(staged.c_str(), target.c_str(), MOVEFILE_REPLACE_EXISTING | MOVEFILE_WRITE_THROUGH))
            {
                return true;
            }
            *error = GetLastError();
        }
    }
    DeleteFileW(staged.c_str());
    return false;
}

} // namespace regkit::editors
