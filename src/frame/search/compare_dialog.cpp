// Copyright (C) 2026 nohuto
// SPDX-License-Identifier: AGPL-3.0-or-later

#include "frame/search/compare_dialog.h"

#include "frame/window_detail.h"
#include "regfile/reg_file.h"
#include "registry/registry_path.h"
#include "resource.h"
#include "ui/autocomplete.h"
#include "ui/feedback.h"
#include "win32/file_dialog.h"
#include "win32/translation.h"
#include "workspace/dialog_state.h"

#include <win32ui/dialog/autocomplete.h>
#include <win32ui/dialog/combo_box.h>
#include <win32ui/dialog/dialog_layout.h>
#include <win32ui/dialog/dialog_window.h>
#include <win32ui/dialog/file_dialog.h>
#include <win32ui/handle_owner.h>
#include <win32ui/system/paths.h>

#include <commctrl.h>
#include <shellapi.h>

namespace regkit::command_detail
{

using namespace window_detail;

namespace
{

const wchar_t* CompareSourceLabel(CompareSourceType type)
{
    switch (type)
    {
    case CompareSourceType::kRegFile:
        return util::Tr(L"Reg File");
    case CompareSourceType::kNetwork:
        return util::Tr(L"Network Registry");
    case CompareSourceType::kOfflineHive:
        return util::Tr(L"Offline Hive");
    default:
        return util::Tr(L"Registry");
    }
}

CompareSourceType CompareSourceFromIndex(int index)
{
    if (index < static_cast<int>(CompareSourceType::kRegistry) || index > static_cast<int>(CompareSourceType::kNetwork))
    {
        return CompareSourceType::kRegistry;
    }
    return static_cast<CompareSourceType>(index);
}

std::vector<std::wstring> ExtractRegFileKeys(const regfile::Document& data)
{
    std::vector<std::wstring> keys = data.key_order;
    registry_path::SortNames(&keys);
    return keys;
}

void SetComboSelection(HWND combo, const std::wstring& value)
{
    if (!win32ui::SelectComboText(combo, value.c_str()) && combo && SendMessageW(combo, CB_GETCOUNT, 0, 0) > 0)
    {
        SendMessageW(combo, CB_SETCURSEL, 0, 0);
    }
}

void ToggleCompareControls(HWND dlg, bool left, CompareSourceType type)
{
    int file_id = left ? IDC_COMPARE_LEFT_FILE : IDC_COMPARE_RIGHT_FILE;
    int label_id = left ? IDC_COMPARE_LEFT_FILE_LABEL : IDC_COMPARE_RIGHT_FILE_LABEL;
    int browse_id = left ? IDC_COMPARE_LEFT_BROWSE : IDC_COMPARE_RIGHT_BROWSE;
    const bool network = type == CompareSourceType::kNetwork;
    const bool local = type == CompareSourceType::kRegistry;
    EnableWindow(GetDlgItem(dlg, file_id), !local);
    EnableWindow(GetDlgItem(dlg, browse_id), !local);
    SetDlgItemTextW(dlg, label_id, network ? util::Tr(L"Computer:") : util::Tr(L"File:"));
}

bool ReadFileKeys(CompareDialogSelection* side, const std::wstring& path, std::wstring* error)
{
    // deny writes and replacement while the path based loader reads this revision
    const win32ui::UniqueFile file(CreateFileW(win32ui::ExtendedPath(path.c_str()).c_str(), GENERIC_READ, FILE_SHARE_READ, nullptr, OPEN_EXISTING, FILE_ATTRIBUTE_NORMAL, nullptr));
    BY_HANDLE_FILE_INFORMATION revision = {};
    FILE_BASIC_INFO basic = {};
    const bool known = file && GetFileInformationByHandle(file.get(), &revision) &&
                       (revision.nFileIndexHigh || revision.nFileIndexLow) &&
                       GetFileInformationByHandleEx(file.get(), FileBasicInfo, &basic, sizeof(basic)) && basic.ChangeTime.QuadPart;
    if (known && side->document && path == side->file_path && side->change_time.QuadPart == basic.ChangeTime.QuadPart &&
        revision.dwVolumeSerialNumber == side->revision.dwVolumeSerialNumber &&
        revision.nFileIndexHigh == side->revision.nFileIndexHigh && revision.nFileIndexLow == side->revision.nFileIndexLow &&
        revision.nFileSizeHigh == side->revision.nFileSizeHigh && revision.nFileSizeLow == side->revision.nFileSizeLow &&
        CompareFileTime(&revision.ftLastWriteTime, &side->revision.ftLastWriteTime) == 0)
    {
        return true;
    }
    auto data = std::make_shared<regfile::Document>();
    if (!regfile::Load(path, data.get(), error))
    {
        return false;
    }
    if (data->key_order.empty())
    {
        *error = util::Tr(L"No registry keys were found in the .reg file.");
        return false;
    }
    side->file_path = path;
    side->revision = revision;
    side->change_time = basic.ChangeTime;
    side->document = std::move(data);
    return true;
}

bool FileHasPath(const regfile::Document& data, const std::wstring& path)
{
    return std::ranges::any_of(data.key_order, [&](const std::wstring& key) {
        if (registry_path::HasComponentPrefix(key, path))
        {
            return true;
        }
        if (!registry_path::HasComponentPrefix(path, key))
        {
            return false;
        }
        const auto& parent = data.keys.at(ToLower(key));
        return parent.removed && !parent.recreated;
    });
}

void PopulateFileKeys(HWND dlg, bool left, CompareDialogSelection* side, bool browse)
{
    const std::wstring path = TrimWhitespace(util::DialogItemText(dlg, left ? IDC_COMPARE_LEFT_FILE : IDC_COMPARE_RIGHT_FILE));
    if (path.empty())
    {
        return;
    }
    std::wstring error;
    const auto previous = side->document;
    if (!ReadFileKeys(side, path, &error))
    {
        if (browse && !error.empty())
        {
            ui::ShowError(dlg, error);
        }
        return;
    }
    if (!browse && previous == side->document)
    {
        return;
    }
    const auto keys = ExtractRegFileKeys(*side->document);
    HWND combo = GetDlgItem(dlg, left ? IDC_COMPARE_LEFT_KEY : IDC_COMPARE_RIGHT_KEY);
    const std::wstring current = browse ? std::wstring() : util::WindowText(combo);
    win32ui::SetComboItems(combo, keys);
    if (!current.empty())
    {
        SetComboSelection(combo, current);
    }
    else
    {
        SendMessageW(combo, CB_SETCURSEL, 0, 0);
        SetDlgItemTextW(dlg, left ? IDC_COMPARE_LEFT_KEY : IDC_COMPARE_RIGHT_KEY, keys.front().c_str());
    }
}

INT_PTR CALLBACK CompareDialogProc(HWND dlg, UINT msg, WPARAM wparam, LPARAM lparam)
{
    auto* state = reinterpret_cast<CompareDialogDefaults*>(GetWindowLongPtrW(dlg, DWLP_USER));
    switch (msg)
    {
    case WM_INITDIALOG:
        {
            state = reinterpret_cast<CompareDialogDefaults*>(lparam);
            SetWindowLongPtrW(dlg, DWLP_USER, reinterpret_cast<LONG_PTR>(state));
            if (!state)
            {
                return TRUE;
            }
            for (const int id : {IDC_COMPARE_LEFT_SOURCE, IDC_COMPARE_RIGHT_SOURCE})
            {
                win32ui::SetComboItems(GetDlgItem(dlg, id), {CompareSourceLabel(CompareSourceType::kRegistry), CompareSourceLabel(CompareSourceType::kRegFile), CompareSourceLabel(CompareSourceType::kOfflineHive), CompareSourceLabel(CompareSourceType::kNetwork)});
            }

            SetComboSelection(GetDlgItem(dlg, IDC_COMPARE_LEFT_SOURCE), CompareSourceLabel(state->left.type));
            SetComboSelection(GetDlgItem(dlg, IDC_COMPARE_RIGHT_SOURCE), CompareSourceLabel(state->right.type));
            SetDlgItemTextW(dlg, IDC_COMPARE_LEFT_FILE, state->left.file_path.c_str());
            SetDlgItemTextW(dlg, IDC_COMPARE_RIGHT_FILE, state->right.file_path.c_str());
            SetDlgItemTextW(dlg, IDC_COMPARE_LEFT_KEY, state->left.key_path.c_str());
            SetDlgItemTextW(dlg, IDC_COMPARE_RIGHT_KEY, state->right.key_path.c_str());
            CheckDlgButton(dlg, IDC_COMPARE_LEFT_RECURSIVE, state->left.recursive ? BST_CHECKED : BST_UNCHECKED);
            CheckDlgButton(dlg, IDC_COMPARE_RIGHT_RECURSIVE, state->right.recursive ? BST_CHECKED : BST_UNCHECKED);
            int filter_id = IDC_COMPARE_SHOW_DIFFERENCES;
            if (state->filter == search::compare::RowFilter::kMatches)
            {
                filter_id = IDC_COMPARE_SHOW_MATCHING;
            }
            else if (state->filter == search::compare::RowFilter::kAll)
            {
                filter_id = IDC_COMPARE_SHOW_BOTH;
            }
            CheckRadioButton(dlg, IDC_COMPARE_SHOW_DIFFERENCES, IDC_COMPARE_SHOW_BOTH, filter_id);

            for (const bool left : {true, false})
            {
                auto& side = left ? state->left : state->right;
                if (side.type == CompareSourceType::kRegFile)
                {
                    PopulateFileKeys(dlg, left, &side, false);
                }
                HWND combo = GetDlgItem(dlg, left ? IDC_COMPARE_LEFT_KEY : IDC_COMPARE_RIGHT_KEY);
                HWND source = GetDlgItem(dlg, left ? IDC_COMPARE_LEFT_SOURCE : IDC_COMPARE_RIGHT_SOURCE);
                win32ui::AttachAutoComplete(combo, [combo, source](const std::wstring& text) -> std::vector<std::wstring> {
                    switch (CompareSourceFromIndex(static_cast<int>(SendMessageW(source, CB_GETCURSEL, 0, 0))))
                    {
                    case CompareSourceType::kRegistry:
                        return appearance::SuggestKeys(text);
                    case CompareSourceType::kRegFile:
                        return win32ui::SuggestComboPaths(combo, text);
                    default:
                        return {};
                    }
                });
            }

            ToggleCompareControls(dlg, true, state->left.type);
            ToggleCompareControls(dlg, false, state->right.type);
            win32ui::FitDialogText(dlg);
            win32ui::MatchComboHeights(GetDlgItem(dlg, IDC_COMPARE_LEFT_FILE), {GetDlgItem(dlg, IDC_COMPARE_LEFT_SOURCE), GetDlgItem(dlg, IDC_COMPARE_LEFT_KEY), GetDlgItem(dlg, IDC_COMPARE_RIGHT_SOURCE), GetDlgItem(dlg, IDC_COMPARE_RIGHT_KEY)});
            return TRUE;
        }
    case WM_COMMAND:
        {
            if (!state)
            {
                return TRUE;
            }
            int id = LOWORD(wparam);
            int code = HIWORD(wparam);
            if (code == CBN_SELCHANGE && (id == IDC_COMPARE_LEFT_SOURCE || id == IDC_COMPARE_RIGHT_SOURCE))
            {
                bool left = id == IDC_COMPARE_LEFT_SOURCE;
                HWND combo = GetDlgItem(dlg, id);
                int sel = combo ? static_cast<int>(SendMessageW(combo, CB_GETCURSEL, 0, 0)) : 0;
                CompareSourceType type = CompareSourceFromIndex(sel);
                ToggleCompareControls(dlg, left, type);
                (left ? state->left : state->right).document.reset();
                SetDlgItemTextW(dlg, left ? IDC_COMPARE_LEFT_FILE : IDC_COMPARE_RIGHT_FILE, L"");
                SetDlgItemTextW(dlg, left ? IDC_COMPARE_LEFT_KEY : IDC_COMPARE_RIGHT_KEY, L"");
                return TRUE;
            }
            if (code == EN_KILLFOCUS && (id == IDC_COMPARE_LEFT_FILE || id == IDC_COMPARE_RIGHT_FILE))
            {
                const bool left = id == IDC_COMPARE_LEFT_FILE;
                HWND source = GetDlgItem(dlg, left ? IDC_COMPARE_LEFT_SOURCE : IDC_COMPARE_RIGHT_SOURCE);
                if (CompareSourceFromIndex(static_cast<int>(SendMessageW(source, CB_GETCURSEL, 0, 0))) == CompareSourceType::kRegFile)
                {
                    PopulateFileKeys(dlg, left, left ? &state->left : &state->right, false);
                }
                return TRUE;
            }
            if (code == BN_CLICKED && (id == IDC_COMPARE_LEFT_BROWSE || id == IDC_COMPARE_RIGHT_BROWSE))
            {
                bool left = id == IDC_COMPARE_LEFT_BROWSE;
                HWND browse_source = GetDlgItem(dlg, left ? IDC_COMPARE_LEFT_SOURCE : IDC_COMPARE_RIGHT_SOURCE);
                const CompareSourceType browse_type = CompareSourceFromIndex(
                    browse_source ? static_cast<int>(SendMessageW(browse_source, CB_GETCURSEL, 0, 0)) : 0
                );
                std::wstring path;
                static constexpr COMDLG_FILTERSPEC kHives[] = {{util::TrNoop(L"Registry Hive Files"), L"*.*"}};
                const bool picked = browse_type == CompareSourceType::kNetwork
                                        ? ui::ReportUnlessCancelled(dlg, win32ui::ChooseComputer(dlg, &path))
                                        : ui::PromptOpenFile(dlg, browse_type == CompareSourceType::kOfflineHive ? std::span<const COMDLG_FILTERSPEC>(kHives) : ui::kRegFileFilter, &path);
                if (!picked)
                {
                    return TRUE;
                }
                SetDlgItemTextW(dlg, left ? IDC_COMPARE_LEFT_FILE : IDC_COMPARE_RIGHT_FILE, path.c_str());
                if (browse_type != CompareSourceType::kNetwork && browse_type != CompareSourceType::kOfflineHive)
                {
                    PopulateFileKeys(dlg, left, left ? &state->left : &state->right, true);
                }
                return TRUE;
            }
            if (id == IDOK)
            {
                CompareDialogDefaults result;
                auto read_side = [&](bool left, CompareDialogSelection* out) -> bool {
                    out->recursive = IsDlgButtonChecked(dlg, left ? IDC_COMPARE_LEFT_RECURSIVE : IDC_COMPARE_RIGHT_RECURSIVE) == BST_CHECKED;
                    HWND source_combo = GetDlgItem(dlg, left ? IDC_COMPARE_LEFT_SOURCE : IDC_COMPARE_RIGHT_SOURCE);
                    int source_index = source_combo ? static_cast<int>(SendMessageW(source_combo, CB_GETCURSEL, 0, 0)) : 0;
                    out->type = CompareSourceFromIndex(source_index);
                    out->key_path = util::WindowText(GetDlgItem(dlg, left ? IDC_COMPARE_LEFT_KEY : IDC_COMPARE_RIGHT_KEY));
                    if (out->type == CompareSourceType::kRegistry || out->type == CompareSourceType::kNetwork)
                    {
                        if (out->key_path.empty())
                        {
                            ui::ShowError(dlg, util::Tr(L"Registry key is required."));
                            return false;
                        }
                        if (out->type == CompareSourceType::kNetwork)
                        {
                            out->file_path = TrimWhitespace(
                                util::DialogItemText(dlg, left ? IDC_COMPARE_LEFT_FILE : IDC_COMPARE_RIGHT_FILE)
                            );
                            if (out->file_path.empty())
                            {
                                ui::ShowError(dlg, util::Tr(L"Computer name is required."));
                                return false;
                            }
                        }
                        return true;
                    }
                    out->file_path =
                        TrimWhitespace(util::DialogItemText(dlg, left ? IDC_COMPARE_LEFT_FILE : IDC_COMPARE_RIGHT_FILE));
                    if (out->file_path.empty())
                    {
                        ui::ShowError(dlg, out->type == CompareSourceType::kOfflineHive ? util::Tr(L"Hive file path is required.") : util::Tr(L"Registry file path is required."));
                        return false;
                    }
                    if (out->type == CompareSourceType::kOfflineHive)
                    {
                        return true;
                    }
                    auto& side = left ? state->left : state->right;
                    std::wstring error;
                    if (!ReadFileKeys(&side, out->file_path, &error))
                    {
                        ui::ShowError(dlg, error.empty() ? util::Tr(L"Failed to read registry file.") : error);
                        return false;
                    }
                    if (out->key_path.empty())
                    {
                        out->key_path = ExtractRegFileKeys(*side.document).front();
                    }
                    if (!FileHasPath(*side.document, out->key_path))
                    {
                        ui::ShowError(dlg, util::Tr(L"The selected key path wasn't found in the .reg file."));
                        return false;
                    }
                    out->document = side.document;
                    return true;
                };
                if (!read_side(true, &result.left))
                {
                    return TRUE;
                }
                if (!read_side(false, &result.right))
                {
                    return TRUE;
                }
                if (IsDlgButtonChecked(dlg, IDC_COMPARE_SHOW_MATCHING) == BST_CHECKED)
                {
                    result.filter = search::compare::RowFilter::kMatches;
                }
                else if (IsDlgButtonChecked(dlg, IDC_COMPARE_SHOW_BOTH) == BST_CHECKED)
                {
                    result.filter = search::compare::RowFilter::kAll;
                }
                *state = std::move(result);
                win32ui::EndDialogWindow(dlg, IDOK);
                return TRUE;
            }
            if (id == IDCANCEL)
            {
                win32ui::EndDialogWindow(dlg, IDCANCEL);
                return TRUE;
            }
            break;
        }
    default:
        break;
    }
    return FALSE;
}
}

bool ShowCompareDialog(HWND owner, const CompareDialogDefaults& defaults, CompareDialogDefaults* out)
{
    if (!out)
    {
        return false;
    }
    CompareDialogDefaults state = defaults;
    INT_PTR result = win32ui::RunProcDialog(owner, MAKEINTRESOURCEW(IDD_COMPARE), CompareDialogProc, reinterpret_cast<LPARAM>(&state));
    if (result != IDOK)
    {
        return false;
    }
    *out = std::move(state);
    return true;
}

void CompareDialogFields(workspace::DialogFields& fields, CompareDialogDefaults* data)
{
    for (const auto& [prefix, side] : {std::pair{std::wstring(L"compare_left_"), &data->left}, std::pair{std::wstring(L"compare_right_"), &data->right}})
    {
        fields.Field(prefix + L"source", &side->type, CompareSourceType::kNetwork);
        fields.Field(prefix + L"file", &side->file_path);
        fields.Field(prefix + L"key", &side->key_path);
        fields.Field(prefix + L"recursive", &side->recursive);
    }
    fields.Field(L"compare_filter", &data->filter, search::compare::RowFilter::kAll);
}

}
