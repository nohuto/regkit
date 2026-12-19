// Copyright (C) 2026 nohuto
// SPDX-License-Identifier: AGPL-3.0-or-later

#include "dialogs/replace_dialog.h"

#include "dialogs/query_prompts.h"
#include "records/escaped_fields.h"
#include "registry/registry_path.h"
#include "resource.h"
#include "search/replace.h"
#include "ui/autocomplete.h"
#include "ui/feedback.h"
#include "win32/translation.h"
#include "workspace/dialog_state.h"

#include <win32ui/dialog/autocomplete.h>
#include <win32ui/dialog/dialog_window.h>
#include <win32ui/dialog/tooltip.h>
#include <win32ui/theme/theme.h>
#include <win32ui/window.h>

namespace regkit
{

namespace
{

constexpr struct
{
    int id;
    const wchar_t* key;
    bool search::ReplaceOptions::* field;
} kChecks[] = {
    {IDC_REPLACE_RECURSIVE, L"replace_recursive", &search::ReplaceOptions::recursive},
    {IDC_REPLACE_CASE, L"replace_match_case", &search::ReplaceOptions::match_case},
    {IDC_REPLACE_WHOLE, L"replace_match_whole", &search::ReplaceOptions::match_whole},
    {IDC_REPLACE_REGEX, L"replace_regex", &search::ReplaceOptions::use_regex},
    {IDC_REPLACE_KEYS, L"replace_keys", &search::ReplaceOptions::replace_keys},
    {IDC_REPLACE_VALUES, L"replace_values", &search::ReplaceOptions::replace_values},
    {IDC_REPLACE_DATA, L"replace_data", &search::ReplaceOptions::replace_data},
    {IDC_REPLACE_DECIMAL, L"replace_decimal", &search::ReplaceOptions::number_decimal},
    {IDC_REPLACE_HEX, L"replace_hex", &search::ReplaceOptions::number_hex},
};

void UpdateValueDataOptions(HWND dialog)
{
    const bool enabled = IsDlgButtonChecked(dialog, IDC_REPLACE_DATA) == BST_CHECKED;
    for (const int id : {IDC_REPLACE_VALUE_GROUP, IDC_REPLACE_DECIMAL, IDC_REPLACE_HEX})
    {
        EnableWindow(GetDlgItem(dialog, id), enabled);
    }
}

bool Accept(HWND dialog, search::ReplaceOptions* out)
{
    search::ReplaceOptions result;
    result.find_text = win32ui::DialogItemText(dialog, IDC_REPLACE_FIND);
    if (result.find_text.empty())
    {
        ui::ShowWarning(dialog, util::Tr(L"Enter text to find."));
        return false;
    }
    result.replace_text = win32ui::DialogItemText(dialog, IDC_REPLACE_WITH);
    result.start_key = win32ui::DialogItemText(dialog, IDC_REPLACE_KEY);
    for (const auto& check : kChecks)
    {
        result.*check.field = IsDlgButtonChecked(dialog, check.id) == BST_CHECKED;
    }
    if (!result.replace_keys && !result.replace_values && !result.replace_data)
    {
        ui::ShowWarning(dialog, util::Tr(L"Select what should be replaced."));
        return false;
    }
    result.start_node = std::move(out->start_node);
    *out = std::move(result);
    return true;
}

struct ReplaceDialogState
{
    search::ReplaceOptions* options;
    const std::vector<RegistryRootEntry>& roots;
};

INT_PTR CALLBACK DialogProc(HWND dialog, UINT message, WPARAM wparam, LPARAM lparam)
{
    auto* state = reinterpret_cast<ReplaceDialogState*>(GetWindowLongPtrW(dialog, DWLP_USER));
    if (message == WM_INITDIALOG)
    {
        state = reinterpret_cast<ReplaceDialogState*>(lparam);
        const auto* options = state->options;
        SetDlgItemTextW(dialog, IDC_REPLACE_FIND, options->find_text.c_str());
        SetDlgItemTextW(dialog, IDC_REPLACE_WITH, options->replace_text.c_str());
        SetDlgItemTextW(dialog, IDC_REPLACE_KEY, options->start_key.c_str());
        SetWindowLongPtrW(dialog, DWLP_USER, lparam);
        for (const auto& check : kChecks)
        {
            CheckDlgButton(dialog, check.id, options->*check.field ? BST_CHECKED : BST_UNCHECKED);
        }
        UpdateValueDataOptions(dialog);
        win32ui::AttachAutoComplete(GetDlgItem(dialog, IDC_REPLACE_KEY), appearance::SuggestKeys);
        win32ui::ApplyThemeToWindow(win32ui::AddTooltip(
            dialog,
            GetDlgItem(dialog, IDC_REPLACE_REGEX),
            util::Tr(L"PCRE syntax: ^ $ anchors, character classes, greedy, lazy (*?) and possessive (*+) quantifiers,\n"
                     L"(?<name>...) groups, lookaround (?=...) (?<=...), backreferences \\1 and Unicode classes \\p{L}, \\w, "
                     L"\\X.\n"
                     L"Replace with: $1 or ${1} for a group, $<name> or ${name} for a named group, $& for the whole match, $$ "
                     L"for a dollar.")
        ));
        return TRUE;
    }
    if (message != WM_COMMAND || !state)
    {
        return FALSE;
    }
    switch (LOWORD(wparam))
    {
    case IDC_REPLACE_DATA:
        UpdateValueDataOptions(dialog);
        return TRUE;
    case IDC_REPLACE_KEY:
        if (HIWORD(wparam) == EN_CHANGE)
        {
            state->options->start_node = {};
        }
        return TRUE;
    case IDC_REPLACE_BROWSE:
        {
            RegistryNode selected;
            if (query_prompts::ShowRegistryKey(dialog, &selected, state->roots))
            {
                SetDlgItemTextW(dialog, IDC_REPLACE_KEY, registry_path::Build(selected).c_str());
                state->options->start_node = std::move(selected);
            }
            return TRUE;
        }
    case IDOK:
        if (Accept(dialog, state->options))
        {
            win32ui::EndDialogWindow(dialog, IDOK);
        }
        return TRUE;
    case IDCANCEL:
        win32ui::EndDialogWindow(dialog, IDCANCEL);
        return TRUE;
    default:
        return FALSE;
    }
}

}

bool ShowReplaceDialog(HWND owner, search::ReplaceOptions* result, const std::vector<RegistryRootEntry>& roots)
{
    ReplaceDialogState state{result, roots};
    return result && win32ui::RunProcDialog(owner, MAKEINTRESOURCEW(IDD_REPLACE), DialogProc, reinterpret_cast<LPARAM>(&state)) == IDOK;
}

void ReplaceDialogFields(workspace::DialogFields& fields, search::ReplaceOptions* result)
{
    for (const auto& check : kChecks)
    {
        fields.Field(check.key, &(result->*check.field));
    }
    fields.Field(L"replace_find", &result->find_text);
    fields.Field(L"replace_with", &result->replace_text);
    fields.Field(L"replace_start_key", &result->start_key);
    std::wstring subkey = record_fields::Escape(result->start_node.subkey);
    fields.Field(L"replace_start_subkey", &subkey);
    if (!result->start_node.root)
    {
        result->start_node.subkey = record_fields::Unescape(subkey);
    }
}

}
