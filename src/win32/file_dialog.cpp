// Copyright (C) 2026 nohuto
// SPDX-License-Identifier: AGPL-3.0-or-later

#include "win32/file_dialog.h"

#include "win32/translation.h"

#include <win32ui/dialog/file_dialog.h>
#include <win32ui/system/error_text.h>
#include <win32ui/system/strings.h>

#include <span>

namespace regkit::win32
{

namespace
{

OpenAfter g_open_after = OpenAfter::kNone;

}

DWORD ChooseFileToSave(HWND owner, std::span<const COMDLG_FILTERSPEC> filters, std::wstring_view suggested_name, std::wstring* path, OpenAfter* open_after, SaveOptions options)
{
    static const win32ui::FileDialogChoice kChoices[] = {
        {static_cast<DWORD>(OpenAfter::kNone), util::TrNoop(L"Don't open")},
        {static_cast<DWORD>(OpenAfter::kEditor), util::TrNoop(L"In text editor")},
        {static_cast<DWORD>(OpenAfter::kRegKit), util::TrNoop(L"In RegKit"), L"*.reg"},
    };
    DWORD choice = static_cast<DWORD>(!options.offer_regkit && g_open_after == OpenAfter::kRegKit ? OpenAfter::kNone : g_open_after);
    win32ui::FileDialogSpec spec;
    spec.filters = filters;
    spec.initial_name = suggested_name;
    spec.overwrite_prompt = options.overwrite_prompt;
    if (open_after)
    {
        spec.choice_label = util::TrNoop(L"Open after saving:");
        spec.choices = std::span(kChoices).first(options.offer_regkit ? 3 : 2);
        spec.choice = &choice;
    }
    const DWORD error = win32ui::ChooseFileToSave(owner, spec, path);
    if (error == ERROR_SUCCESS && open_after)
    {
        g_open_after = *open_after = static_cast<OpenAfter>(choice);
    }
    return error;
}

std::wstring FormatDialogError(DWORD error)
{
    std::wstring detail = win32ui::FormatWin32Error(error);
    // conversion leaves hresults outside the win32 facility intact
    if ((error & 0x80000000u) == 0)
    {
        return detail;
    }
    const std::wstring code = win32ui::FormatHex(error, 8);
    if (!detail.ends_with(code))
    {
        detail += L" (" + code + L")";
    }
    return util::TrDetail(L"The file dialog failed.", detail);
}

} // namespace regkit::win32
