// Copyright (C) 2026 nohuto
// SPDX-License-Identifier: AGPL-3.0-or-later

#include "dialogs/binary_editor.h"

#include "dialogs/bitfield_editor.h"
#include "registry/registry_path.h"
#include "registry/value_format.h"
#include "resource.h"
#include "ui/dialog_layout.h"
#include "ui/feedback.h"
#include "win32/text_transform.h"
#include "win32/translation.h"

#include <win32ui/dialog/dialog_window.h>
#include <win32ui/gdi/fonts.h>
#include <win32ui/window.h>

#include <initializer_list>
#include <utility>

namespace regkit::editors
{

void BinaryGroupState::CheckDefaults(HWND dialog) const
{
    CheckRadioButton(dialog, byte_id, qword_id, byte_id);
    CheckRadioButton(dialog, ansi_id, unicode_id, ansi_id);
}

void BinaryGroupState::UpdatePreview(HWND dialog, bool defer) const
{
    if (defer && GetWindowTextLengthW(GetDlgItem(dialog, edit_id)) > 65536 && SetTimer(dialog, edit_id, 150, nullptr))
    {
        return;
    }
    KillTimer(dialog, edit_id);
    std::vector<BYTE> bytes;
    const bool valid = win32ui::ParseHexBytes(win32ui::DialogItemText(dialog, edit_id), &bytes);
    const std::wstring preview = valid ? win32ui::HexDump(bytes, group_bytes, unicode) : util::Tr(L"Invalid hex input.");
    SetDlgItemTextW(dialog, preview_id, preview.c_str());
    if (count_id)
    {
        SetDlgItemTextW(dialog, count_id, valid ? value_format::ByteCount(bytes.size()).c_str() : util::Tr(L"Invalid"));
    }
}

void BinaryGroupState::SelectMode(HWND dialog, int id)
{
    if (id == ansi_id || id == unicode_id)
    {
        if (unicode == (id == unicode_id))
        {
            return;
        }
        unicode = id == unicode_id;
        CheckRadioButton(dialog, ansi_id, unicode_id, id);
    }
    else
    {
        // consecutive format ids double the group width
        const int width = 1 << (id - byte_id);
        if (width == group_bytes)
        {
            return;
        }
        group_bytes = width;
        CheckRadioButton(dialog, byte_id, qword_id, id);
    }
    UpdatePreview(dialog);
}

namespace
{

struct State
{
    const BinaryRequest* request = nullptr;
    BinaryResult value;
    BinaryGroupState binary{IDC_EDIT, IDC_BINARY_PREVIEW, IDC_FORMAT_BYTE, IDC_FORMAT_QWORD, IDC_TEXT_ANSI, IDC_TEXT_UNICODE, IDC_VALUE_BYTES};
    bool accepted = false;
    win32ui::UniqueFont mono_font;
};

void ConfigureIdentity(HWND dialog, const BinaryRequest& request)
{
    const std::wstring name = request.value_name.empty() ? util::Tr(L"(Default)") : registry_path::DisplayName(request.value_name);
    SetDlgItemTextW(dialog, IDC_VALUE_NAME, name.c_str());
    SendDlgItemMessageW(dialog, IDC_VALUE_NAME, EM_SETREADONLY, TRUE, 0);
    const HWND name_control = GetDlgItem(dialog, IDC_VALUE_NAME);
    SetWindowLongPtrW(name_control, GWL_STYLE, GetWindowLongPtrW(name_control, GWL_STYLE) & ~WS_TABSTOP);
}

INT_PTR CALLBACK DialogProc(HWND dialog, UINT message, WPARAM wparam, LPARAM lparam)
{
    auto* state = reinterpret_cast<State*>(GetWindowLongPtrW(dialog, DWLP_USER));
    if (message == WM_SETFONT && state)
    {
        if (state->mono_font)
        {
            win32ui::SetMonoFont(dialog, {IDC_EDIT, IDC_BINARY_PREVIEW}, reinterpret_cast<HFONT>(wparam), &state->mono_font);
        }
        return FALSE;
    }
    if (message == WM_INITDIALOG)
    {
        state = reinterpret_cast<State*>(lparam);
        const std::wstring text = win32ui::HexByteLines(state->request->data);
        SetWindowLongPtrW(dialog, DWLP_USER, reinterpret_cast<LONG_PTR>(state));
        if (!SetDlgItemTextW(dialog, IDC_EDIT, text.c_str()))
        {
            ui::ShowError(dialog, util::Tr(L"The binary data couldn't be displayed."));
            win32ui::EndDialogWindow(dialog, IDCANCEL);
            return TRUE;
        }
        ConfigureIdentity(dialog, *state->request);
        state->binary.CheckDefaults(dialog);
        if (state->request->read_only)
        {
            SendDlgItemMessageW(dialog, IDC_EDIT, EM_SETREADONLY, TRUE, 0);
            for (const int id : {IDC_FORMAT_BYTE, IDC_FORMAT_WORD, IDC_FORMAT_DWORD, IDC_FORMAT_QWORD, IDC_TEXT_ANSI, IDC_TEXT_UNICODE})
            {
                EnableWindow(GetDlgItem(dialog, id), FALSE);
            }
        }
        win32ui::SetMonoFont(dialog, {IDC_EDIT, IDC_BINARY_PREVIEW}, nullptr, &state->mono_font);
        win32ui::AnchorDialogControls(dialog, {
                                                  {IDC_VALUE_NAME, win32ui::kAnchorLeft | win32ui::kAnchorTop | win32ui::kAnchorRight},
                                                  {IDC_VALUE_BYTES_LABEL, win32ui::kAnchorTop | win32ui::kAnchorRight},
                                                  {IDC_VALUE_BYTES, win32ui::kAnchorTop | win32ui::kAnchorRight},
                                                  {IDC_LABEL, win32ui::kAnchorLeft | win32ui::kAnchorTop | win32ui::kAnchorRight},
                                                  {IDC_EDIT, win32ui::kAnchorLeft | win32ui::kAnchorTop | win32ui::kAnchorRight | win32ui::kAnchorBottom},
                                                  {IDC_NOTE, win32ui::kAnchorLeft | win32ui::kAnchorRight | win32ui::kAnchorBottom},
                                                  {IDC_BINARY_PREVIEW, win32ui::kAnchorLeft | win32ui::kAnchorRight | win32ui::kAnchorBottom},
                                                  {IDC_FORMAT_GROUP, win32ui::kAnchorLeft | win32ui::kAnchorBottom},
                                                  {IDC_FORMAT_BYTE, win32ui::kAnchorLeft | win32ui::kAnchorBottom},
                                                  {IDC_FORMAT_WORD, win32ui::kAnchorLeft | win32ui::kAnchorBottom},
                                                  {IDC_FORMAT_DWORD, win32ui::kAnchorLeft | win32ui::kAnchorBottom},
                                                  {IDC_FORMAT_QWORD, win32ui::kAnchorLeft | win32ui::kAnchorBottom},
                                                  {IDC_TEXT_GROUP, win32ui::kAnchorRight | win32ui::kAnchorBottom},
                                                  {IDC_TEXT_ANSI, win32ui::kAnchorRight | win32ui::kAnchorBottom},
                                                  {IDC_TEXT_UNICODE, win32ui::kAnchorRight | win32ui::kAnchorBottom},
                                                  {IDC_BITS, win32ui::kAnchorLeft | win32ui::kAnchorBottom},
                                                  {IDOK, win32ui::kAnchorRight | win32ui::kAnchorBottom},
                                                  {IDCANCEL, win32ui::kAnchorRight | win32ui::kAnchorBottom},
                                              });
        state->binary.UpdatePreview(dialog);
        return TRUE;
    }
    if (message == WM_TIMER && wparam == IDC_EDIT && state)
    {
        state->binary.UpdatePreview(dialog);
        return TRUE;
    }
    if (message != WM_COMMAND || !state)
    {
        return FALSE;
    }
    const int id = LOWORD(wparam);
    if (id == IDC_EDIT && HIWORD(wparam) == EN_CHANGE)
    {
        state->binary.UpdatePreview(dialog, true);
        return TRUE;
    }
    switch (id)
    {
    case IDC_BITS:
        {
            std::vector<BYTE> bytes;
            if (!win32ui::ParseHexBytes(win32ui::DialogItemText(dialog, IDC_EDIT), &bytes) || bytes.empty())
            {
                ui::ShowError(dialog, util::Tr(L"Invalid hex input."));
                return TRUE;
            }
            BitfieldRequest request;
            request.value_name = state->request->value_name;
            request.key_path = state->request->key_path;
            request.read_only = state->request->read_only;
            for (;;)
            {
                request.data = bytes;
                BitfieldResult result;
                if (!EditBitfield(dialog, request, &result))
                {
                    return TRUE;
                }
                if (SetDlgItemTextW(dialog, IDC_EDIT, win32ui::HexByteLines(result.data).c_str()))
                {
                    state->binary.UpdatePreview(dialog);
                    return TRUE;
                }
                ui::ShowError(dialog, util::Tr(L"The binary data couldn't be displayed."));
                bytes = std::move(result.data);
            }
        }
    case IDC_FORMAT_BYTE:
    case IDC_FORMAT_WORD:
    case IDC_FORMAT_DWORD:
    case IDC_FORMAT_QWORD:
    case IDC_TEXT_ANSI:
    case IDC_TEXT_UNICODE:
        state->binary.SelectMode(dialog, id);
        return TRUE;
    case IDOK:
        {
            std::wstring text = win32ui::DialogItemText(dialog, IDC_EDIT);
            std::vector<BYTE> parsed;
            if (!win32ui::ParseHexBytes(text, &parsed))
            {
                ui::ShowError(dialog, util::Tr(L"Invalid hex input."));
                SetFocus(GetDlgItem(dialog, IDC_EDIT));
                return TRUE;
            }
            state->value.data = std::move(parsed);
            state->accepted = true;
            win32ui::EndDialogWindow(dialog, IDOK);
            return TRUE;
        }
    case IDCANCEL:
        win32ui::EndDialogWindow(dialog, IDCANCEL);
        return TRUE;
    default:
        return FALSE;
    }
}

}

bool EditBinary(HWND owner, const BinaryRequest& request, BinaryResult* result)
{
    if (!result)
    {
        return false;
    }
    State state;
    state.request = &request;
    const INT_PTR dialog_result = win32ui::RunProcDialog(owner, MAKEINTRESOURCEW(IDD_BINARY), DialogProc, reinterpret_cast<LPARAM>(&state));
    if (dialog_result != IDOK || !state.accepted)
    {
        return false;
    }
    *result = std::move(state.value);
    return true;
}

}
