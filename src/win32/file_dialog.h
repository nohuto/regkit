// Copyright (C) 2026 nohuto
// SPDX-License-Identifier: AGPL-3.0-or-later

#pragma once

#include <windows.h>

#include <shtypes.h>

#include <span>
#include <string>
#include <string_view>

namespace regkit::win32
{

enum class OpenAfter
{
    kNone,
    kEditor,
    kRegKit,
};

DWORD ChooseFileToSave(HWND owner, std::span<const COMDLG_FILTERSPEC> filters, std::wstring_view suggested_name, std::wstring* path, OpenAfter* open_after = nullptr, bool regkit = false, bool overwrite_prompt = true);
std::wstring FormatDialogError(DWORD error);

}
