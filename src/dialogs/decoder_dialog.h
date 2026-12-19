// Copyright (C) 2026 nohuto
// SPDX-License-Identifier: AGPL-3.0-or-later

#pragma once

#include <windows.h>

#include <optional>
#include <string>
#include <vector>

namespace regkit::editors
{

constexpr UINT kQueryPreviewView = WM_APP + 51;

struct DecodeRequest
{
    std::wstring value_name;
    std::wstring key_path;
    DWORD type = REG_NONE;
    std::vector<BYTE> data;
    std::optional<REGSAM> local_view;
    bool preview_icon = false;
};

void ShowValueDecoder(HWND owner, const DecodeRequest& request);

}
