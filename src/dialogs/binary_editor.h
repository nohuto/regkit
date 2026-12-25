// Copyright (C) 2026 nohuto
// SPDX-License-Identifier: AGPL-3.0-or-later

#pragma once

#include <windows.h>

#include <span>
#include <string>
#include <vector>

namespace regkit::editors
{

struct BinaryGroupState
{
    int edit_id;
    int preview_id;
    int byte_id;
    int qword_id;
    int ansi_id;
    int unicode_id;
    int count_id = 0;
    int group_bytes = 1;
    bool unicode = false;

    void CheckDefaults(HWND dialog) const;
    void UpdatePreview(HWND dialog, bool defer = false) const;
    void SelectMode(HWND dialog, int id);
};

struct ValueRequest
{
    std::wstring value_name;
    std::wstring key_path;
    DWORD type = REG_BINARY;
    std::span<const BYTE> data;
    bool read_only = false;
    REGSAM local_view = 0;
};

bool EditBinary(HWND owner, const ValueRequest& request, std::vector<BYTE>* result);

} // namespace regkit::editors
