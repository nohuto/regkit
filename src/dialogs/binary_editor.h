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

struct BinaryRequest
{
    std::wstring value_name;
    std::wstring key_path;
    std::span<const BYTE> data;
    bool read_only = false;
};

struct BinaryResult
{
    std::vector<BYTE> data;
};

bool EditBinary(HWND owner, const BinaryRequest& request, BinaryResult* result);

}
