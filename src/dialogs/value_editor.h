// Copyright (C) 2026 nohuto
// SPDX-License-Identifier: AGPL-3.0-or-later

#pragma once

#include "dialogs/binary_editor.h"

namespace regkit::editors
{

struct CustomValueResult
{
    DWORD type = REG_SZ;
    std::vector<BYTE> data;
};

bool EditValueBits(HWND owner, const ValueRequest& request, std::vector<BYTE>* data);
bool EditCustomValue(HWND owner, const ValueRequest& request, CustomValueResult* result);
bool EditFlaggedValue(HWND owner, const ValueRequest& request, std::vector<BYTE>* result);

} // namespace regkit::editors
