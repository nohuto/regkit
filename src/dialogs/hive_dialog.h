// Copyright (C) 2026 nohuto
// SPDX-License-Identifier: AGPL-3.0-or-later

#pragma once

#include <windows.h>

#include <string>

namespace regkit::editors
{

struct SymbolicLinkResult
{
    std::wstring name;
    std::wstring target;
};

bool PromptSymbolicLink(HWND owner, const std::wstring& suggested_name, SymbolicLinkResult* result);

} // namespace regkit::editors
