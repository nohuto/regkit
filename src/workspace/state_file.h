// Copyright (C) 2026 nohuto
// SPDX-License-Identifier: AGPL-3.0-or-later

#pragma once

#include <windows.h>

#include <string>
#include <string_view>

namespace regkit::workspace
{

// a file that exists but couldnt be read keeps its content until it reads again or is gone
void NoteStateRead(const std::wstring& path, bool unread);
DWORD WriteStateFile(const std::wstring& path, std::wstring_view content);

}
