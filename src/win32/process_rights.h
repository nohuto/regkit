// Copyright (C) 2026 nohuto
// SPDX-License-Identifier: AGPL-3.0-or-later

#pragma once

#include <windows.h>

#include <string>

namespace regkit::util
{

// current user means the signed in user while CurrentUserFollowsShell is true
std::wstring GetCurrentUserSidString();
std::wstring GetClassesUserSidString();
std::wstring GetShellUserSidString();
bool ShellUserDiffers();
void SetCurrentUserFollowsShell(bool enable);
bool CurrentUserFollowsShell();
HKEY MapCurrentUserRoot(HKEY root);

struct ServiceState
{
    DWORD state = 0;
    DWORD start_type = 0;
};

LONG QueryRemoteRegistryService(const std::wstring& machine, ServiceState* state);
LONG StartRemoteRegistryService(const std::wstring& machine, bool enable);
LONG StopRemoteRegistryService(const std::wstring& machine, DWORD start_type);

} // namespace regkit::util
