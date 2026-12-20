// Copyright (C) 2026 nohuto
// SPDX-License-Identifier: AGPL-3.0-or-later

#pragma once

#include "win32/restart.h"
#include "workspace/settings.h"

#include <windows.h>

#include <string>

namespace regkit
{

struct StartupSettings
{
    workspace::Settings settings;
    std::wstring error;
    bool loaded = false;
};

const StartupSettings& LoadStartupSettings();

struct RestartTarget
{
    const wchar_t* arg;
    bool (*is_current)();
    DWORD (*launch)(const wchar_t*, const wchar_t*, DWORD*);
    const wchar_t* request_failure;
    const wchar_t* launch_failure;
    const wchar_t* title;
};

extern const RestartTarget kAdminTarget;
extern const RestartTarget kSystemTarget;
extern const RestartTarget kTrustedInstallerTarget;

std::wstring RestartSessionPath(win32::RestartParent parent = {});
bool LaunchTarget(HWND owner, const RestartTarget& target, const std::wstring& arguments, std::wstring* failure, DWORD* restore_error);

} // namespace regkit
