// Copyright (C) 2026 nohuto
// SPDX-License-Identifier: AGPL-3.0-or-later

#pragma once

#include <windows.h>

#include <optional>
#include <string>
#include <string_view>
#include <vector>

namespace regkit::win32
{

inline constexpr wchar_t kRestartSystemArg[] = L"--restart-system";
inline constexpr wchar_t kRestartTiArg[] = L"--restart-ti";
inline constexpr wchar_t kRestartParentArg[] = L"--restart-from-pid";
inline constexpr wchar_t kRestartParentTimeArg[] = L"--restart-from-time";
inline constexpr wchar_t kRestartUserArg[] = L"--restart-user";
inline constexpr wchar_t kRestartAdminArg[] = L"--restart-admin";
inline constexpr wchar_t kRestartDataDirArg[] = L"--data-dir";
inline constexpr wchar_t kRestartSessionArg[] = L"--restore-session";
inline constexpr wchar_t kRestartUserSidArg[] = L"--user-sid";

// instance a restart waits for, its id alone may name another process once it exited
struct RestartParent
{
    DWORD pid = 0;
    ULONGLONG created = 0;
};

struct RestartOptions
{
    RestartParent parent;
    bool restore_session = false;
    std::optional<std::wstring> data_dir;
    std::wstring user_sid;
    std::vector<std::wstring> targets;
    std::vector<std::wstring> launch_args;
    std::wstring missing_value;
};

bool IsGotoArg(std::wstring_view arg);
const RestartOptions& GetRestartOptions();
bool HasCommandLineArg(const std::vector<std::wstring>& args, std::wstring_view arg);

// keeps the data folder without data_dir
std::wstring RestartArguments(const wchar_t* target_arg, bool restore_session = true, const std::wstring& data_dir = {});
std::wstring RestartArguments(const wchar_t* target_arg, const RestartOptions& restart);
// installer/regkit.iss reads them and restarts regkit, empty without the data folder or the user
std::wstring SetupArguments();

} // namespace regkit::win32
