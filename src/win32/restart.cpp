// Copyright (C) 2026 nohuto
// SPDX-License-Identifier: AGPL-3.0-or-later

#include "win32/restart.h"

#include "win32/process_rights.h"
#include "win32/shell_paths.h"
#include "win32/text_transform.h"

#include <win32ui/system/process_launch.h>

#include <algorithm>

namespace regkit::win32
{

namespace
{

std::wstring BaseArguments(const wchar_t* target_arg, const RestartParent& parent, bool restore_session)
{
    std::wstring arguments;
    if (target_arg)
    {
        win32ui::AppendArgument(&arguments, target_arg);
    }
    win32ui::AppendArgument(&arguments, kRestartParentArg);
    win32ui::AppendArgument(&arguments, std::to_wstring(parent.pid));
    if (parent.created != 0)
    {
        win32ui::AppendArgument(&arguments, kRestartParentTimeArg);
        win32ui::AppendArgument(&arguments, std::to_wstring(parent.created));
    }
    const std::wstring data_dir = util::GetAppDataFolder();
    if (!data_dir.empty())
    {
        win32ui::AppendArgument(&arguments, kRestartDataDirArg);
        win32ui::AppendArgument(&arguments, data_dir);
        if (restore_session)
        {
            win32ui::AppendArgument(&arguments, kRestartSessionArg);
        }
    }
    const std::wstring user_sid = util::GetShellUserSidString();
    if (!user_sid.empty())
    {
        win32ui::AppendArgument(&arguments, kRestartUserSidArg);
        win32ui::AppendArgument(&arguments, user_sid);
    }
    return arguments;
}

RestartParent ThisProcess()
{
    const DWORD pid = GetCurrentProcessId();
    return {pid, win32ui::ProcessCreationTime(pid)};
}

}

bool IsGotoArg(std::wstring_view arg)
{
    return util::EqualsInsensitive(arg, L"--goto") || util::EqualsInsensitive(arg, L"/goto");
}

const RestartOptions& GetRestartOptions()
{
    static const RestartOptions options = [] {
        RestartOptions result;
        const auto args = win32ui::CommandLineArgs();
        for (size_t i = 0; i < args.size(); ++i)
        {
            const auto& arg = args[i];
            if (util::EqualsInsensitive(arg, kRestartSessionArg))
            {
                result.restore_session = true;
            }
            else if (util::EqualsInsensitive(arg, kRestartSystemArg) || util::EqualsInsensitive(arg, kRestartTiArg) ||
                     util::EqualsInsensitive(arg, kRestartUserArg) || util::EqualsInsensitive(arg, kRestartAdminArg))
            {
                result.targets.push_back(arg);
            }
            else if (util::EqualsInsensitive(arg, kRestartParentArg) || util::EqualsInsensitive(arg, kRestartParentTimeArg) ||
                     util::EqualsInsensitive(arg, kRestartDataDirArg) || util::EqualsInsensitive(arg, kRestartUserSidArg))
            {
                if (++i == args.size())
                {
                    result.missing_value = arg;
                    break;
                }
                const auto& value = args[i];
                if (util::EqualsInsensitive(arg, kRestartParentArg))
                {
                    const ULONGLONG pid = win32ui::ParseUnsigned(value).value_or(0);
                    result.parent.pid = pid <= MAXDWORD ? static_cast<DWORD>(pid) : 0;
                }
                else if (util::EqualsInsensitive(arg, kRestartParentTimeArg))
                {
                    result.parent.created = win32ui::ParseUnsigned(value).value_or(0);
                }
                else if (util::EqualsInsensitive(arg, kRestartDataDirArg))
                {
                    if (!result.data_dir)
                    {
                        result.data_dir = value;
                    }
                }
                else if (result.user_sid.empty() && util::StartsWithInsensitive(value, L"S-") && value.find(L'\\') == std::wstring::npos)
                {
                    result.user_sid = value;
                }
            }
            else
            {
                result.launch_args.push_back(arg);
                if (IsGotoArg(arg) && i + 1 < args.size())
                {
                    result.launch_args.push_back(args[++i]);
                }
            }
        }
        if (!result.parent.pid)
        {
            result.parent.created = 0;
        }
        return result;
    }();
    return options;
}

bool HasCommandLineArg(const std::vector<std::wstring>& args, std::wstring_view arg)
{
    return std::ranges::any_of(args, [arg](const std::wstring& entry) { return win32ui::EqualsInsensitive(entry, arg); });
}

std::wstring RestartUserSid()
{
    return GetRestartOptions().user_sid;
}

std::wstring RestartArguments(const wchar_t* target_arg, bool restore_session)
{
    return BaseArguments(target_arg, ThisProcess(), restore_session);
}

std::wstring RestartArguments(const wchar_t* target_arg, const RestartOptions& restart)
{
    std::wstring arguments = BaseArguments(target_arg, restart.parent.pid ? restart.parent : ThisProcess(), true);
    for (const auto& arg : restart.launch_args)
    {
        win32ui::AppendArgument(&arguments, arg);
    }
    return arguments;
}

}
