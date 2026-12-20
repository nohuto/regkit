// Copyright (C) 2026 nohuto
// SPDX-License-Identifier: AGPL-3.0-or-later

#include "cli/reg_command.h"
#include "frame/main_window.h"
#include "frame/tools/launch_bridge.h"
#include "frame/window/message_ids.h"
#include "regfile/registry_transfer.h"
#include "registry/hive_files.h"
#include "registry/registry_path.h"
#include "registry/registry_store.h"
#include "resource.h"
#include "ui/dialog_layout.h"
#include "ui/feedback.h"
#include "ui/presets.h"
#include "win32/process_rights.h"
#include "win32/restart.h"
#include "win32/shell_integration.h"
#include "win32/shell_paths.h"
#include "win32/translation.h"
#include "workspace/settings.h"
#include "workspace/state_file.h"

#include <win32ui/dialog/dialog_window.h>
#include <win32ui/handle_owner.h>
#include <win32ui/list_view/list_view.h>
#include <win32ui/system/app_runtime.h>
#include <win32ui/system/file_io.h>
#include <win32ui/system/paths.h>
#include <win32ui/system/process_launch.h>
#include <win32ui/system/registry_value.h>
#include <win32ui/system/single_instance.h>
#include <win32ui/system/strings.h>
#include <win32ui/text/language_pack.h>
#include <win32ui/text/text.h>
#include <win32ui/theme/palette.h>
#include <win32ui/theme/theme_presets.h>
#include <win32ui/window.h>

#include <windows.h>

#include <optional>
#include <string>
#include <utility>
#include <vector>

namespace regkit
{
namespace
{

using frame::message_id::kEditRegFileCopyDataId;
using frame::message_id::kExternalJumpCopyDataId;
using win32::kRestartUserArg;
constexpr wchar_t kEditRegFileArg[] = L"--edit-reg";
constexpr wchar_t kInstallEditContextMenuArg[] = L"--install-edit-context-menu";
constexpr wchar_t kUninstallEditContextMenuArg[] = L"--uninstall-edit-context-menu";
constexpr wchar_t kInstallRegEditReplacementArg[] = L"--install-regedit-replacement";
constexpr wchar_t kUninstallRegEditReplacementArg[] = L"--uninstall-regedit-replacement";
constexpr wchar_t kOverrideArg[] = L"--override";
constexpr wchar_t kSettingArg[] = L"--setting";

bool ApplyDataDirOverride(const std::wstring& dir)
{
    if (dir.empty())
    {
        return false;
    }
    win32ui::EnsureDirectory(dir.c_str());
    const std::wstring probe = win32ui::JoinPath(dir, L"session" + win32ui::RandomFileSuffix(L".probe"));
    const win32ui::UniqueHandle handle(
        CreateFileW(probe.c_str(), GENERIC_WRITE, 0, nullptr, CREATE_NEW, FILE_ATTRIBUTE_TEMPORARY | FILE_FLAG_DELETE_ON_CLOSE | FILE_FLAG_OPEN_REPARSE_POINT, nullptr)
    );
    return handle && SetEnvironmentVariableW(L"REGKIT_DATA_DIR", dir.c_str());
}

bool IsRegEditLaunch(const std::vector<std::wstring>& args)
{
    if (args.empty())
    {
        return false;
    }
    const auto& arg = args.front();
    const bool drive_absolute = win32ui::IsDriveAbsolute(arg);
    const bool unc_absolute =
        arg.size() >= 3 && ((arg[0] == L'\\' && arg[1] == L'\\') || (arg[0] == L'/' && arg[1] == L'/'));
    const std::wstring name = win32ui::FileName(arg);
    return (drive_absolute || unc_absolute) && (win32ui::EqualsInsensitive(name, L"regedit.exe") || win32ui::EqualsInsensitive(name, L"regedit"));
}

bool LooksLikeRegistryPath(const std::wstring& arg)
{
    RegistryNode node;
    return registry_path::ParseRoot(arg, &node);
}

// only win32 roots can be checked before window creation
bool JumpTargetFound(const std::wstring& target)
{
    RegistryNode node;
    if (!registry_path::ParseRoot(target, &node) || !node.root)
    {
        return true;
    }
    const std::wstring sid = util::GetCurrentUserSidString();
    std::wstring key_path;
    std::wstring value_name;
    bool value_missing = false;
    return registry_path::ResolveJumpTarget(
               target,
               [&](const std::wstring& path) { return registry_path::Normalize(path, sid); },
               [](const std::wstring& path, RegistryNode* key) { return registry_path::ParseRoot(path, key) && key->root && RegistryStore::KeyExists(*key); },
               &key_path,
               &value_name,
               &value_missing
           ) &&
           !value_missing;
}

struct LaunchArgs
{
    std::wstring jump_target;
    std::vector<std::wstring> reg_files;
    std::vector<std::wstring> hive_files;
    bool edit_reg = false;
    std::wstring error;
};

LaunchArgs ParseLaunchArgs(const win32::RestartOptions& restart)
{
    LaunchArgs launch;
    std::wstring unquoted;
    const auto& args = restart.launch_args;
    const bool intercepted_regedit = IsRegEditLaunch(args);
    for (size_t index = intercepted_regedit ? 1 : 0; index < args.size(); ++index)
    {
        const std::wstring& arg = args[index];
        if (arg.empty())
        {
            continue;
        }
        if (win32::IsGotoArg(arg))
        {
            if (++index >= args.size())
            {
                launch.error = util::TrLabel(L"Missing argument", arg);
                return launch;
            }
            launch.jump_target = args[index];
            continue;
        }
        if (arg[0] == L'-' || arg[0] == L'/')
        {
            if (win32ui::EqualsInsensitive(arg, kEditRegFileArg))
            {
                launch.edit_reg = true;
                continue;
            }
            const std::wstring_view name = std::wstring_view(arg).substr(1);
            const bool regedit_switch = intercepted_regedit || win32ui::EqualsInsensitive(name, L"m") || win32ui::EqualsInsensitive(name, L"c") ||
                                        win32ui::StartsWithInsensitive(name, L"l:") || win32ui::StartsWithInsensitive(name, L"r:");
            if (!regedit_switch)
            {
                launch.error = util::TrLabel(L"Invalid option", arg);
                return launch;
            }
            continue;
        }
        if (LooksLikeRegistryPath(arg))
        {
            launch.jump_target = arg;
            continue;
        }
        const bool reg_file = win32ui::HasFileExtension(arg, L".reg") && GetFileAttributesW(arg.c_str()) != INVALID_FILE_ATTRIBUTES;
        if (reg_file || IsHiveFile(arg))
        {
            (reg_file ? launch.reg_files : launch.hive_files).push_back(win32ui::FullPath(arg.c_str()));
            continue;
        }
        if (!launch.jump_target.empty())
        {
            if (unquoted.empty())
            {
                unquoted = launch.jump_target;
            }
            unquoted.append(L" ").append(arg);
            continue;
        }
        launch.error = win32ui::StartsWithInsensitive(arg, L"HK")                   ? util::TrDetail(L"Registry path not found.", arg)
                       : GetFileAttributesW(arg.c_str()) == INVALID_FILE_ATTRIBUTES ? util::TrDetail(L"Registry file not found.", arg)
                                                                                    : util::TrLabel(L"Invalid argument", arg);
        return launch;
    }
    if (!restart.missing_value.empty())
    {
        launch.error = util::TrLabel(L"Missing argument", restart.missing_value);
        return launch;
    }
    if (!unquoted.empty())
    {
        launch.error = util::TrDetail(L"Registry paths with spaces must be in quotes.", unquoted);
    }
    else if (launch.edit_reg && launch.reg_files.empty() && launch.hive_files.empty())
    {
        launch.error = util::TrLabel(L"Missing argument", kEditRegFileArg);
    }
    std::wstring last_key;
    // regedit opens its last key when the value is present
    if (launch.jump_target.empty() && intercepted_regedit &&
        win32ui::ReadRegistryString(HKEY_CURRENT_USER, L"Software\\Microsoft\\Windows\\CurrentVersion\\Applets\\RegEdit", L"LastKey", &last_key, RRF_NOEXPAND) ==
            ERROR_SUCCESS)
    {
        const size_t root_end = last_key.find(L'\\');
        if (!LooksLikeRegistryPath(last_key) && root_end != std::wstring::npos)
        {
            last_key.erase(0, root_end + 1);
        }
        if (LooksLikeRegistryPath(last_key) && JumpTargetFound(last_key))
        {
            launch.jump_target = std::move(last_key);
        }
    }
    return launch;
}

void ApplyStartupTheme(const workspace::Settings& settings)
{
    win32ui::ThemeMode mode = win32ui::ThemeMode::kSystem;
    win32ui::ParseThemeMode(settings.theme_mode, &mode);
    std::vector<win32ui::ThemePreset> presets;
    std::wstring active = settings.theme_preset;
    if (mode == win32ui::ThemeMode::kCustom)
    {
        ui::ThemePresetStore::Load(&presets, &active);
    }
    const win32ui::ThemePreset* preset = mode == win32ui::ThemeMode::kCustom ? win32ui::FindThemePreset(presets, active) : nullptr;
    win32ui::SetThemeMode(mode, preset ? &preset->colors : nullptr);
}

void ShowStartupError(const std::wstring& message)
{
    if (!cli::PrintErrorToTerminal(message))
    {
        ui::ShowError(nullptr, message);
    }
}

bool RestartAs(const RestartTarget& target, const win32::RestartOptions& restart, int* exit_code)
{
    if (target.is_current())
    {
        return false;
    }
    std::wstring failure;
    DWORD restore_error = ERROR_SUCCESS;
    const bool launched = LaunchTarget(nullptr, target, win32::RestartArguments(target.arg, restart), &failure, &restore_error);
    if (restore_error != ERROR_SUCCESS)
    {
        ShowStartupError(util::Tr(L"RegKit couldn't restore its own security context and must close now."));
        *exit_code = launched ? 0 : 1;
        return true;
    }
    if (!failure.empty())
    {
        ShowStartupError(failure);
    }
    return launched;
}

std::optional<int> RunShellIntegrationCommand(const std::vector<std::wstring>& args)
{
    if (args.empty())
    {
        return std::nullopt;
    }
    const bool install_menu = win32ui::EqualsInsensitive(args.front(), kInstallEditContextMenuArg);
    const bool uninstall_menu = win32ui::EqualsInsensitive(args.front(), kUninstallEditContextMenuArg);
    const bool install_replacement = win32ui::EqualsInsensitive(args.front(), kInstallRegEditReplacementArg);
    if (!install_menu && !uninstall_menu && !install_replacement && !win32ui::EqualsInsensitive(args.front(), kUninstallRegEditReplacementArg))
    {
        return std::nullopt;
    }
    const std::wstring exe_path = win32ui::ModulePath();
    if (exe_path.empty())
    {
        return 1;
    }
    LONG result = ERROR_SUCCESS;
    if (install_menu)
    {
        result = win32::SetEditMenu(exe_path, true);
    }
    else if (uninstall_menu)
    {
        result = win32::RemoveEditMenuIfOwned(exe_path);
    }
    else
    {
        bool conflict = false;
        result = win32::SetRegEditReplacement(exe_path, install_replacement, &conflict, win32::HasCommandLineArg(args, kOverrideArg));
        if (result != ERROR_SUCCESS && conflict)
        {
            return 2;
        }
    }
    return result == ERROR_SUCCESS ? 0 : 1;
}

std::optional<int> RunSettingCommand(const std::vector<std::wstring>& args)
{
    const size_t first = !args.empty() && win32ui::EqualsInsensitive(args.front(), win32::kRestartDataDirArg) ? 2 : 0;
    if (first >= args.size() || !win32ui::EqualsInsensitive(args[first], kSettingArg))
    {
        return std::nullopt;
    }
    std::wstring lines;
    std::wstring dir;
    for (size_t index = 0; index < args.size(); index += 2)
    {
        if (index + 1 == args.size() || args[index + 1].empty())
        {
            return 1;
        }
        if (win32ui::EqualsInsensitive(args[index], kSettingArg))
        {
            lines.append(args[index + 1]).append(L"\n");
        }
        else if (dir.empty() && win32ui::EqualsInsensitive(args[index], win32::kRestartDataDirArg))
        {
            dir = args[index + 1];
        }
        else
        {
            return 1;
        }
    }
    if (!dir.empty() && !ApplyDataDirOverride(dir))
    {
        return 1;
    }
    const std::wstring folder = util::GetAppDataFolder();
    if (folder.empty())
    {
        return 1;
    }
    const std::wstring path = win32ui::JoinPath(folder, L"settings.ini");
    const workspace::StateLock lock(folder, L"Settings");
    if (!lock.owned())
    {
        return 1;
    }
    workspace::Settings settings;
    std::wstring error;
    if (!workspace::LoadSettings(path, &settings, &error) && !error.empty())
    {
        return 1;
    }
    if (!workspace::ParseSettings(lines, &settings, &error))
    {
        return 1;
    }
    return workspace::SaveSettings(path, settings) == ERROR_SUCCESS ? 0 : 1;
}

int MergeRegFiles(const std::vector<std::wstring>& reg_files)
{
    for (const auto& path : reg_files)
    {
        if (!ui::ConfirmRegFileMerge(nullptr, path))
        {
            return 0;
        }
        std::wstring error;
        if (!ImportRegFileFromPath(path, &error))
        {
            ui::ShowRegFileMergeFailed(nullptr, path, error);
            return 1;
        }
        ui::ShowRegFileMergeSucceeded(nullptr, path);
    }
    return 0;
}

// requests sent to the outgoing window can be lost at shutdown
bool HandOffToRunningInstance(std::wstring* jump_target, std::vector<std::wstring>* edit_files, const win32::RestartParent& replaced, DWORD wait_ms)
{
    const HWND existing = win32ui::FindInstanceWindow(MainWindow::InstanceName().c_str(), wait_ms, replaced.pid, replaced.created);
    if (!existing)
    {
        return false;
    }
    constexpr DWORD kSendTimeoutMs = 1500;
    if (!jump_target->empty() && win32ui::SendInstanceText(existing, kExternalJumpCopyDataId, *jump_target, kSendTimeoutMs) != ERROR_SUCCESS)
    {
        return false;
    }
    jump_target->clear();
    for (auto file = edit_files->begin(); file != edit_files->end(); ++file)
    {
        if (win32ui::SendInstanceText(existing, kEditRegFileCopyDataId, *file, kSendTimeoutMs) != ERROR_SUCCESS)
        {
            edit_files->erase(edit_files->begin(), file);
            return false;
        }
    }
    win32ui::BringToFront(existing);
    return true;
}

int RunMessageLoop(MainWindow& window)
{
    MSG msg = {};
    for (BOOL available; (available = GetMessageW(&msg, nullptr, 0, 0)) != 0;)
    {
        if (available == -1)
        {
            ui::ShowError(nullptr, util::Tr(L"Message loop failed unexpectedly."));
            return 1;
        }
        if (!window.TranslateAccelerator(msg))
        {
            TranslateMessage(&msg);
            DispatchMessageW(&msg);
        }
    }
    return static_cast<int>(msg.wParam);
}

int Run(HINSTANCE instance, int cmd_show)
{
    win32ui::HardenProcess();
    const auto args = win32ui::CommandLineArgs();
    if (const std::optional<int> exit_code = RunShellIntegrationCommand(args))
    {
        return *exit_code;
    }
    if (const std::optional<int> exit_code = RunSettingCommand(args))
    {
        return *exit_code;
    }

    const win32ui::GuiRuntime runtime;
    if (!runtime.com_ok())
    {
        ShowStartupError(util::Tr(L"COM initialization failed."));
        return 1;
    }
    win32ui::RegisterDialogClass(instance, L"RegKit.Dialog", appearance::DialogThemeHooks(), IDI_APPICON);
    win32ui::SetListGridIcons(IDI_ICON_DARK_GRID, IDI_ICON_LIGHT_GRID);

    int cli_exit = 0;
    if (IsRegEditLaunch(args) ? cli::Execute({args.begin() + 1, args.end()}, &cli_exit) : cli::Execute(args, &cli_exit))
    {
        return cli_exit;
    }
    const auto& restart = win32::GetRestartOptions();
    const bool data_dir_failed = restart.data_dir && !ApplyDataDirOverride(*restart.data_dir);
    workspace::Settings requested;
    const bool readable = data_dir_failed && !restart.data_dir->empty() &&
                          workspace::LoadSettings(win32ui::JoinPath(*restart.data_dir, L"settings.ini"), &requested);
    const auto& startup_settings = readable ? requested : LoadStartupSettings().settings;
    if (util::LoadLanguage(startup_settings.language))
    {
        win32ui::SetTextHook(win32ui::Translate);
    }
    if (data_dir_failed)
    {
        ShowStartupError(util::TrDetail(L"The data folder couldn't be used.", *restart.data_dir));
        return 1;
    }
    ApplyStartupTheme(startup_settings);
    if (LoadStartupSettings().loaded)
    {
        util::SetCurrentUserFollowsShell(startup_settings.hkcu_follows_shell_user);
    }
    LaunchArgs launch = ParseLaunchArgs(restart);
    if (!launch.error.empty())
    {
        ShowStartupError(launch.error);
        return 1;
    }
    const auto& restart_parent = restart.parent;
    if (restart.restore_session && !restart_parent.pid)
    {
        ShowStartupError(util::TrLabel(L"Invalid option", win32::kRestartSessionArg));
        return 1;
    }
    const RestartTarget* restart_target = nullptr;
    for (const RestartTarget* target : {&kTrustedInstallerTarget, &kSystemTarget, &kAdminTarget})
    {
        if (win32::HasCommandLineArg(restart.targets, target->arg))
        {
            restart_target = target;
            break;
        }
    }
    if (!restart_target && !win32::HasCommandLineArg(restart.targets, kRestartUserArg))
    {
        restart_target = startup_settings.always_run_as_trustedinstaller ? &kTrustedInstallerTarget
                         : startup_settings.always_run_as_system         ? &kSystemTarget
                         : startup_settings.always_run_as_admin          ? &kAdminTarget
                                                                         : nullptr;
    }
    int restart_exit = 0;
    if (restart_target && RestartAs(*restart_target, restart, &restart_exit))
    {
        return restart_exit;
    }

    // without a terminal, window offers the nearest key instead
    if (!launch.jump_target.empty() && !JumpTargetFound(launch.jump_target) &&
        cli::PrintErrorToTerminal(util::TrDetail(L"Registry path not found.", launch.jump_target)))
    {
        return 1;
    }
    if (!launch.edit_reg && !launch.reg_files.empty())
    {
        return MergeRegFiles(launch.reg_files);
    }

    // without its creation time a reused id can name another process
    if (restart_parent.created != 0)
    {
        const DWORD error = win32ui::WaitForProcessExit(restart_parent.pid, restart_parent.created, 30000);
        // system and trustedinstaller instances can deny the wait
        if (error != ERROR_SUCCESS && error != ERROR_ACCESS_DENIED)
        {
            ShowStartupError(util::TrError(L"The previous RegKit window did not close.", error));
            return 1;
        }
    }

    std::vector<std::wstring>& edit_files = launch.hive_files;
    if (launch.edit_reg)
    {
        edit_files.insert(edit_files.begin(), launch.reg_files.begin(), launch.reg_files.end());
    }
    win32ui::UniqueHandle instance_mutex;
    if (startup_settings.single_instance && !MainWindow::InstanceName().empty())
    {
        instance_mutex.reset(CreateMutexW(nullptr, TRUE, MainWindow::InstanceName().c_str()));
        const DWORD mutex_error = GetLastError();
        // mutex creation can precede window registration in a concurrent launch
        const bool wait = (mutex_error == ERROR_ALREADY_EXISTS || mutex_error == ERROR_ACCESS_DENIED) && restart_parent.pid == 0;
        if (!restart.restore_session && HandOffToRunningInstance(&launch.jump_target, &edit_files, restart_parent, wait ? 3000 : 0))
        {
            return 0;
        }
    }

    MainWindow window;
    if (!window.Create(instance))
    {
        // a failed create can leave a quit message that dismisses the error dialog
        MSG quit;
        PeekMessageW(&quit, nullptr, WM_QUIT, WM_QUIT, PM_REMOVE);
        ShowStartupError(util::Tr(L"Failed to create the main window."));
        return 1;
    }
    if (!launch.jump_target.empty())
    {
        window.QueueExternalJump(launch.jump_target);
    }
    for (const auto& path : edit_files)
    {
        window.OpenFile(path);
    }
    window.Show(cmd_show);
    return RunMessageLoop(window);
}

} // namespace
} // namespace regkit

_Use_decl_annotations_ int WINAPI wWinMain(HINSTANCE instance, HINSTANCE, PWSTR, int cmd_show)
{
    return regkit::Run(instance, cmd_show);
}
