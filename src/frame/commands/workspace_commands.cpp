// Copyright (C) 2026 nohuto
// SPDX-License-Identifier: AGPL-3.0-or-later

#include "frame/window_impl.h"

#include "frame/commands/command_detail.h"
#include "frame/tools/launch_bridge.h"
#include "frame/tools/research_links.h"
#include "ui/feedback.h"
#include "win32/process_rights.h"
#include "win32/registry_native.h"
#include "win32/restart.h"
#include "win32/shell_integration.h"
#include "win32/shell_paths.h"
#include "win32/translation.h"

#include <win32ui/dialog/autocomplete.h>
#include <win32ui/dialog/message_dialog.h>
#include <win32ui/system/paths.h>
#include <win32ui/system/process_launch.h>
#include <win32ui/system/process_token.h>
#include <win32ui/system/shell_open.h>
#include <win32ui/theme/palette.h>
#include <win32ui/theme/preset_editor.h>

namespace regkit
{
using namespace command_detail;

bool MainWindow::Impl::HandleWorkspaceAppearanceCommand(int command_id)
{
    if (const auto* link = frame::ResearchLinkForCommand(command_id))
    {
        win32ui::ShellOpen(hwnd_, link->url);
        return true;
    }
    if (command_id >= cmd::kTabClose && command_id <= cmd::kTabSelectMax)
    {
        return HandleTabCommand(command_id);
    }
    if (command_id >= cmd::kOptionsLanguageAuto && command_id <= cmd::kOptionsLanguageMax)
    {
        const size_t index = static_cast<size_t>(command_id - cmd::kOptionsLanguageBase);
        const std::wstring code = command_id == cmd::kOptionsLanguageAuto ? L"" : index < language_packs_.size() ? language_packs_[index].code
                                                                                                                 : settings_.language;
        if (code != settings_.language)
        {
            settings_.language = code;
            SaveSettings();
            BuildMenus();
            if (ui::PromptChoice(hwnd_, util::Tr(L"Restart RegKit now to apply the language?"), util::Tr(L"Language"), util::Tr(L"Restart"), L"", util::Tr(L"Later")) == IDYES)
            {
                RequestClose(CloseAction::kRestart);
            }
        }
        return true;
    }
    return HandleWindowAppearanceCommand(command_id) || HandleLaunchHelpCommand(command_id) || HandleFavoritesCommand(command_id);
}

bool MainWindow::Impl::HandleWindowAppearanceCommand(int command_id)
{
    switch (command_id)
    {
    case cmd::kWindowNew:
        if (const DWORD error = win32ui::LaunchProcess(hwnd_, win32ui::ModulePath().c_str(), L""); error != ERROR_SUCCESS)
        {
            win32ui::ShowError(hwnd_, util::Tr(L"A new RegKit window couldn't be opened."), error);
        }
        return true;
    case cmd::kWindowClose:
        RequestClose(CloseAction::kExit);
        return true;
    case cmd::kWindowAlwaysOnTop:
        settings_.always_on_top = !settings_.always_on_top;
        ApplyAlwaysOnTop();
        SaveSettings();
        return true;
    case cmd::kOptionsThemeSystem:
    case cmd::kOptionsThemeLight:
    case cmd::kOptionsThemeDark:
    case cmd::kOptionsThemeCustom:
        ApplyThemeMode(command_id == cmd::kOptionsThemeSystem ? win32ui::ThemeMode::kSystem : command_id == cmd::kOptionsThemeLight ? win32ui::ThemeMode::kLight
                                                                                          : command_id == cmd::kOptionsThemeDark    ? win32ui::ThemeMode::kDark
                                                                                                                                    : win32ui::ThemeMode::kCustom);
        SaveSettings();
        return true;
    case cmd::kOptionsThemePresets:
        win32ui::ShowThemePresetEditor(hwnd_, util::ThemePresetPath(), settings_.theme_preset, [this](const std::wstring& name) {
            settings_.theme_preset = name;
            ApplyThemeMode(win32ui::ThemeMode::kCustom);
            SaveSettings();
        });
        return true;
    case cmd::kOptionsIconSetPhosphor:
    case cmd::kOptionsIconSetClassic:
    case cmd::kOptionsIconSetCustom:
        settings_.icon_set = command_id == cmd::kOptionsIconSetPhosphor  ? kIconSetPhosphor
                             : command_id == cmd::kOptionsIconSetClassic ? kIconSetClassic
                                                                         : kIconSetCustom;
        ReloadThemeIcons();
        win32ui::RefreshToolbar(toolbar_);
        SaveSettings();
        return true;
    default:
        return false;
    }
}

bool MainWindow::Impl::HandleLaunchHelpCommand(int command_id)
{
    struct RunAs
    {
        int direct;
        int toggle;
        bool& enabled;
        const RestartTarget& target;
    };

    const RunAs policies[] = {
        {cmd::kOptionsRestartAdmin, cmd::kOptionsAlwaysRunAdmin, settings_.always_run_as_admin, kAdminTarget},
        {cmd::kOptionsRestartSystem, cmd::kOptionsAlwaysRunSystem, settings_.always_run_as_system, kSystemTarget},
        {cmd::kOptionsRestartTrustedInstaller, cmd::kOptionsAlwaysRunTrustedInstaller, settings_.always_run_as_trustedinstaller, kTrustedInstallerTarget},
    };
    for (const auto& policy : policies)
    {
        if (command_id == policy.direct)
        {
            OnClose(&policy.target);
            return true;
        }
        if (command_id != policy.toggle)
        {
            continue;
        }
        policy.enabled = !policy.enabled;
        if (policy.enabled)
        {
            for (const auto& other : policies)
            {
                other.enabled = other.toggle == command_id;
            }
        }
        SaveSettings();
        if (policy.enabled && !policy.target.is_current())
        {
            OnClose(&policy.target);
        }
        return true;
    }
    switch (command_id)
    {
    case cmd::kOptionsRestartUser:
        {
            static const RestartTarget user = {win32::kRestartUserArg, nullptr, win32ui::LaunchAsShellUser, nullptr, util::TrNoop(L"Failed to restart as the signed-in user."), nullptr};
            constexpr size_t kMaxTokenCommandLength = 1024;
            std::wstring exe;
            win32ui::AppendArgument(&exe, win32ui::ModulePath());
            if (exe.size() + 1 + win32::RestartArguments(user.arg).size() > kMaxTokenCommandLength)
            {
                ui::ShowError(hwnd_, util::TrDetail(user.launch_failure, util::Tr(L"The command line is too long.")));
                return true;
            }
            OnClose(&user);
            return true;
        }
    case cmd::kOptionsReplaceRegEdit:
        ReplaceRegEdit(!win32::IsRegEditReplacementRegistered(win32ui::ModulePath()));
        return true;
    case cmd::kOptionsEditContextMenu:
        SetEditContextMenu(!win32::IsEditMenuRegistered(win32ui::ModulePath()));
        return true;
    case cmd::kOptionsSingleInstance:
        settings_.single_instance = !settings_.single_instance;
        SaveSettings();
        return true;
    case cmd::kOptionsHkcuFollowsUser:
        // running workers would read or change part of HKCU as the other user
        if (util::ShellUserDiffers())
        {
            key_copy_session_.CancelAndJoin();
            StopReplace();
            key_watcher_.Close();
            if (compare_session_.running())
            {
                compare_session_.CancelAndJoin();
                SetStatusMessage(L"");
            }
            for (SearchTab& tab : search_tabs_)
            {
                if (tab.run)
                {
                    tab.run->Stop();
                    tab.stopped = true;
                    FinishSearch(&tab);
                }
                if (search_sort_generation_ && tab.generation == search_sort_generation_)
                {
                    tab.sort_dirty = true;
                }
                ++tab.sort_revision;
            }
            search_preview_loader_.Stop();
            search_sort_loader_.Stop();
            search_sort_generation_ = 0;
            local_session_->undo = {};
            for (const TabEntry& entry : tabs_)
            {
                if (entry.kind == TabEntry::Kind::kRegistry && entry.session && entry.session->mode == RegistryMode::kLocal)
                {
                    entry.session->undo = {};
                }
            }
        }
        settings_.hkcu_follows_shell_user = !settings_.hkcu_follows_shell_user;
        util::SetCurrentUserFollowsShell(settings_.hkcu_follows_shell_user);
        SaveSettings();
        ReloadLocalRoots();
        UpdateStatus();
        return true;
    case cmd::kOptionsBackupRestore:
        // privileges stay enabled only while this mode is on, never save the mode
        if (backup_privileges_)
        {
            backup_privileges_.reset();
        }
        else
        {
            backup_privileges_ = std::make_unique<win32ui::PrivilegeScope>(std::initializer_list<const wchar_t*>{SE_BACKUP_NAME, SE_RESTORE_NAME});
            if (!backup_privileges_->held())
            {
                backup_privileges_.reset();
                ui::ShowError(hwnd_, util::Tr(L"Backup/restore mode needs the backup and restore privileges. Run RegKit elevated."));
            }
        }
        util::SetBackupRestoreMode(backup_privileges_ != nullptr);
        RegistryStore::NoteKeyChange();
        RefreshWholeTree();
        UpdateValueListForNode(browse_.current_node());
        UpdateStatus();
        return true;
    case cmd::kOptionsAutoComplete:
        settings_.autocomplete = !settings_.autocomplete;
        win32ui::SetAutoCompleteEnabled(settings_.autocomplete);
        SaveSettings();
        return true;
    case cmd::kOptionsHiveFileDir:
        OpenHiveFileDir();
        return true;
    case cmd::kOptionsPortableData:
        if (ui::PromptChoice(hwnd_, util::TrDetail(L"Restart RegKit with the data in this folder? Nothing is copied.", util::OtherDataFolder()), util::Tr(L"Data Folder"), util::Tr(L"Restart"), L"", util::Tr(L"Cancel")) == IDYES)
        {
            RequestClose(CloseAction::kSwitchData);
        }
        return true;
    case cmd::kOptionsResetSettings:
        if (ui::PromptChoice(hwnd_, util::Tr(L"Reset all settings and restart RegKit?"), util::Tr(L"Reset Settings"), util::Tr(L"Reset"), L"", util::Tr(L"Cancel")) == IDYES)
        {
            RequestClose(CloseAction::kReset);
        }
        return true;
    case cmd::kHelpAbout:
        ui::ShowAbout(hwnd_);
        return true;
    case cmd::kHelpContents:
        win32ui::ShellOpen(hwnd_, kHelpUrl);
        return true;
    case cmd::kHelpDiscord:
        win32ui::ShellOpen(hwnd_, kDiscordUrl);
        return true;
    case cmd::kHelpCheckUpdates:
        updates_.Check(false);
        return true;
    case cmd::kHelpAutoCheckUpdates:
        settings_.auto_check_updates = !settings_.auto_check_updates;
        SaveSettings();
        return true;
    default:
        return false;
    }
}

} // namespace regkit
