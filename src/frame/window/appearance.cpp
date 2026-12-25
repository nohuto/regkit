// Copyright (C) 2026 nohuto
// SPDX-License-Identifier: AGPL-3.0-or-later

#include "frame/window_impl.h"

#include "ui/feedback.h"
#include "ui/presets.h"
#include "win32/file_dialog.h"
#include "win32/translation.h"

#include <win32ui/dialog/text_prompt.h>
#include <win32ui/system/shell_open.h>
#include <win32ui/system/strings.h>
#include <win32ui/theme/preset_editor.h>
#include <win32ui/theme/theme_presets.h>

namespace regkit
{

namespace
{

constexpr COMDLG_FILTERSPEC kThemeFilter[] = {{util::TrNoop(L"RegKit Theme Presets (*.rktheme)"), L"*.rktheme"}, {util::TrNoop(L"All Files (*.*)"), L"*.*"}};

}

void MainWindow::Impl::ShowThemePresetsDialog()
{
    if (theme_presets_.empty())
    {
        LoadThemePresets();
        if (theme_presets_.empty())
        {
            return;
        }
    }

    win32ui::PresetEditorHooks hooks;
    hooks.prompt_name = [](HWND owner, const wchar_t* title, const std::wstring& initial, std::wstring* name) {
        *name = initial;
        if (win32ui::PromptText(owner, {.title = title, .label = util::Tr(L"Preset name:")}, name) != 0)
        {
            return false;
        }
        // preset reader trims names
        *name = win32ui::TrimWhitespace(*name);
        if (name->empty())
        {
            ui::ShowError(owner, util::Tr(L"Preset name can't be empty."));
            return false;
        }
        return true;
    };
    hooks.confirm_delete = [](HWND owner, const std::wstring& name) { return ui::ConfirmDelete(owner, util::Tr(L"Delete Preset"), util::Tr(L"Delete this item?"), {name}); };
    hooks.import_presets = [](HWND owner, std::vector<win32ui::ThemePreset>* presets) {
        std::wstring path;
        if (!ui::PromptOpenFile(owner, kThemeFilter, &path))
        {
            return false;
        }
        std::wstring error;
        if (!ui::ThemePresetStore::ImportFromFile(path, presets, &error))
        {
            ui::ShowError(owner, error.empty() ? util::Tr(L"Failed to import theme presets.") : error);
            return false;
        }
        return true;
    };
    hooks.export_presets = [](HWND owner, const std::vector<win32ui::ThemePreset>& presets) {
        std::wstring path;
        win32::OpenAfter open_after = win32::OpenAfter::kNone;
        if (!ui::ReportUnlessCancelled(owner, win32::ChooseFileToSave(owner, kThemeFilter, {}, &path, &open_after)))
        {
            return;
        }
        std::wstring error;
        if (!ui::ThemePresetStore::ExportToFile(path, presets, &error))
        {
            ui::ShowError(owner, error.empty() ? util::Tr(L"Failed to export theme presets.") : error);
        }
        else if (open_after == win32::OpenAfter::kEditor)
        {
            ui::ReportUnlessCancelled(owner, win32ui::ShellOpen(owner, path.c_str(), L".txt"));
        }
    };
    hooks.apply = [](void* context, const std::vector<win32ui::ThemePreset>& presets, const std::wstring& active_name) {
        return static_cast<MainWindow::Impl*>(context)->UpdateThemePresets(presets, active_name);
    };
    hooks.context = this;
    ui::ReportUnlessCancelled(hwnd_, win32ui::ShowThemePresetEditor(hwnd_, theme_presets_, settings_.theme_preset, &hooks));
}

} // namespace regkit
