// Copyright (C) 2026 nohuto
// SPDX-License-Identifier: AGPL-3.0-or-later

#include "frame/window_impl.h"

#include "ui/feedback.h"
#include "win32/shell_paths.h"

#include <win32ui/theme/preset_editor.h>
#include <win32ui/theme/theme_presets.h>

namespace regkit
{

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

    const auto apply = [this](const std::wstring& active_name) { ApplyThemePresetByName(active_name, true); };
    ui::ReportUnlessCancelled(hwnd_, win32ui::ShowThemePresetEditor(hwnd_, util::ThemePresetPath(), &theme_presets_, settings_.theme_preset, apply));
}

} // namespace regkit
