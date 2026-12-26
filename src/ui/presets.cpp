// Copyright (C) 2026 nohuto
// SPDX-License-Identifier: AGPL-3.0-or-later

#include "ui/presets.h"

#include "win32/shell_paths.h"
#include "win32/translation.h"

#include <win32ui/theme/theme_presets.h>

namespace regkit::ui
{

namespace
{

std::wstring ProblemText(const win32ui::ThemePresetResult& result)
{
    const std::wstring text = win32ui::ThemePresetErrorText(result);
    const bool parse = result.error == win32ui::ThemePresetError::kBadLine || result.error == win32ui::ThemePresetError::kMissingName || result.error == win32ui::ThemePresetError::kDuplicateName;
    return parse ? util::TrDetail(L"The theme preset file contains an entry RegKit can't parse.", text) : text;
}

} // namespace

std::wstring ThemePresetStore::Path()
{
    return util::GetAppDataFolder(L"theme_presets.rktheme");
}

win32ui::ThemePresetLoad ThemePresetStore::Load(std::vector<win32ui::ThemePreset>* presets, std::wstring* active_name, std::wstring* error)
{
    const win32ui::ThemePresetLoad load = win32ui::LoadThemePresetFile(Path(), presets, active_name);
    if (error)
    {
        *error = load.result.error == win32ui::ThemePresetError::kNone ? std::wstring() : ProblemText(load.result);
    }
    return load;
}

} // namespace regkit::ui
