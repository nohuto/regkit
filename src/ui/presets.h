// Copyright (C) 2026 nohuto
// SPDX-License-Identifier: AGPL-3.0-or-later

#pragma once

#include <win32ui/theme/theme_presets.h>

#include <string>
#include <vector>

namespace regkit::ui
{

class ThemePresetStore
{
  public:
    static std::wstring Path();
    static win32ui::ThemePresetLoad Load(std::vector<win32ui::ThemePreset>* presets, std::wstring* active_name, std::wstring* error = nullptr);
    static bool ImportFromFile(const std::wstring& path, std::vector<win32ui::ThemePreset>* presets, std::wstring* error);
    static bool ExportToFile(const std::wstring& path, const std::vector<win32ui::ThemePreset>& presets, std::wstring* error);
};

} // namespace regkit::ui
