// Copyright (C) 2026 nohuto
// SPDX-License-Identifier: AGPL-3.0-or-later

#include "workspace/settings.h"

#include "records/escaped_fields.h"
#include "win32/file_text.h"
#include "win32/shell_paths.h"
#include "workspace/state_file.h"

#include <win32ui/system/strings.h>

#include <algorithm>
#include <cstdlib>
#include <span>
#include <utility>

namespace regkit::workspace
{
namespace
{

struct BoolField
{
    const wchar_t* key;
    bool Settings::* member;
};

struct IntField
{
    const wchar_t* key;
    int Settings::* member;
};

struct TextField
{
    const wchar_t* key;
    std::wstring Settings::* member;
};

constexpr BoolField kBoolFields[] = {
    {L"clear_history_on_exit", &Settings::clear_history_on_exit},
    {L"clear_tabs_on_exit", &Settings::clear_tabs_on_exit},
    {L"view_toolbar", &Settings::show_toolbar},
    {L"view_address_bar", &Settings::show_address_bar},
    {L"view_filter_bar", &Settings::show_filter_bar},
    {L"view_tab_control", &Settings::show_tab_control},
    {L"view_tree", &Settings::show_tree},
    {L"view_history", &Settings::show_history},
    {L"view_status_bar", &Settings::show_status_bar},
    {L"view_keys_in_list", &Settings::show_keys_in_list},
    {L"view_simulated_keys", &Settings::show_simulated_keys},
    {L"view_extra_hives", &Settings::show_extra_hives},
    {L"view_value_grid", &Settings::show_value_grid},
    {L"view_auto_refresh", &Settings::auto_refresh},
    {L"view_simple_mode", &Settings::simple_mode},
    {L"hkcu_follows_shell_user", &Settings::hkcu_follows_shell_user},
    {L"save_tree_state", &Settings::save_tree_state},
    {L"auto_check_updates", &Settings::auto_check_updates},
    {L"default_reset_enabled", &Settings::default_reset_enabled},
    {L"always_run_as_admin", &Settings::always_run_as_admin},
    {L"always_run_as_system", &Settings::always_run_as_system},
    {L"always_run_as_trustedinstaller", &Settings::always_run_as_trustedinstaller},
    {L"always_on_top", &Settings::always_on_top},
    {L"single_instance", &Settings::single_instance},
    {L"autocomplete", &Settings::autocomplete},
    {L"read_only", &Settings::read_only},
    {L"font_italic", &Settings::font_italic},
};

constexpr IntField kPositiveFields[] = {
    {L"tree_width", &Settings::tree_width},
    {L"history_height", &Settings::history_height},
    {L"font_size", &Settings::font_size},
    {L"font_weight", &Settings::font_weight},
};

constexpr IntField kPlacementFields[] = {
    {L"window_x", &Settings::window_x},
    {L"window_y", &Settings::window_y},
    {L"window_width", &Settings::window_width},
    {L"window_height", &Settings::window_height},
    {L"window_dpi", &Settings::window_dpi},
};

constexpr TextField kTextFields[] = {
    {L"theme_mode", &Settings::theme_mode},
    {L"theme_preset", &Settings::theme_preset},
    {L"icon_set", &Settings::icon_set},
    {L"font_face", &Settings::font_face},
    {L"language", &Settings::language},
};

template <typename Field>
const Field* FindField(std::wstring_view key, std::span<const Field> fields)
{
    for (const Field& field : fields)
    {
        if (win32ui::EqualsInsensitive(key, field.key))
        {
            return &field;
        }
    }
    return nullptr;
}

bool Indexed(std::wstring_view key, std::wstring_view prefix, size_t* index)
{
    uint64_t value = 0;
    if (!win32ui::StartsWithInsensitive(key, prefix) || !record_fields::ParseUnsigned(key.substr(prefix.size()), 4096, &value))
    {
        return false;
    }
    *index = static_cast<size_t>(value);
    return true;
}

template <typename T>
void SetIndexed(std::vector<T>* items, size_t index, T value, const T& fill = T())
{
    if (index >= items->size())
    {
        items->resize(index + 1, fill);
    }
    (*items)[index] = std::move(value);
}

void Line(std::wstring* output, std::wstring_view key, std::wstring_view value)
{
    output->append(key).append(L"=").append(value).append(L"\n");
}

} // namespace

bool ParseSettings(std::wstring_view content, Settings* output, std::wstring* error)
{
    Settings settings = output ? *output : Settings{};
    size_t line_number = 0;
    for (const std::wstring_view line : win32ui::LineViews(content))
    {
        ++line_number;
        const size_t separator = line.find(L'=');
        if (separator == std::wstring::npos)
        {
            if (win32ui::IsBlank(line))
            {
                continue;
            }
            if (error)
            {
                *error = util::BadLineReason(line_number);
            }
            return false;
        }
        const std::wstring key = win32ui::TrimWhitespace(std::wstring_view(line).substr(0, separator));
        const std::wstring value = win32ui::TrimWhitespace(std::wstring_view(line).substr(separator + 1));
        const int number = _wtoi(value.c_str());
        size_t index = 0;
        if (const auto* bool_field = FindField<BoolField>(key, kBoolFields))
        {
            settings.*(bool_field->member) = win32ui::ParseBool(value);
        }
        else if (const auto* positive_field = FindField<IntField>(key, kPositiveFields))
        {
            if (number > 0)
            {
                settings.*(positive_field->member) = number;
            }
        }
        else if (const auto* placement_field = FindField<IntField>(key, kPlacementFields))
        {
            settings.*(placement_field->member) = number;
        }
        else if (const auto* text_field = FindField<TextField>(key, kTextFields))
        {
            settings.*(text_field->member) = value;
        }
        else if (win32ui::EqualsInsensitive(key, L"window_maximized"))
        {
            settings.window_maximized = win32ui::ParseBool(value);
        }
        else if (win32ui::EqualsInsensitive(key, L"save_tab_types"))
        {
            settings.save_tab_kinds = number & kSaveTabsAll;
        }
        else if (win32ui::EqualsInsensitive(key, L"font_use_default"))
        {
            settings.use_custom_font = !win32ui::ParseBool(value);
        }
        else if (win32ui::EqualsInsensitive(key, L"font_charset"))
        {
            settings.font_charset = number;
        }
        else if (Indexed(key, L"trace_recent_", &index))
        {
            SetIndexed(&settings.recent_traces, index, value);
        }
        else if (Indexed(key, L"default_recent_", &index))
        {
            SetIndexed(&settings.recent_defaults, index, value);
        }
        else if (Indexed(key, L"value_column_width_", &index))
        {
            SetIndexed(&settings.value_column_widths, index, number);
        }
        else if (Indexed(key, L"value_column_visible_", &index))
        {
            SetIndexed(&settings.value_column_visible, index, win32ui::ParseBool(value), true);
        }
    }
    if (settings.always_run_as_trustedinstaller)
    {
        settings.always_run_as_system = false;
        settings.always_run_as_admin = false;
    }
    else if (settings.always_run_as_system)
    {
        settings.always_run_as_admin = false;
    }
    if (output)
    {
        *output = std::move(settings);
    }
    return true;
}

std::wstring SerializeSettings(const Settings& settings)
{
    std::wstring content;
    for (const BoolField& field : kBoolFields)
    {
        Line(&content, field.key, settings.*(field.member) ? L"1" : L"0");
    }
    for (const IntField& field : kPositiveFields)
    {
        if (settings.*(field.member) > 0)
        {
            Line(&content, field.key, std::to_wstring(settings.*(field.member)));
        }
    }
    for (const TextField& field : kTextFields)
    {
        Line(&content, field.key, settings.*(field.member));
    }
    if (settings.window_width > 0 && settings.window_height > 0)
    {
        for (const IntField& field : kPlacementFields)
        {
            Line(&content, field.key, std::to_wstring(settings.*(field.member)));
        }
        Line(&content, L"window_maximized", settings.window_maximized ? L"1" : L"0");
    }
    Line(&content, L"save_tab_types", std::to_wstring(settings.save_tab_kinds));
    Line(&content, L"font_use_default", settings.use_custom_font ? L"0" : L"1");
    if (settings.font_charset >= 0)
    {
        Line(&content, L"font_charset", std::to_wstring(settings.font_charset));
    }
    for (size_t index = 0; index < settings.recent_traces.size(); ++index)
    {
        if (!settings.recent_traces[index].empty())
        {
            Line(&content, L"trace_recent_" + std::to_wstring(index), settings.recent_traces[index]);
        }
    }
    for (size_t index = 0; index < settings.recent_defaults.size(); ++index)
    {
        if (!settings.recent_defaults[index].empty())
        {
            Line(&content, L"default_recent_" + std::to_wstring(index), settings.recent_defaults[index]);
        }
    }
    const size_t columns = std::max(settings.value_column_widths.size(), settings.value_column_visible.size());
    for (size_t index = 0; index < columns; ++index)
    {
        const bool visible = index >= settings.value_column_visible.size() || settings.value_column_visible[index];
        Line(&content, L"value_column_width_" + std::to_wstring(index), std::to_wstring(index < settings.value_column_widths.size() ? settings.value_column_widths[index] : 0));
        Line(&content, L"value_column_visible_" + std::to_wstring(index), visible ? L"1" : L"0");
    }
    return content;
}

Settings DefaultOptions(const Settings& settings)
{
    Settings reset;
    reset.window_x = settings.window_x;
    reset.window_y = settings.window_y;
    reset.window_width = settings.window_width;
    reset.window_height = settings.window_height;
    reset.window_dpi = settings.window_dpi;
    reset.window_maximized = settings.window_maximized;
    reset.tree_width = settings.tree_width;
    reset.history_height = settings.history_height;
    reset.recent_traces = settings.recent_traces;
    reset.recent_defaults = settings.recent_defaults;
    reset.value_column_widths = settings.value_column_widths;
    reset.value_column_visible = settings.value_column_visible;
    if (!settings.use_custom_font)
    {
        reset.font_face = settings.font_face;
        reset.font_size = settings.font_size;
        reset.font_weight = settings.font_weight;
        reset.font_charset = settings.font_charset;
        reset.font_italic = settings.font_italic;
    }
    return reset;
}

bool LoadSettings(const std::wstring& path, Settings* settings, std::wstring* error)
{
    std::wstring content;
    std::wstring reason;
    const bool loaded = settings && util::ReadStateFile(path, &content, &reason) && !content.empty() && ParseSettings(content, settings, &reason);
    NoteStateRead(path, !reason.empty());
    if (loaded)
    {
        return true;
    }
    if (error)
    {
        *error = std::move(reason);
    }
    return false;
}

DWORD SaveSettings(const std::wstring& path, const Settings& settings, Settings* previous)
{
    const StateLock lock(util::GetAppDataFolder(), L"Settings");
    if (!lock.owned())
    {
        return ERROR_LOCK_VIOLATION;
    }
    Settings merged;
    if (!previous || !LoadSettings(path, &merged))
    {
        merged = settings;
    }
    else
    {
        const auto update = [&](auto member) {
            if (settings.*member != previous->*member)
            {
                merged.*member = settings.*member;
            }
        };
        for (const auto& field : kBoolFields)
        {
            update(field.member);
        }
        if (settings.always_run_as_admin != previous->always_run_as_admin ||
            settings.always_run_as_system != previous->always_run_as_system ||
            settings.always_run_as_trustedinstaller != previous->always_run_as_trustedinstaller)
        {
            merged.always_run_as_admin = settings.always_run_as_admin;
            merged.always_run_as_system = settings.always_run_as_system;
            merged.always_run_as_trustedinstaller = settings.always_run_as_trustedinstaller;
        }
        for (const auto& field : kPositiveFields)
        {
            update(field.member);
        }
        for (const auto& field : kTextFields)
        {
            update(field.member);
        }
        for (const auto& field : kPlacementFields)
        {
            update(field.member);
        }
        update(&Settings::window_maximized);
        const int changed = settings.save_tab_kinds ^ previous->save_tab_kinds;
        merged.save_tab_kinds = (merged.save_tab_kinds & ~changed) | (settings.save_tab_kinds & changed);
        update(&Settings::use_custom_font);
        update(&Settings::font_charset);
        update(&Settings::recent_traces);
        update(&Settings::recent_defaults);
        update(&Settings::value_column_widths);
        update(&Settings::value_column_visible);
    }
    const DWORD result = WriteStateFile(path, SerializeSettings(merged));
    if (previous && result == ERROR_SUCCESS)
    {
        *previous = settings;
    }
    return result;
}

} // namespace regkit::workspace
