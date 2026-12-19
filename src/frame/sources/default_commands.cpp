// Copyright (C) 2026 nohuto
// SPDX-License-Identifier: AGPL-3.0-or-later

#include "frame/window_impl.h"

#include "defaults/default_data.h"
#include "defaults/default_loader.h"
#include "frame/commands/command_ids.h"
#include "frame/sources/source_detail.h"
#include "frame/sources/source_worker.h"
#include "trace/trace_data.h"
#include "trace/trace_paths.h"
#include "ui/feedback.h"
#include "win32/translation.h"

#include <win32ui/system/paths.h>
#include <win32ui/system/strings.h>

#include <algorithm>
#include <shared_mutex>

namespace regkit
{
using namespace window_detail;

frame::SourceLists::Refresh frame::SourceLists::AddDefaultFromFile(HWND hwnd, const std::wstring& label, const std::wstring& path)
{
    if (path.empty())
    {
        return Refresh::kNone;
    }
    std::wstring source = path;
    std::wstring use_label = label;
    if (!win32ui::IsFile(source.c_str()))
    {
        std::wstring bundled = ResolveBundledDefaultPath(path, bundled_defaults_);
        if (!bundled.empty() && win32ui::IsFile(bundled.c_str()))
        {
            source = bundled;
            if (use_label.empty())
            {
                use_label = path;
            }
        }
        else
        {
            ui::ShowError(hwnd, util::Tr(L"Default file not found."));
            return Refresh::kNone;
        }
    }
    if (use_label.empty())
    {
        use_label = win32ui::FileBaseName(source);
    }
    if (use_label.empty())
    {
        use_label = L"Default";
    }
    source = win32ui::FullPath(source.c_str());
    for (const auto& defaults : active_defaults_)
    {
        if (win32ui::EqualsInsensitive(defaults.source_path, source))
        {
            return Refresh::kNone;
        }
    }
    std::wstring source_lower = win32ui::ToLower(source);
    if (default_parse_sessions_.find(source_lower) != default_parse_sessions_.end())
    {
        return Refresh::kNone;
    }

    auto session = std::make_unique<DefaultParseSession>();
    session->source_path = source;
    session->source_lower = source_lower;
    session->data = std::make_shared<defaults::Data>();
    const wchar_t* title = util::Tr(L"Default entries");
    if (!RegisterSource(hwnd, use_label, title, std::move(session), default_parse_sessions_, active_defaults_, [hwnd](DefaultParseSession* pending) { return StartDefaultParseThread(hwnd, pending); }))
    {
        return Refresh::kNone;
    }
    SaveActiveDefaults(hwnd);
    return Refresh::kValuesAndSettings;
}

bool MainWindow::Impl::LoadDefaultFromPrompt()
{
    std::wstring path;
    if (!ui::PromptOpenFile(hwnd_, ui::kRegFileFilter, &path))
    {
        return false;
    }
    std::wstring label = win32ui::FileBaseName(path);
    if (label.empty())
    {
        label = L"Custom";
    }
    if (!FinishSourceChange(sources_.AddDefaultFromFile(hwnd_, label, path)))
    {
        return false;
    }
    recent_default_paths_.Add(win32ui::TrimWhitespace(path));
    SaveSettings();
    return true;
}

frame::SourceLists::Refresh frame::SourceLists::ClearDefaults(HWND hwnd)
{
    default_load_session_.Cancel();
    StopSessions(default_parse_sessions_);
    active_defaults_.clear();
    SaveActiveDefaults(hwnd);
    return Refresh::kValuesAndSettings;
}

std::vector<frame::SourceLists::DefaultValueChoice> frame::SourceLists::CollectDefaultChoices(
    const RegistryNode* node,
    const std::wstring& value_name,
    size_t limit,
    bool for_menu
) const
{
    std::vector<DefaultValueChoice> choices;
    const std::wstring key_lower = trace::LookupPathLower(SourceLookupPath(*node), false);
    const std::wstring value_lower = win32ui::ToLower(value_name);
    std::vector<const ActiveDefault*> sources;
    std::unordered_map<std::wstring, size_t> counts;
    for (const auto& defaults : active_defaults_)
    {
        if (choices.size() == limit)
        {
            break;
        }
        if (!defaults.data || !defaults.selection)
        {
            continue;
        }
        if (!trace::IncludesKey(*defaults.selection, key_lower) ||
            !trace::IncludesValue(*defaults.selection, key_lower, value_lower))
        {
            continue;
        }
        std::shared_lock<std::shared_mutex> lock(*defaults.data->mutex);
        auto key = defaults.data->values_by_key.find(key_lower);
        if (key == defaults.data->values_by_key.end())
        {
            continue;
        }
        DefaultValueChoice choice;
        choice.label = defaults::ShortLabel(defaults.label, defaults.source_path);
        choice.source = defaults.data;
        auto value = key->second.values.find(value_lower);
        if (value != key->second.values.end())
        {
            choice.present = true;
            choice.type = value->second.type;
            // only a parser can change the bytes in an existing source
            choice.parsing = default_parse_sessions_.contains(win32ui::ToLower(defaults.source_path));
            if (!for_menu || choice.parsing)
            {
                choice.data = value->second.raw;
            }
        }
        sources.push_back(&defaults);
        ++counts[win32ui::ToLower(choice.label)];
        choices.push_back(std::move(choice));
    }
    for (size_t i = 0; i < choices.size(); ++i)
    {
        auto& label = choices[i].label;
        if (counts[win32ui::ToLower(label)] > 1)
        {
            const auto& source = sources[i]->source_path;
            const auto name = win32ui::FileBaseName(source);
            const bool repeated = std::ranges::any_of(sources, [&](const ActiveDefault* other) {
                return other != sources[i] && win32ui::EqualsInsensitive(win32ui::FileBaseName(other->source_path), name);
            });
            label += L" - " + (repeated ? source : name);
        }
    }
    return choices;
}

std::vector<frame::SourceLists::DefaultValueChoice> MainWindow::Impl::CollectDefaultChoices(
    const std::wstring& value_name,
    bool for_menu
) const
{
    const RegistryNode* node = browse_.current_node();
    if (!node)
    {
        return {};
    }
    auto choices = sources_.CollectDefaultChoices(node, value_name, cmd::kResetDefaultMax - cmd::kResetDefaultBase + 1, for_menu);
    if (!for_menu && !std::ranges::equal(reset_menu_.choices, choices, [](const frame::SourceLists::DefaultValueChoice& shown, const frame::SourceLists::DefaultValueChoice& current) {
            return shown.source.lock() == current.source.lock() && shown.label == current.label &&
                   shown.present == current.present && shown.type == current.type && (!shown.parsing || shown.data == current.data);
        }))
    {
        ui::ShowError(hwnd_, util::Tr(L"The defaults changed. Reopen the menu and choose again."));
        return {};
    }
    return choices;
}

}
