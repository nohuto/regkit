// Copyright (C) 2026 nohuto
// SPDX-License-Identifier: AGPL-3.0-or-later

#include "frame/sources/source_lists.h"
#include "frame/window_detail.h"
#include "frame/window_impl.h"
#include "trace/trace_paths.h"
#include "win32/translation.h"

namespace regkit
{
using namespace window_detail;

bool MainWindow::Impl::AddDefaultFromFile(const std::wstring& label, const std::wstring& path, bool interactive)
{
    if (path.empty())
    {
        return false;
    }
    std::wstring source = path;
    std::wstring use_label = label;
    if (!util::IsFile(source.c_str()))
    {
        std::wstring bundled = ResolveBundledDefaultPath(path);
        if (!bundled.empty() && util::IsFile(bundled.c_str()))
        {
            source = bundled;
            if (use_label.empty())
            {
                use_label = path;
            }
        }
        else
        {
            if (interactive)
            {
                ui::ShowError(hwnd_, util::Tr(L"Default file not found."));
            }
            return false;
        }
    }
    if (use_label.empty())
    {
        use_label = util::FileBaseName(source);
    }
    if (use_label.empty())
    {
        use_label = L"Default";
    }
    for (const auto& defaults : active_defaults_)
    {
        if (EqualsInsensitive(defaults.source_path, source))
        {
            return false;
        }
    }
    std::wstring source_lower = ToLower(source);
    if (default_parse_sessions_.find(source_lower) != default_parse_sessions_.end())
    {
        return false;
    }

    auto session = std::make_unique<DefaultParseSession>();
    session->source_path = source;
    session->source_lower = source_lower;
    session->data = std::make_shared<defaults::Data>();
    session->selection.select_all = true;
    session->show_errors = interactive;
    if (!interactive)
    {
        DefaultSelections selections;
        std::wstring error;
        const auto settings = ActiveDefaultsPath();
        if (!ReadDefaultSelections(settings, nullptr, &selections, &error))
        {
            ReportFileError(settings, error);
            return false;
        }
        if (const auto found = selections.find(source_lower); found != selections.end())
        {
            session->selection = std::move(found->second);
            if (session->selection.key_paths.empty() && session->selection.values_by_key.empty())
            {
                session->selection.select_all = true;
            }
        }
    }

    const wchar_t* title = interactive ? util::Tr(L"Default entries") : nullptr;
    if (!RegisterSource(hwnd_, use_label, title, std::move(session), default_parse_sessions_, active_defaults_, [this](DefaultParseSession* pending) { return StartDefaultParseThread(pending); }))
    {
        return false;
    }
    if (interactive)
    {
        SaveActiveDefaults();
        UpdateValueListForNode(browse_.current_node());
        SaveSettings();
    }
    return true;
}

bool MainWindow::Impl::LoadDefaultFromPrompt()
{
    std::wstring path;
    if (!ui::PromptOpenFile(hwnd_, ui::kRegFileFilter, &path))
    {
        return false;
    }
    std::wstring label = util::FileBaseName(path);
    if (label.empty())
    {
        label = L"Custom";
    }
    if (!AddDefaultFromFile(label, path, true))
    {
        return false;
    }
    AddRecentDefaultPath(path);
    SaveSettings();
    return true;
}

void MainWindow::Impl::ClearDefaults()
{
    default_load_session_.Cancel();
    StopDefaultParseSessions();
    active_defaults_.clear();
    SaveActiveDefaults();
    UpdateValueListForNode(browse_.current_node());
    SaveSettings();
}

void MainWindow::Impl::AddRecentTracePath(std::wstring_view path)
{
    recent_trace_paths_.Add(util::TrimWhitespace(path));
}

void MainWindow::Impl::AddRecentDefaultPath(std::wstring_view path)
{
    recent_default_paths_.Add(util::TrimWhitespace(path));
}

std::vector<MainWindow::Impl::DefaultValueChoice> MainWindow::Impl::CollectDefaultChoices(
    const std::wstring& value_name,
    bool for_menu
) const
{
    std::vector<DefaultValueChoice> choices;
    const RegistryNode* node = browse_.current_node();
    if (!node)
    {
        return choices;
    }
    std::wstring path = SourceLookupPath(*node);
    std::wstring default_path = trace::NormalizeKeyPathBasic(path);
    if (default_path.empty())
    {
        default_path = path;
    }
    const std::wstring key_lower = ToLower(default_path);
    const std::wstring value_lower = ToLower(value_name);
    std::vector<const ActiveDefault*> sources;
    std::unordered_map<std::wstring, size_t> counts;
    for (const auto& defaults : active_defaults_)
    {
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
            choice.parsing = default_parse_sessions_.contains(ToLower(defaults.source_path));
            if (!for_menu || choice.parsing)
            {
                choice.data = value->second.raw;
            }
        }
        sources.push_back(&defaults);
        ++counts[ToLower(choice.label)];
        choices.push_back(std::move(choice));
        if (choices.size() == cmd::kResetDefaultMax - cmd::kResetDefaultBase + 1)
        {
            break;
        }
    }
    for (size_t i = 0; i < choices.size(); ++i)
    {
        auto& label = choices[i].label;
        if (counts[ToLower(label)] > 1)
        {
            const auto& source = sources[i]->source_path;
            const auto name = util::FileBaseName(source);
            const bool repeated = std::ranges::any_of(sources, [&](const ActiveDefault* other) {
                return other != sources[i] && win32ui::EqualsInsensitive(util::FileBaseName(other->source_path), name);
            });
            label += L" - " + (repeated ? source : name);
        }
    }
    if (!for_menu && !std::ranges::equal(reset_menu_.choices, choices, [](const DefaultValueChoice& shown, const DefaultValueChoice& current) {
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
