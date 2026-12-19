// Copyright (C) 2026 nohuto
// SPDX-License-Identifier: AGPL-3.0-or-later

#include "frame/window_impl.h"

#include "defaults/default_data.h"
#include "defaults/default_loader.h"
#include "frame/sources/source_lists.h"
#include "frame/sources/source_worker.h"
#include "frame/window/message_ids.h"
#include "records/escaped_fields.h"
#include "trace/trace_paths.h"
#include "win32/file_text.h"
#include "win32/shell_paths.h"
#include "workspace/state_file.h"

#include <win32ui/system/paths.h>
#include <win32ui/system/strings.h>

namespace regkit
{
using namespace window_detail;

namespace
{

template <typename Source, typename Resolve>
std::wstring SerializeActiveList(const std::vector<Source>& sources, const Resolve& resolve_bundled)
{
    std::wstring content;
    for (const auto& source : sources)
    {
        if (source.source_path.empty())
        {
            continue;
        }
        const bool bundled = !source.label.empty() && win32ui::EqualsInsensitive(win32ui::FullPath(resolve_bundled(source.label).c_str()), source.source_path);
        content.append(bundled ? source.label : source.source_path).push_back(L'\n');
    }
    return content;
}

bool RemoveSource(const std::wstring& path, auto& sessions, auto& sources)
{
    const std::wstring target = win32ui::FullPath(win32ui::TrimWhitespace(path).c_str());
    if (target.empty())
    {
        return false;
    }
    if (auto it = sessions.find(win32ui::ToLower(target)); it != sessions.end())
    {
        it->second->work.CancelAndJoin();
        sessions.erase(it);
    }
    return std::erase_if(sources, [&](const auto& source) { return win32ui::EqualsInsensitive(source.source_path, target); }) != 0;
}

using DefaultSelections = std::unordered_map<std::wstring, trace::Selection>;

bool ReadDefaultSelections(const std::wstring& path, std::vector<std::wstring>* entries, DefaultSelections* selections, std::wstring* error)
{
    std::wstring content;
    if (!util::ReadStateFile(path, &content, error))
    {
        return false;
    }
    trace::Selection* current = nullptr;
    size_t line = 0;
    for (const auto raw : win32ui::LineViews(content))
    {
        ++line;
        if (!raw.starts_with(L"#selection="))
        {
            if (entries)
            {
                std::wstring entry = win32ui::TrimWhitespace(raw);
                if (!entry.empty() && entry.front() != L'#')
                {
                    entries->push_back(std::move(entry));
                }
            }
            continue;
        }
        const auto fields = record_fields::DecodeRecord(raw.substr(11), 3);
        if (fields.size() == 3 && fields[0] == L"source" && !fields[1].empty())
        {
            current = &(*selections)[win32ui::ToLower(win32ui::FullPath(fields[1].c_str()))];
            current->recursive = fields[2] == L"1";
        }
        else if (current && fields.size() == 2 && fields[0] == L"key")
        {
            current->key_paths.push_back(fields[1]);
        }
        else if (current && fields.size() == 2 && fields[0] == L"exclude")
        {
            current->excluded_keys.insert(fields[1]);
        }
        else if (current && fields.size() >= 2 && fields[0] == L"pair")
        {
            auto& names = current->values_by_key[fields[1]];
            if (fields.size() == 3)
            {
                names.insert(fields[2]);
            }
        }
        else
        {
            *error = util::BadLineReason(line);
            return false;
        }
    }
    for (auto& pair : *selections)
    {
        pair.second.Prepare();
    }
    return true;
}

}

void MainWindow::Impl::StartDefaultLoadWorker(const std::wstring* edit)
{
    if (!edit && default_load_session_.running())
    {
        return;
    }
    const std::wstring active_path = ActiveDefaultsPath();
    std::vector<std::wstring> entries;
    std::wstring error;
    DefaultSelections selections;
    if (!ReadDefaultSelections(active_path, edit ? nullptr : &entries, &selections, &error) || (!edit && entries.empty()))
    {
        if (!error.empty())
        {
            ReportFileError(active_path, error);
        }
        return;
    }
    if (!bundled_defaults_loaded_)
    {
        RefreshBundledDefaultsCache();
    }
    auto payload = std::make_unique<SourceLoadPayload<ActiveDefault>>();
    if (edit)
    {
        entries = win32ui::SplitLines(*edit);
        payload->previous = active_defaults_;
    }
    auto task = [catalog = bundled_defaults_, payload = std::move(payload), entries = std::move(entries), selections = std::move(selections)](const std::atomic_bool& cancel, auto publish) mutable {
        auto resolve = [&](const std::wstring& label) {
            if (payload->previous && label.find_first_of(L"\\/:") != std::wstring::npos)
            {
                return std::wstring();
            }
            return ResolveBundledDefaultPath(label, catalog);
        };
        auto load = [&](const std::wstring& source, const std::wstring& label, const std::wstring& source_lower) {
            std::vector<defaults::Entry> parsed;
            std::wstring error;
            if (!defaults::Load(source, trace::NormalizeKeyPathBasic, &parsed, &error, &cancel))
            {
                if (payload->previous)
                {
                    payload->file_errors.emplace_back(source, std::move(error));
                }
                return;
            }
            auto default_data = std::make_shared<defaults::Data>();
            defaults::Merge(default_data.get(), parsed, trace::MapControlSetToCurrent);
            trace::Selection selection = {};
            selection.select_all = true;
            if (auto found = selections.find(source_lower); found != selections.end())
            {
                selection = std::move(found->second);
                if (payload->previous && selection.key_paths.empty() && selection.values_by_key.empty())
                {
                    selection.select_all = true;
                }
            }
            payload->sources.push_back(
                {label, source, default_data, std::make_shared<trace::Selection>(std::move(selection))}
            );
        };
        const wchar_t* missing = payload->previous ? util::Tr(L"Default file not found.") : nullptr;
        LoadSources(entries, cancel, L"Default", missing, resolve, load, payload->file_errors);
        publish(payload);
    };
    if (!StartSourceWorker(default_load_session_, L"DefaultsLoadThread", hwnd_, frame::message_id::kDefaultLoadReady, std::move(task)))
    {
        ReportFileError(active_path, util::Tr(L"The file couldn't be read."));
    }
}

std::wstring MainWindow::Impl::ActiveTracesPath()
{
    return util::GetAppDataFolder(L"active_traces.ini");
}

std::wstring MainWindow::Impl::ActiveDefaultsPath()
{
    return util::GetAppDataFolder(L"active_defaults.ini");
}

std::wstring MainWindow::Impl::TraceSettingsPath()
{
    return util::GetAppDataFolder(L"trace_settings.ini");
}

bool MainWindow::Impl::LoadTraceSettings(std::unordered_map<std::wstring, trace::Selection>* selections)
{
    std::wstring path = TraceSettingsPath();
    if (path.empty())
    {
        return true;
    }
    std::wstring content;
    std::wstring error;
    if (!util::ReadStateFile(path, &content, &error))
    {
        ReportFileError(path, error);
        return false;
    }
    size_t line_number = 0;
    const auto unreadable = [&] {
        selections->clear();
        ReportFileError(path, util::BadLineReason(line_number));
        return false;
    };

    trace::Selection selection = {};
    selection.select_all = true;
    selection.recursive = true;
    std::wstring current_path;
    std::wstring current_label;
    bool has_entry = false;

    auto flush_entry = [&]() {
        if (!has_entry)
        {
            return;
        }
        std::unordered_set<std::wstring> seen;
        std::erase_if(selection.key_paths, [&](const std::wstring& key) {
            return key.empty() || !seen.insert(win32ui::ToLower(key)).second;
        });
        selection.Prepare();
        std::wstring key = current_path;
        if (key.empty() && !current_label.empty())
        {
            std::wstring resolved = ResolveBundledTracePath(current_label);
            key = resolved.empty() ? current_label : resolved;
        }
        key = win32ui::TrimWhitespace(key);
        if (!key.empty())
        {
            (*selections)[win32ui::ToLower(win32ui::FullPath(key.c_str()))] = std::move(selection);
        }
        selection = {};
        selection.select_all = true;
        selection.recursive = true;
        current_path.clear();
        current_label.clear();
        has_entry = false;
    };

    for (const std::wstring_view raw : win32ui::LineViews(content))
    {
        ++line_number;
        if (raw.starts_with(L"exclude="))
        {
            selection.excluded_keys.insert(record_fields::Unescape(raw.substr(8)));
            has_entry = true;
            continue;
        }
        if (raw.starts_with(L"pair="))
        {
            const std::vector<std::wstring> fields = record_fields::DecodeRecord(raw.substr(5), 2);
            if (fields.empty() || fields[0].empty() || fields.size() > 2)
            {
                return unreadable();
            }
            auto& values = selection.values_by_key[fields[0]];
            if (fields.size() == 2)
            {
                values.insert(fields[1]);
            }
            has_entry = true;
            continue;
        }
        const std::wstring line = win32ui::TrimWhitespace(raw);
        if (line.empty())
        {
            flush_entry();
            continue;
        }
        if (line.front() == L'#')
        {
            continue;
        }
        if (line.front() == L'[')
        {
            flush_entry();
            continue;
        }
        size_t sep = line.find(L'=');
        std::wstring key = sep == std::wstring::npos ? std::wstring() : win32ui::TrimWhitespace(line.substr(0, sep));
        if (key.empty())
        {
            return unreadable();
        }
        std::wstring value = line.substr(sep + 1);
        has_entry = true;
        if (win32ui::EqualsInsensitive(key, L"path"))
        {
            current_path = value;
        }
        else if (win32ui::EqualsInsensitive(key, L"label"))
        {
            current_label = value;
        }
        else if (win32ui::EqualsInsensitive(key, L"select_all"))
        {
            selection.select_all = win32ui::ParseBool(value);
        }
        else if (win32ui::EqualsInsensitive(key, L"recursive"))
        {
            selection.recursive = win32ui::ParseBool(value);
        }
        else if (win32ui::EqualsInsensitive(key, L"key"))
        {
            selection.key_paths.emplace_back(raw.substr(raw.find(L'=') + 1));
        }
        else
        {
            return unreadable();
        }
    }
    flush_entry();
    return true;
}

void MainWindow::Impl::SaveTraceSettings() const
{
    std::wstring path = TraceSettingsPath();
    if (path.empty())
    {
        return;
    }
    std::wstring content;
    for (const auto& trace : active_traces_)
    {
        if (!trace.data || !trace.selection)
        {
            continue;
        }
        content.append(L"[trace]\n");
        if (!trace.source_path.empty())
        {
            content.append(L"path=");
            content.append(trace.source_path);
            content.push_back(L'\n');
        }
        content.append(L"select_all=");
        content.append(trace.selection->select_all ? L"1\n" : L"0\n");
        content.append(L"recursive=");
        content.append(trace.selection->recursive ? L"1\n" : L"0\n");
        for (const auto& key_path : trace.selection->key_paths)
        {
            if (key_path.empty())
            {
                continue;
            }
            content.append(L"key=");
            content.append(key_path);
            content.push_back(L'\n');
        }
        for (const auto& excluded : trace.selection->excluded_keys)
        {
            content.append(L"exclude=");
            record_fields::AppendRecord(&content, {excluded});
        }
        for (const auto& entry : trace.selection->values_by_key)
        {
            if (entry.first.empty())
            {
                continue;
            }
            if (entry.second.empty())
            {
                content.append(L"pair=");
                record_fields::AppendRecord(&content, {entry.first});
                continue;
            }
            for (const auto& value_name : entry.second)
            {
                content.append(L"pair=");
                record_fields::AppendRecord(&content, {entry.first, value_name});
            }
        }
        content.push_back(L'\n');
    }
    ui::ReportSaveFailure(hwnd_, path, workspace::WriteStateFile(path, content));
}

void MainWindow::Impl::SaveActiveTraces() const
{
    const std::wstring path = ActiveTracesPath();
    if (!path.empty())
    {
        const auto content = SerializeActiveList(active_traces_, ResolveBundledTracePath);
        ui::ReportSaveFailure(hwnd_, path, workspace::WriteStateFile(path, content));
    }
}

void MainWindow::Impl::SaveActiveDefaults() const
{
    const std::wstring path = ActiveDefaultsPath();
    if (path.empty())
    {
        return;
    }
    std::wstring content = SerializeActiveList(active_defaults_, [this](const std::wstring& label) { return ResolveBundledDefaultPath(label, bundled_defaults_); });
    auto append = [&](std::initializer_list<std::wstring_view> fields) {
        content.append(L"#selection=");
        record_fields::AppendRecord(&content, fields);
    };
    for (const auto& source : active_defaults_)
    {
        if (!source.selection || source.selection->select_all)
        {
            continue;
        }
        append({L"source", source.source_path, source.selection->recursive ? L"1" : L"0"});
        for (const auto& key : source.selection->key_paths)
        {
            append({L"key", key});
        }
        for (const auto& key : source.selection->excluded_keys)
        {
            append({L"exclude", key});
        }
        for (const auto& [key, values] : source.selection->values_by_key)
        {
            if (values.empty())
            {
                append({L"pair", key});
            }
            for (const auto& name : values)
            {
                append({L"pair", key, name});
            }
        }
    }
    ui::ReportSaveFailure(hwnd_, path, workspace::WriteStateFile(path, content));
}

bool MainWindow::Impl::HasActiveTraces() const
{
    return !active_traces_.empty();
}

bool MainWindow::Impl::RemoveTraceByPath(const std::wstring& path)
{
    if (!RemoveSource(path, trace_parse_sessions_, active_traces_))
    {
        return false;
    }
    SaveActiveTraces();
    SaveTraceSettings();
    RefreshTreeSelection();
    UpdateValueListForNode(browse_.current_node());
    SaveSettings();
    return true;
}

bool MainWindow::Impl::RemoveTraceByLabel(const std::wstring& label)
{
    if (label.empty())
    {
        return false;
    }
    for (auto it = trace_parse_sessions_.begin(); it != trace_parse_sessions_.end();)
    {
        if (it->second && win32ui::EqualsInsensitive(it->second->label, label))
        {
            it->second->work.CancelAndJoin();
            it = trace_parse_sessions_.erase(it);
            continue;
        }
        ++it;
    }
    const size_t removed = std::erase_if(active_traces_, [&](const ActiveTrace& trace) {
        return win32ui::EqualsInsensitive(trace.label, label);
    });
    if (removed == 0)
    {
        return false;
    }
    SaveActiveTraces();
    SaveTraceSettings();
    RefreshTreeSelection();
    UpdateValueListForNode(browse_.current_node());
    SaveSettings();
    return true;
}

bool MainWindow::Impl::RemoveDefaultByPath(const std::wstring& path)
{
    if (!RemoveSource(path, default_parse_sessions_, active_defaults_))
    {
        return false;
    }
    SaveActiveDefaults();
    UpdateValueListForNode(browse_.current_node());
    SaveSettings();
    return true;
}

}
