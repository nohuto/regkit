// Copyright (C) 2026 nohuto
// SPDX-License-Identifier: AGPL-3.0-or-later

#include "frame/sources/source_worker.h"
#include "frame/window_detail.h"
#include "frame/window_impl.h"
#include "records/escaped_fields.h"
#include "trace/trace_paths.h"
#include "win32/text_transform.h"

#include <win32ui/system/strings.h>

namespace regkit
{
using namespace window_detail;

namespace
{

void SaveSourceList(HWND hwnd, const std::wstring& path, std::wstring_view content)
{
    const auto bytes = win32ui::WideToUtf8(content);
    DWORD error = ERROR_NO_UNICODE_TRANSLATION;
    if (bytes)
    {
        error = bytes->size() > util::kMaxStateFileBytes ? ERROR_FILE_TOO_LARGE : win32ui::WriteFileAtomic(path.c_str(), *bytes);
    }
    ui::ReportSaveFailure(hwnd, path, error);
}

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
        const bool bundled = !source.label.empty() && EqualsInsensitive(resolve_bundled(source.label), source.source_path);
        content.append(bundled ? source.label : source.source_path).push_back(L'\n');
    }
    return content;
}

bool RemoveSource(const std::wstring& target, auto& sessions, auto& sources)
{
    if (target.empty())
    {
        return false;
    }
    if (auto it = sessions.find(ToLower(target)); it != sessions.end())
    {
        it->second->work.CancelAndJoin();
        sessions.erase(it);
    }
    return std::erase_if(sources, [&](const auto& source) { return EqualsInsensitive(source.source_path, target); }) != 0;
}

}

bool window_detail::ReadDefaultSelections(const std::wstring& path, std::vector<std::wstring>* entries, DefaultSelections* selections, std::wstring* error)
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
                std::wstring entry = TrimWhitespace(raw);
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
            current = &(*selections)[ToLower(fields[1])];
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

void MainWindow::Impl::StartDefaultLoadWorker()
{
    if (default_load_session_.running())
    {
        return;
    }
    const std::wstring active_path = ActiveDefaultsPath();
    std::vector<std::wstring> entries;
    std::wstring error;
    DefaultSelections selections;
    if (!ReadDefaultSelections(active_path, &entries, &selections, &error) || entries.empty())
    {
        if (!error.empty())
        {
            ReportFileError(active_path, error);
        }
        return;
    }
    StartSourceWorker(default_load_session_, L"DefaultsLoadThread", hwnd_, frame::message_id::kDefaultLoadReady, [this, entries = std::move(entries), selections = std::move(selections)](const std::atomic_bool& cancel, auto publish) mutable {
        auto payload = std::make_unique<DefaultLoadPayload>();
        std::unordered_set<std::wstring> loaded;
        for (const auto& entry : entries)
        {
            if (cancel.load())
            {
                return;
            }
            std::wstring source;
            std::wstring use_label;
            if (!ResolveActiveSource(entry, [this](const std::wstring& label) { return ResolveBundledDefaultPath(label); }, L"Default", &source, &use_label))
            {
                continue;
            }
            std::wstring source_lower = ToLower(source);
            if (!loaded.insert(source_lower).second)
            {
                continue;
            }
            std::vector<defaults::Entry> parsed;
            if (!defaults::Load(source, trace::NormalizeKeyPathBasic, nullptr, &parsed, nullptr, &cancel))
            {
                continue;
            }
            auto default_data = std::make_shared<defaults::Data>();
            defaults::Merge(default_data.get(), parsed, trace::MapControlSetToCurrent);
            trace::Selection selection = {};
            selection.select_all = true;
            if (auto found = selections.find(source_lower); found != selections.end())
            {
                selection = std::move(found->second);
            }
            payload->defaults.push_back(
                {use_label, source, default_data, std::make_shared<trace::Selection>(std::move(selection))}
            );
        }

        publish(payload);
    });
}

void MainWindow::Impl::StopDefaultParseSessions()
{
    for (auto& entry : default_parse_sessions_)
    {
        if (!entry.second)
        {
            continue;
        }
        entry.second->work.CancelAndJoin();
    }
    default_parse_sessions_.clear();
}

void MainWindow::Impl::StopRegFileParseSessions()
{
    for (auto& entry : reg_file_parse_sessions_)
    {
        if (!entry.second)
        {
            continue;
        }
        entry.second->work.CancelAndJoin();
    }
    reg_file_parse_sessions_.clear();
}

std::wstring MainWindow::Impl::ActiveTracesPath() const
{
    std::wstring folder = util::GetAppDataFolder();
    if (folder.empty())
    {
        return L"";
    }
    return util::JoinPath(folder, L"active_traces.ini");
}

std::wstring MainWindow::Impl::ActiveDefaultsPath() const
{
    std::wstring folder = util::GetAppDataFolder();
    if (folder.empty())
    {
        return L"";
    }
    return util::JoinPath(folder, L"active_defaults.ini");
}

std::wstring MainWindow::Impl::TraceSettingsPath() const
{
    std::wstring folder = util::GetAppDataFolder();
    if (folder.empty())
    {
        return L"";
    }
    return util::JoinPath(folder, L"trace_settings.ini");
}

void MainWindow::Impl::LoadTraceSettings()
{
    trace_selection_cache_.clear();
    std::wstring path = TraceSettingsPath();
    if (path.empty())
    {
        return;
    }
    std::wstring content;
    std::wstring error;
    if (!util::ReadStateFile(path, &content, &error))
    {
        ReportFileError(path, error);
        return;
    }
    size_t line_number = 0;
    const auto unreadable = [&] {
        trace_selection_cache_.clear();
        ReportFileError(path, util::BadLineReason(line_number));
    };

    trace::Selection selection = {};
    selection.select_all = true;
    selection.recursive = true;
    std::wstring current_path;
    std::wstring current_label;
    bool has_entry = false;

    auto normalize_selection = [&]() {
        std::vector<std::wstring> cleaned;
        cleaned.reserve(selection.key_paths.size());
        std::unordered_set<std::wstring> seen;
        for (auto& path : selection.key_paths)
        {
            if (path.empty())
            {
                continue;
            }
            if (seen.insert(ToLower(path)).second)
            {
                cleaned.push_back(std::move(path));
            }
        }
        selection.key_paths.swap(cleaned);
        selection.Prepare();
    };

    auto flush_entry = [&]() {
        if (!has_entry)
        {
            return;
        }
        normalize_selection();
        std::wstring key = current_path;
        if (key.empty() && !current_label.empty())
        {
            std::wstring resolved = ResolveBundledTracePath(current_label);
            key = resolved.empty() ? current_label : resolved;
        }
        key = TrimWhitespace(key);
        if (!key.empty())
        {
            trace_selection_cache_[ToLower(key)] = std::move(selection);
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
                unreadable();
                return;
            }
            auto& values = selection.values_by_key[fields[0]];
            if (fields.size() == 2)
            {
                values.insert(fields[1]);
            }
            has_entry = true;
            continue;
        }
        const std::wstring line = TrimWhitespace(raw);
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
        std::wstring key = sep == std::wstring::npos ? std::wstring() : TrimWhitespace(line.substr(0, sep));
        if (key.empty())
        {
            unreadable();
            return;
        }
        std::wstring value = line.substr(sep + 1);
        has_entry = true;
        if (EqualsInsensitive(key, L"path"))
        {
            current_path = value;
        }
        else if (EqualsInsensitive(key, L"label"))
        {
            current_label = value;
        }
        else if (EqualsInsensitive(key, L"select_all"))
        {
            selection.select_all = util::ParseBool(value);
        }
        else if (EqualsInsensitive(key, L"recursive"))
        {
            selection.recursive = util::ParseBool(value);
        }
        else if (EqualsInsensitive(key, L"key"))
        {
            selection.key_paths.emplace_back(raw.substr(raw.find(L'=') + 1));
        }
        else
        {
            unreadable();
            return;
        }
    }
    flush_entry();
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
    SaveSourceList(hwnd_, path, content);
}

void MainWindow::Impl::SaveActiveTraces() const
{
    const std::wstring path = ActiveTracesPath();
    if (!path.empty())
    {
        SaveSourceList(hwnd_, path, SerializeActiveList(active_traces_, [this](const std::wstring& label) { return ResolveBundledTracePath(label); }));
    }
}

void MainWindow::Impl::SaveActiveDefaults() const
{
    const std::wstring path = ActiveDefaultsPath();
    if (path.empty())
    {
        return;
    }
    std::wstring content = SerializeActiveList(active_defaults_, [this](const std::wstring& label) { return ResolveBundledDefaultPath(label); });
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
    SaveSourceList(hwnd_, path, content);
}

bool MainWindow::Impl::HasActiveTraces() const
{
    return !active_traces_.empty();
}

bool MainWindow::Impl::RemoveTraceByPath(const std::wstring& path)
{
    const std::wstring target = TrimWhitespace(path);
    if (!RemoveSource(target, trace_parse_sessions_, active_traces_))
    {
        return false;
    }
    trace_selection_cache_.erase(ToLower(target));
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
        if (it->second && util::EqualsInsensitive(it->second->label, label))
        {
            it->second->work.CancelAndJoin();
            it = trace_parse_sessions_.erase(it);
            continue;
        }
        ++it;
    }
    const size_t removed = std::erase_if(active_traces_, [&](const ActiveTrace& trace) {
        return util::EqualsInsensitive(trace.label, label);
    });
    if (removed == 0)
    {
        return false;
    }
    trace_selection_cache_.clear();
    for (const auto& trace : active_traces_)
    {
        if (!trace.source_path.empty())
        {
            if (trace.selection)
            {
                trace_selection_cache_[ToLower(trace.source_path)] = *trace.selection;
            }
        }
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
    if (!RemoveSource(TrimWhitespace(path), default_parse_sessions_, active_defaults_))
    {
        return false;
    }
    SaveActiveDefaults();
    UpdateValueListForNode(browse_.current_node());
    SaveSettings();
    return true;
}

}
