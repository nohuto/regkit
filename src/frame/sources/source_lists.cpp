// Copyright (C) 2026 nohuto
// SPDX-License-Identifier: AGPL-3.0-or-later

#include "frame/sources/source_lists.h"

#include "defaults/default_data.h"
#include "defaults/default_loader.h"
#include "dialogs/trace_dialog.h"
#include "frame/commands/command_ids.h"
#include "frame/sources/source_detail.h"
#include "frame/sources/source_worker.h"
#include "frame/window/message_ids.h"
#include "frame/window_impl.h"
#include "records/escaped_fields.h"
#include "trace/trace_data.h"
#include "trace/trace_loader.h"
#include "trace/trace_paths.h"
#include "ui/feedback.h"
#include "win32/file_text.h"
#include "win32/shell_paths.h"
#include "win32/translation.h"
#include "workspace/state_file.h"

#include <win32ui/dialog/dialog_window.h>
#include <win32ui/system/paths.h>
#include <win32ui/system/strings.h>
#include <win32ui/system/worker.h>

#include <algorithm>
#include <atomic>
#include <cstdint>
#include <filesystem>
#include <memory>
#include <span>
#include <string>
#include <unordered_map>
#include <unordered_set>
#include <utility>
#include <vector>

namespace regkit
{
using namespace window_detail;

namespace
{

constexpr size_t kBatchSize = 256;
constexpr DWORD kBatchMs = 50;

struct ParseBatch : win32ui::PostedPayload
{
    uint64_t generation = 0;
    std::wstring source_lower;
    std::vector<KeyValueDialogEntry> entries;
    std::unordered_set<std::wstring> affected_keys;
    std::wstring error;
};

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

bool ReadActiveEntries(const std::wstring& path, std::vector<std::wstring>* entries, std::wstring* error)
{
    std::wstring content;
    if (!util::ReadStateFile(path, &content, error) || content.empty())
    {
        return false;
    }
    *entries = win32ui::SplitLines(content);
    std::erase_if(*entries, [](const std::wstring& line) { return line.starts_with(L'#'); });
    return true;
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

template <typename Session, typename Parse>
bool StartParse(HWND hwnd, Session* session, const wchar_t* name, UINT message, Parse parse)
{
    auto done = std::make_unique<ParseBatch>();
    done->source_lower = session->source_lower;
    done->error = util::Tr(L"The file couldn't be read.");
    return StartSourceWorker(session->work, name, hwnd, message, [session, parse, done = std::move(done)](const std::atomic_bool& cancel, auto publish) mutable {
        try
        {
            std::wstring error;
            auto send = [&](std::unique_ptr<ParseBatch> batch) {
                batch->source_lower = session->source_lower;
                publish(batch, false);
            };
            if (parse(cancel, send, &error))
            {
                done->error.clear();
            }
            else if (!error.empty())
            {
                done->error = std::move(error);
            }
        }
        catch (...)
        {
        }
        publish(done);
    });
}

}

void frame::SourceLists::RefreshBundledDefaultsCache()
{
    std::wstring module_dir = win32ui::ModuleDirectory();
    if (module_dir.empty())
    {
        return;
    }
    std::wstring assets = win32ui::JoinPath(module_dir, L"assets");
    std::wstring defaults_dir = win32ui::JoinPath(assets, L"defaults");
    std::error_code error;
    const auto options = std::filesystem::directory_options::skip_permission_denied;
    const std::filesystem::directory_iterator end;
    std::vector<BundledDefault> entries;
    for (std::filesystem::directory_iterator folder(defaults_dir, options, error); folder != end; folder.increment(error))
    {
        if (!folder->is_directory(error))
        {
            if (error)
            {
                return;
            }
            continue;
        }
        for (std::filesystem::directory_iterator file(folder->path(), options, error); file != end; file.increment(error))
        {
            if (file->is_regular_file(error) && win32ui::EqualsInsensitive(file->path().extension().c_str(), L".reg"))
            {
                entries.push_back({folder->path().filename().wstring(), file->path().stem().wstring(), file->path().wstring()});
            }
            if (error)
            {
                return;
            }
        }
        if (error)
        {
            return;
        }
    }
    if (error)
    {
        return;
    }

    std::sort(entries.begin(), entries.end(), [](const BundledDefault& left, const BundledDefault& right) {
        const int group = win32ui::CompareInsensitive(left.group, right.group);
        return group != 0 ? group < 0 : win32ui::CompareInsensitive(left.label, right.label) < 0;
    });
    constexpr size_t kLimit = cmd::kDefaultBundledMax - cmd::kDefaultBundledBase + 1;
    if (entries.size() > kLimit)
    {
        entries.resize(kLimit);
    }
    bundled_defaults_ = std::move(entries);
    bundled_defaults_loaded_ = true;
}

void MainWindow::Impl::StartTraceLoadWorker(const std::wstring* edit)
{
    sources_.StartTraceLoadWorker(hwnd_, edit, [this](const std::wstring& path, const std::wstring& reason) { ReportFileError(path, reason); });
}

void MainWindow::Impl::StartDefaultLoadWorker(const std::wstring* edit)
{
    sources_.StartDefaultLoadWorker(hwnd_, edit, [this](const std::wstring& path, const std::wstring& reason) { ReportFileError(path, reason); });
}

void frame::SourceLists::StartTraceLoadWorker(HWND hwnd, const std::wstring* edit, const ReportError& report_error)
{
    if (!edit && trace_load_session_.running())
    {
        return;
    }
    std::unordered_map<std::wstring, trace::Selection> selections;
    if (!LoadTraceSettings(&selections, report_error) && edit)
    {
        return;
    }
    const std::wstring active_path = ActiveTracesPath();
    auto payload = std::make_unique<SourceLoadPayload<ActiveTrace>>();
    std::vector<std::wstring> entries;
    std::wstring error;
    if (edit)
    {
        entries = win32ui::SplitLines(*edit);
        payload->previous = active_traces_;
    }
    else if (!ReadActiveEntries(active_path, &entries, &error))
    {
        if (!error.empty())
        {
            report_error(active_path, error);
        }
        return;
    }
    auto task = [payload = std::move(payload), entries = std::move(entries), selections = std::move(selections)](const std::atomic_bool& cancel, auto publish) mutable {
        auto load = [&](const std::wstring& source, const std::wstring& label, const std::wstring& source_lower) {
            auto trace_data = std::make_shared<trace::Data>();
            std::wstring error;
            if (!trace::Load(source, trace::PathNormalizers(), trace_data.get(), &error, &cancel))
            {
                payload->file_errors.emplace_back(source, std::move(error));
                return;
            }
            trace::Selection selection = {};
            selection.select_all = true;
            if (auto it = selections.find(source_lower); it != selections.end())
            {
                selection = std::move(it->second);
            }
            trace::NormalizeSelection(*trace_data, &selection);
            payload->sources.push_back(
                {label, source, trace_data, std::make_shared<trace::Selection>(std::move(selection))}
            );
        };
        LoadSources(entries, cancel, L"Trace", util::Tr(L"Trace file not found."), ResolveBundledTracePath, load, payload->file_errors);
        publish(payload);
    };
    if (!StartSourceWorker(trace_load_session_, L"TraceLoadThread", hwnd, frame::message_id::kTraceLoadReady, std::move(task)))
    {
        report_error(active_path, util::Tr(L"The file couldn't be read."));
    }
}

void frame::SourceLists::StartDefaultLoadWorker(HWND hwnd, const std::wstring* edit, const ReportError& report_error)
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
            report_error(active_path, error);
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
    if (!StartSourceWorker(default_load_session_, L"DefaultsLoadThread", hwnd, frame::message_id::kDefaultLoadReady, std::move(task)))
    {
        report_error(active_path, util::Tr(L"The file couldn't be read."));
    }
}

void frame::SourceLists::ApplyLoad(UINT message, LPARAM lparam, HWND hwnd, const ReportError& report_error, const RefreshFrame& refresh_frame)
{
    auto apply = [&]<typename Active>(std::vector<Active>& active, auto& sessions, win32ui::Session& worker) {
        auto loaded = win32ui::TakePayload<SourceLoadPayload<Active>>(lparam);
        if (!loaded || !worker.IsCurrent(loaded->generation))
        {
            return;
        }
        worker.Join();
        for (const auto& [path, reason] : loaded->file_errors)
        {
            report_error(path, reason);
        }
        if (loaded->previous)
        {
            if (!loaded->file_errors.empty())
            {
                return;
            }
            for (const auto& old : *loaded->previous)
            {
                if (!std::erase_if(active, [&](const auto& entry) { return entry.data == old.data; }))
                {
                    std::erase_if(loaded->sources, [&](const auto& entry) { return win32ui::EqualsInsensitive(entry.source_path, old.source_path); });
                    continue;
                }
                if (auto it = sessions.find(win32ui::ToLower(old.source_path)); it != sessions.end())
                {
                    it->second->work.CancelAndJoin();
                    sessions.erase(it);
                }
            }
        }
        for (auto& added : active)
        {
            ActivateSource(loaded->sources, std::move(added));
        }
        const bool save = loaded->previous || !active.empty();
        active = std::move(loaded->sources);
        if (save)
        {
            if (message == frame::message_id::kTraceLoadReady)
            {
                SaveActiveTraces(hwnd);
                if (loaded->previous)
                {
                    SaveTraceSettings(hwnd);
                }
            }
            else
            {
                SaveActiveDefaults(hwnd);
            }
        }
        if (message == frame::message_id::kTraceLoadReady)
        {
            refresh_frame(loaded->previous ? Refresh::kTreeValuesAndSettings : Refresh::kTreeAndValues);
        }
        else
        {
            refresh_frame(loaded->previous ? Refresh::kValuesAndSettings : Refresh::kValues);
        }
    };
    if (message == frame::message_id::kTraceLoadReady)
    {
        apply(active_traces_, trace_parse_sessions_, trace_load_session_);
    }
    else
    {
        apply(active_defaults_, default_parse_sessions_, default_load_session_);
    }
}

bool frame::SourceLists::StartTraceParseThread(HWND hwnd, TraceParseSession* session)
{
    return StartParse(hwnd, session, L"TraceParseThread", frame::message_id::kTraceParseBatch, [session](const std::atomic_bool& cancel, auto send, std::wstring* error) {
        std::vector<trace::Entry> entries;
        entries.reserve(kBatchSize);
        uint64_t last_post = GetTickCount64();
        auto flush = [&] {
            auto batch = std::make_unique<ParseBatch>();
            trace::Merge(session->data.get(), entries, &batch->affected_keys);
            batch->entries.reserve(entries.size());
            for (auto& entry : entries)
            {
                batch->entries.push_back({std::move(entry.key_path), std::move(entry.display_path), entry.has_value, std::move(entry.value_name)});
            }
            send(std::move(batch));
            entries.clear();
            last_post = GetTickCount64();
        };
        const bool parsed = trace::LoadEntries(
            session->source_path,
            trace::PathNormalizers(),
            [&](trace::Entry&& entry) {
                entries.push_back(std::move(entry));
                if (entries.size() >= kBatchSize || GetTickCount64() - last_post >= kBatchMs)
                {
                    flush();
                }
                return !cancel.load();
            },
            error,
            &cancel
        );
        if (!parsed)
        {
            return false;
        }
        if (!entries.empty())
        {
            flush();
        }
        trace::Sort(session->data.get());
        return true;
    });
}

bool frame::SourceLists::StartDefaultParseThread(HWND hwnd, DefaultParseSession* session)
{
    return StartParse(hwnd, session, L"DefaultParseThread", frame::message_id::kDefaultParseBatch, [session](const std::atomic_bool& cancel, auto send, std::wstring* error) {
        std::vector<defaults::Entry> entries;
        if (!defaults::Load(session->source_path, trace::NormalizeKeyPathBasic, &entries, error, &cancel))
        {
            return false;
        }
        std::span remaining(entries);
        while (!remaining.empty() && !cancel.load())
        {
            auto batch = std::make_unique<ParseBatch>();
            const auto chunk = remaining.first(std::min(kBatchSize, remaining.size()));
            batch->entries.reserve(chunk.size());
            const uint64_t start = GetTickCount64();
            for (const auto& entry : chunk)
            {
                std::wstring display = trace::NormalizeSelectionPath(entry.source_path);
                if (display.empty())
                {
                    display = entry.key_path;
                }
                batch->entries.push_back({entry.key_path, std::move(display), entry.has_value, entry.value_name});
                if (GetTickCount64() - start >= kBatchMs)
                {
                    break;
                }
            }
            const size_t count = batch->entries.size();
            defaults::Merge(session->data.get(), remaining.first(count), trace::MapControlSetToCurrent, &batch->affected_keys);
            send(std::move(batch));
            remaining = remaining.subspan(count);
        }
        return !cancel.load();
    });
}

frame::SourceLists::Refresh frame::SourceLists::ApplyTraceParseBatch(LPARAM lparam, HWND hwnd, const browse::Pane& browse)
{
    auto owned = win32ui::TakePayload<ParseBatch>(lparam);
    if (!owned)
    {
        return Refresh::kNone;
    }
    auto it = trace_parse_sessions_.find(owned->source_lower);
    if (it == trace_parse_sessions_.end())
    {
        return Refresh::kNone;
    }
    TraceParseSession* session = it->second.get();
    if (!session || !session->work.IsCurrent(owned->generation))
    {
        return Refresh::kNone;
    }
    const auto* node = browse.current_node();
    const bool touches_current = node && owned->affected_keys.contains(trace::LookupPathLower(SourceLookupPath(*node), true));
    if (session->dialog && IsWindow(session->dialog) && !owned->entries.empty())
    {
        TraceDialogPostEntries(session->dialog, std::move(owned->entries));
    }
    if (session->added_to_active && touches_current && browse.current_node())
    {
        uint64_t now = GetTickCount64();
        if (now - last_trace_refresh_tick_ >= 100)
        {
            last_trace_refresh_tick_ = now;
            return Refresh::kValues;
        }
    }
    if (!owned->affected_keys.empty())
    {
        return Refresh::kNone;
    }
    session->work.Join();
    const HWND dialog = session->dialog;
    const bool active = session->added_to_active;
    if (!owned->error.empty())
    {
        if (active)
        {
            std::erase_if(active_traces_, [&](const ActiveTrace& trace) { return trace.data == session->data; });
        }
        trace_parse_sessions_.erase(it);
        ui::ShowError(IsWindow(dialog) ? dialog : hwnd, owned->error);
        if (IsWindow(dialog))
        {
            win32ui::EndDialogWindow(dialog, IDCANCEL);
        }
        if (active)
        {
            SaveActiveTraces(hwnd);
            SaveTraceSettings(hwnd);
            return Refresh::kTreeValuesAndSettings;
        }
        return Refresh::kNone;
    }
    session->parsing_done = true;
    if (active)
    {
        const auto source = std::ranges::find(active_traces_, session->data, &ActiveTrace::data);
        if (source != active_traces_.end())
        {
            auto selection = std::make_shared<trace::Selection>(*source->selection);
            trace::NormalizeSelection(*source->data, selection.get());
            source->selection = std::move(selection);
        }
        trace_parse_sessions_.erase(it);
        if (browse.current_node())
        {
            return Refresh::kValues;
        }
    }
    else if (IsWindow(dialog))
    {
        TraceDialogPostDone(dialog);
    }
    return Refresh::kNone;
}

frame::SourceLists::Refresh frame::SourceLists::ApplyDefaultParseBatch(LPARAM lparam, HWND hwnd, const browse::Pane& browse)
{
    auto owned = win32ui::TakePayload<ParseBatch>(lparam);
    if (!owned)
    {
        return Refresh::kNone;
    }
    auto it = default_parse_sessions_.find(owned->source_lower);
    if (it == default_parse_sessions_.end())
    {
        return Refresh::kNone;
    }
    DefaultParseSession* session = it->second.get();
    if (!session || !session->work.IsCurrent(owned->generation))
    {
        return Refresh::kNone;
    }
    const auto* node = browse.current_node();
    const bool touches_current = node && owned->affected_keys.contains(trace::LookupPathLower(SourceLookupPath(*node), false));
    if (session->dialog && IsWindow(session->dialog) && !owned->entries.empty())
    {
        TraceDialogPostEntries(session->dialog, std::move(owned->entries));
    }
    if (session->added_to_active && touches_current && browse.current_node())
    {
        uint64_t now = GetTickCount64();
        if (now - last_default_refresh_tick_ >= 100)
        {
            last_default_refresh_tick_ = now;
            return Refresh::kValues;
        }
    }
    if (!owned->affected_keys.empty())
    {
        return Refresh::kNone;
    }
    session->work.Join();
    const HWND dialog = session->dialog;
    const bool active = session->added_to_active;
    if (!owned->error.empty())
    {
        if (active)
        {
            std::erase_if(active_defaults_, [&](const ActiveDefault& source) { return source.data == session->data; });
        }
        default_parse_sessions_.erase(it);
        ui::ShowError(IsWindow(dialog) ? dialog : hwnd, owned->error);
        if (IsWindow(dialog))
        {
            win32ui::EndDialogWindow(dialog, IDCANCEL);
        }
        if (active)
        {
            SaveActiveDefaults(hwnd);
            return Refresh::kValuesAndSettings;
        }
        return Refresh::kNone;
    }
    session->parsing_done = true;
    if (active)
    {
        default_parse_sessions_.erase(it);
        if (browse.current_node())
        {
            return Refresh::kValues;
        }
    }
    else if (IsWindow(dialog))
    {
        TraceDialogPostDone(dialog);
    }
    return Refresh::kNone;
}

void frame::SourceLists::StopParsing()
{
    StopSessions(trace_parse_sessions_);
    StopSessions(default_parse_sessions_);
}

void frame::SourceLists::StopLoading()
{
    trace_load_session_.CancelAndJoin();
    default_load_session_.CancelAndJoin();
}

std::wstring frame::SourceLists::ActiveTracesPath()
{
    return util::GetAppDataFolder(L"active_traces.ini");
}

std::wstring frame::SourceLists::ActiveDefaultsPath()
{
    return util::GetAppDataFolder(L"active_defaults.ini");
}

std::wstring frame::SourceLists::TraceSettingsPath()
{
    return util::GetAppDataFolder(L"trace_settings.ini");
}

bool frame::SourceLists::LoadTraceSettings(std::unordered_map<std::wstring, trace::Selection>* selections, const ReportError& report_error)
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
        report_error(path, error);
        return false;
    }
    size_t line_number = 0;
    const auto unreadable = [&] {
        selections->clear();
        report_error(path, util::BadLineReason(line_number));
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

void frame::SourceLists::SaveTraceSettings(HWND hwnd) const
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
    ui::ReportSaveFailure(hwnd, path, workspace::WriteStateFile(path, content));
}

void frame::SourceLists::SaveActiveTraces(HWND hwnd) const
{
    const std::wstring path = ActiveTracesPath();
    if (!path.empty())
    {
        const auto content = SerializeActiveList(active_traces_, ResolveBundledTracePath);
        ui::ReportSaveFailure(hwnd, path, workspace::WriteStateFile(path, content));
    }
}

void frame::SourceLists::SaveActiveDefaults(HWND hwnd) const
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
    ui::ReportSaveFailure(hwnd, path, workspace::WriteStateFile(path, content));
}

frame::SourceLists::Refresh frame::SourceLists::RemoveTraceByPath(HWND hwnd, const std::wstring& path)
{
    if (!RemoveSource(path, trace_parse_sessions_, active_traces_))
    {
        return Refresh::kNone;
    }
    SaveActiveTraces(hwnd);
    SaveTraceSettings(hwnd);
    return Refresh::kTreeValuesAndSettings;
}

frame::SourceLists::Refresh frame::SourceLists::RemoveTraceByLabel(HWND hwnd, const std::wstring& label)
{
    if (label.empty())
    {
        return Refresh::kNone;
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
        return Refresh::kNone;
    }
    SaveActiveTraces(hwnd);
    SaveTraceSettings(hwnd);
    return Refresh::kTreeValuesAndSettings;
}

frame::SourceLists::Refresh frame::SourceLists::RemoveDefaultByPath(HWND hwnd, const std::wstring& path)
{
    if (!RemoveSource(path, default_parse_sessions_, active_defaults_))
    {
        return Refresh::kNone;
    }
    SaveActiveDefaults(hwnd);
    return Refresh::kValuesAndSettings;
}

}
