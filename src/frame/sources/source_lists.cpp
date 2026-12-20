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
#include <type_traits>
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

using DefaultSelections = std::unordered_map<std::wstring, std::shared_ptr<trace::Selection>>;

bool ReadDefaultSelections(const std::wstring& content, std::vector<std::wstring>* entries, DefaultSelections* selections, std::wstring* error)
{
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
            auto& selection = (*selections)[win32ui::ToLower(win32ui::FullPath(fields[1].c_str()))];
            selection = std::make_shared<trace::Selection>();
            current = selection.get();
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
        pair.second->Prepare();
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

} // namespace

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
    std::wstring settings;
    const bool settings_read = LoadTraceSettings(&settings, &selections, report_error);
    if (!settings_read && edit)
    {
        trace_settings_unread_ = true;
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
    else
    {
        std::wstring content;
        trace_settings_unread_ = !settings_read;
        traces_unread_ = !util::ReadStateFile(active_path, &content, &error);
        if (traces_unread_)
        {
            report_error(active_path, error);
            return;
        }
        if (content.empty())
        {
            return;
        }
        entries = win32ui::SplitLines(content);
        std::erase_if(entries, [](const std::wstring& line) { return line.starts_with(L'#'); });
        content.push_back(L'\n');
        pending_traces_ = std::move(content);
        settings.push_back(L'\n');
        pending_trace_settings_ = std::move(settings);
    }
    auto task = [payload = std::move(payload), entries = std::move(entries), selections = std::move(selections), settings_read](const std::atomic_bool& cancel, auto publish) mutable {
        auto load = [&](const std::wstring& source, const std::wstring& label, const std::wstring& source_lower) {
            auto trace_data = std::make_shared<trace::Data>();
            std::wstring error;
            if (!trace::Load(source, trace::PathNormalizers(), trace_data.get(), &error, &cancel))
            {
                payload->file_errors.emplace_back(source, std::move(error));
                return;
            }
            trace::Selection selection = {};
            selection.select_all = settings_read;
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
    std::wstring content;
    DefaultSelections selections;
    if (!util::ReadStateFile(active_path, &content, &error) ||
        !ReadDefaultSelections(content, edit ? nullptr : &entries, &selections, &error))
    {
        defaults_unread_ = true;
        report_error(active_path, error);
        return;
    }
    if (!edit)
    {
        defaults_unread_ = false;
        if (entries.empty())
        {
            return;
        }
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
    else
    {
        pending_defaults_.clear();
        for (auto& entry : entries)
        {
            std::wstring source = entry;
            if (entry.find_first_of(L"\\/:") == std::wstring::npos && (entry.find(L'.') == std::wstring::npos || !win32ui::IsFile(entry.c_str())))
            {
                source = ResolveBundledDefaultPath(entry, bundled_defaults_);
            }
            source = win32ui::FullPath(source.c_str());
            ActivateSource(pending_defaults_, {entry, source, {}, selections[win32ui::ToLower(source)]});
            entry = std::move(source);
        }
    }
    auto task = [catalog = bundled_defaults_, payload = std::move(payload), entries = std::move(entries), selections = std::move(selections)](const std::atomic_bool& cancel, auto publish) mutable {
        auto resolve = [&](const std::wstring& label) { return ResolveBundledDefaultPath(label, catalog); };
        auto load = [&](const std::wstring& source, const std::wstring& label, const std::wstring& source_lower) {
            std::vector<defaults::Entry> parsed;
            std::wstring error;
            if (!defaults::Load(source, trace::NormalizeKeyPathBasic, &parsed, &error, &cancel))
            {
                payload->file_errors.emplace_back(source, std::move(error));
                return;
            }
            auto default_data = std::make_shared<defaults::Data>();
            defaults::Merge(default_data.get(), parsed, trace::MapControlSetToCurrent);
            auto selection = selections[source_lower];
            if (!selection)
            {
                selection = std::make_shared<trace::Selection>();
                selection->select_all = true;
            }
            else if (payload->previous && selection->key_paths.empty() && selection->values_by_key.empty())
            {
                selection->select_all = true;
            }
            payload->sources.push_back({label, source, default_data, std::move(selection)});
        };
        LoadSources(entries, cancel, L"Default", util::Tr(L"Default file not found."), resolve, load, payload->file_errors);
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
                if (message == frame::message_id::kDefaultLoadReady && !pending_defaults_.empty())
                {
                    StartDefaultLoadWorker(hwnd, nullptr, report_error);
                }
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
        else if (message == frame::message_id::kDefaultLoadReady)
        {
            std::erase_if(loaded->sources, [&](const auto& source) {
                return std::ranges::none_of(pending_defaults_, [&](const auto& pending) {
                    return win32ui::EqualsInsensitive(pending.source_path, source.source_path);
                });
            });
        }
        for (auto& added : active)
        {
            ActivateSource(loaded->sources, std::move(added));
        }
        const bool save = loaded->previous || !active.empty();
        active = std::move(loaded->sources);
        if (message == frame::message_id::kTraceLoadReady)
        {
            pending_traces_.clear();
            pending_trace_settings_.clear();
            if (loaded->previous)
            {
                traces_unread_ = false;
                trace_settings_unread_ = false;
            }
            if (save)
            {
                SaveActiveTraces(hwnd);
                SaveTraceSettings(hwnd);
            }
            refresh_frame(loaded->previous ? Refresh::kTreeValuesAndSettings : Refresh::kTreeAndValues);
        }
        else
        {
            if (loaded->file_errors.empty())
            {
                pending_defaults_.clear();
            }
            if (loaded->previous)
            {
                defaults_unread_ = false;
            }
            if (save)
            {
                SaveActiveDefaults(hwnd);
            }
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
                batch->entries.push_back({std::move(entry.key_path), std::move(entry.display_path), true, std::move(entry.value_name)});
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

frame::SourceLists::Refresh frame::SourceLists::ApplyParseBatch(UINT message, LPARAM lparam, HWND hwnd, const browse::Pane& browse)
{
    auto owned = win32ui::TakePayload<ParseBatch>(lparam);
    if (!owned)
    {
        return Refresh::kNone;
    }
    auto apply = [&]<typename Active>(std::vector<Active>& sources, auto& sessions, uint64_t& last_refresh_tick) {
        constexpr bool kTrace = std::is_same_v<Active, ActiveTrace>;
        auto it = sessions.find(owned->source_lower);
        if (it == sessions.end())
        {
            return Refresh::kNone;
        }
        auto* session = it->second.get();
        if (!session || !session->work.IsCurrent(owned->generation))
        {
            return Refresh::kNone;
        }
        const auto* node = browse.current_node();
        const bool touches_current = node && owned->affected_keys.contains(trace::LookupPathLower(SourceLookupPath(*node), kTrace));
        if (session->dialog && IsWindow(session->dialog) && !owned->entries.empty())
        {
            TraceDialogPostEntries(session->dialog, std::move(owned->entries));
        }
        if (session->added_to_active && touches_current && browse.current_node())
        {
            uint64_t now = GetTickCount64();
            if (now - last_refresh_tick >= 100)
            {
                last_refresh_tick = now;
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
                std::erase_if(sources, [&](const Active& source) { return source.data == session->data; });
            }
            sessions.erase(it);
            ui::ShowError(IsWindow(dialog) ? dialog : hwnd, owned->error);
            if (IsWindow(dialog))
            {
                win32ui::EndDialogWindow(dialog, IDCANCEL);
            }
            if (active)
            {
                if constexpr (kTrace)
                {
                    SaveActiveTraces(hwnd);
                    SaveTraceSettings(hwnd);
                    return Refresh::kTreeValuesAndSettings;
                }
                else
                {
                    SaveActiveDefaults(hwnd);
                    return Refresh::kValuesAndSettings;
                }
            }
            return Refresh::kNone;
        }
        session->parsing_done = true;
        if (active)
        {
            if constexpr (kTrace)
            {
                const auto source = std::ranges::find(sources, session->data, &Active::data);
                if (source != sources.end())
                {
                    auto selection = std::make_shared<trace::Selection>(*source->selection);
                    trace::NormalizeSelection(*source->data, selection.get());
                    source->selection = std::move(selection);
                }
            }
            sessions.erase(it);
            if constexpr (kTrace)
            {
                return Refresh::kTreeAndValues;
            }
            return browse.current_node() ? Refresh::kValues : Refresh::kNone;
        }
        else if (IsWindow(dialog))
        {
            TraceDialogPostDone(dialog);
        }
        return Refresh::kNone;
    };
    if (message == frame::message_id::kTraceParseBatch)
    {
        return apply(active_traces_, trace_parse_sessions_, last_trace_refresh_tick_);
    }
    return apply(active_defaults_, default_parse_sessions_, last_default_refresh_tick_);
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

bool frame::SourceLists::LoadTraceSettings(std::wstring* content, std::unordered_map<std::wstring, trace::Selection>* selections, const ReportError& report_error)
{
    std::wstring path = TraceSettingsPath();
    if (path.empty())
    {
        return true;
    }
    std::wstring error;
    if (!util::ReadStateFile(path, content, &error))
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

    for (const std::wstring_view raw : win32ui::LineViews(*content))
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
    if (traces_unread_ || trace_settings_unread_)
    {
        return;
    }
    std::wstring path = TraceSettingsPath();
    if (path.empty())
    {
        return;
    }
    std::wstring content = pending_trace_settings_;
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
    if (!traces_unread_ && !path.empty())
    {
        const auto content = pending_traces_ + SerializeActiveList(active_traces_, ResolveBundledTracePath);
        ui::ReportSaveFailure(hwnd, path, workspace::WriteStateFile(path, content));
    }
}

std::vector<frame::SourceLists::ActiveDefault> frame::SourceLists::SavedDefaults() const
{
    auto sources = pending_defaults_;
    for (const auto& source : active_defaults_)
    {
        ActivateSource(sources, source);
    }
    return sources;
}

void frame::SourceLists::SaveActiveDefaults(HWND hwnd) const
{
    const std::wstring path = ActiveDefaultsPath();
    if (defaults_unread_ || path.empty())
    {
        return;
    }
    const auto sources = SavedDefaults();
    std::wstring content = SerializeActiveList(sources, [this](const std::wstring& label) { return ResolveBundledDefaultPath(label, bundled_defaults_); });
    auto append = [&](std::initializer_list<std::wstring_view> fields) {
        content.append(L"#selection=");
        record_fields::AppendRecord(&content, fields);
    };
    for (const auto& source : sources)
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
    RemoveSource(path, default_parse_sessions_, pending_defaults_);
    SaveActiveDefaults(hwnd);
    return Refresh::kValuesAndSettings;
}

} // namespace regkit
