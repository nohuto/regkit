// Copyright (C) 2026 nohuto
// SPDX-License-Identifier: AGPL-3.0-or-later

#include "frame/sources/source_lists.h"
#include "frame/sources/source_worker.h"
#include "frame/window_detail.h"
#include "frame/window_impl.h"
#include "trace/trace_paths.h"

namespace regkit
{
using namespace window_detail;

void MainWindow::Impl::StartTraceLoadWorker()
{
    if (trace_load_session_.running())
    {
        return;
    }
    LoadTraceSettings();
    const std::wstring active_path = ActiveTracesPath();
    std::vector<std::wstring> entries;
    std::wstring error;
    if (!ReadActiveEntries(active_path, &entries, &error))
    {
        if (!error.empty())
        {
            ReportFileError(active_path, error);
        }
        return;
    }
    auto payload = std::make_unique<TraceLoadPayload>();
    payload->selection_cache = trace_selection_cache_;
    auto task = [payload = std::move(payload), entries = std::move(entries)](const std::atomic_bool& cancel, auto publish) mutable {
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
            auto it = payload->selection_cache.find(source_lower);
            if (it != payload->selection_cache.end())
            {
                selection = it->second;
            }
            trace::NormalizeSelection(*trace_data, &selection);
            payload->selection_cache[source_lower] = selection;
            payload->traces.push_back(
                {label, source, trace_data, std::make_shared<trace::Selection>(std::move(selection))}
            );
        };
        LoadSources(entries, cancel, L"Trace", util::Tr(L"Trace file not found."), ResolveBundledTracePath, load, &payload->file_errors);
        publish(payload);
    };
    if (!StartSourceWorker(trace_load_session_, L"TraceLoadThread", hwnd_, frame::message_id::kTraceLoadReady, std::move(task)))
    {
        ReportFileError(active_path, util::Tr(L"The file couldn't be read."));
    }
}

void MainWindow::Impl::StopTraceParseSessions()
{
    StopSessions(trace_parse_sessions_);
}

}
