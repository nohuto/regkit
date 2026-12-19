// Copyright (C) 2026 nohuto
// SPDX-License-Identifier: AGPL-3.0-or-later

#include "frame/window_impl.h"

#include "frame/detail/file_detail.h"
#include "frame/sources/source_lists.h"
#include "frame/sources/source_worker.h"
#include "frame/window/message_ids.h"
#include "trace/trace_loader.h"
#include "trace/trace_paths.h"

#include <win32ui/system/strings.h>

namespace regkit
{
using namespace window_detail;

void MainWindow::Impl::StartTraceLoadWorker(const std::wstring* edit)
{
    if (!edit && trace_load_session_.running())
    {
        return;
    }
    std::unordered_map<std::wstring, trace::Selection> selections;
    if (!LoadTraceSettings(&selections) && edit)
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
            ReportFileError(active_path, error);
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
    if (!StartSourceWorker(trace_load_session_, L"TraceLoadThread", hwnd_, frame::message_id::kTraceLoadReady, std::move(task)))
    {
        ReportFileError(active_path, util::Tr(L"The file couldn't be read."));
    }
}

}
