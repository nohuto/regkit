// Copyright (C) 2026 nohuto
// SPDX-License-Identifier: AGPL-3.0-or-later

#include "frame/sources/source_worker.h"
#include "frame/window_detail.h"
#include "frame/window_impl.h"
#include "trace/trace_paths.h"
#include "win32/translation.h"

namespace regkit
{
using namespace window_detail;

namespace
{

constexpr size_t kBatchSize = 256;
constexpr DWORD kBatchMs = 50;

template <typename Session, typename Parse>
void StartParse(HWND hwnd, Session* session, const wchar_t* name, UINT message, Parse parse)
{
    if (!session || session->work.running())
    {
        return;
    }
    StartSourceWorker(session->work, name, hwnd, message, [session, parse](const std::atomic_bool& cancel, auto publish) {
        auto done = std::make_unique<ParseBatch>();
        done->source_lower = session->source_lower;
        done->done = true;
        done->error = util::Tr(L"The file couldn't be read.");
        try
        {
            std::wstring error;
            auto send = [&](std::unique_ptr<ParseBatch> batch) {
                batch->source_lower = session->source_lower;
                publish(batch);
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
            // keep the prepared failure for the receiver that retires the partial model
        }
        publish(done);
    });
}

}

void MainWindow::Impl::StartTraceParseThread(TraceParseSession* session)
{
    StartParse(hwnd_, session, L"TraceParseThread", frame::message_id::kTraceParseBatch, [session](const std::atomic_bool& cancel, auto send, std::wstring* error) {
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

void MainWindow::Impl::StartDefaultParseThread(DefaultParseSession* session)
{
    if (session && !session->dialog && !session->show_errors)
    {
        DefaultSelections selections;
        std::wstring error;
        const auto path = ActiveDefaultsPath();
        if (!ReadDefaultSelections(path, nullptr, &selections, &error))
        {
            ReportFileError(path, error);
            StartParse(hwnd_, session, L"DefaultParseThread", frame::message_id::kDefaultParseBatch, [](const std::atomic_bool&, auto, std::wstring*) {
                return false;
            });
            return;
        }
        else if (const auto found = selections.find(session->source_lower); found != selections.end())
        {
            session->selection = std::move(found->second);
        }
    }
    StartParse(hwnd_, session, L"DefaultParseThread", frame::message_id::kDefaultParseBatch, [session](const std::atomic_bool& cancel, auto send, std::wstring* error) {
        std::vector<defaults::Entry> entries;
        if (!defaults::Load(session->source_path, trace::NormalizeKeyPathBasic, nullptr, &entries, error, &cancel))
        {
            return false;
        }
        std::span remaining(entries);
        while (!remaining.empty() && !cancel.load())
        {
            auto batch = std::make_unique<ParseBatch>();
            batch->entries.reserve(kBatchSize);
            const uint64_t start = GetTickCount64();
            for (auto& entry : remaining)
            {
                std::wstring display = trace::NormalizeSelectionPath(entry.source_path);
                if (display.empty())
                {
                    display = entry.key_path;
                }
                batch->entries.push_back({entry.key_path, std::move(display), entry.has_value, entry.value_name});
                if (batch->entries.size() >= kBatchSize || GetTickCount64() - start >= kBatchMs)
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

}
