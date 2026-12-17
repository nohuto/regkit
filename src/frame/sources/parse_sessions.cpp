// Copyright (C) 2026 nohuto
// SPDX-License-Identifier: AGPL-3.0-or-later

#include "frame/window_detail.h"
#include "frame/window_impl.h"
#include "trace/trace_paths.h"

namespace regkit
{
using namespace window_detail;

void MainWindow::Impl::MergeTraceEntries(TraceParseSession* session, const std::vector<KeyValueDialogEntry>& entries, std::unordered_set<std::wstring>* affected_keys)
{
    if (!session || !session->data || entries.empty())
    {
        return;
    }
    std::vector<trace::Entry> parsed;
    parsed.reserve(entries.size());
    for (const auto& entry : entries)
    {
        trace::Entry value;
        value.key_path = entry.key_path;
        value.display_path = entry.display_path;
        value.has_value = entry.has_value;
        value.value_name = entry.value_name;
        parsed.push_back(std::move(value));
    }
    trace::Merge(session->data.get(), parsed, affected_keys);
}

void MainWindow::Impl::MergeDefaultEntries(DefaultParseSession* session, const std::vector<KeyValueDialogEntry>& entries, std::unordered_set<std::wstring>* affected_keys)
{
    if (!session || !session->data || entries.empty())
    {
        return;
    }
    std::vector<defaults::Entry> parsed;
    parsed.reserve(entries.size());
    for (const auto& entry : entries)
    {
        defaults::Entry value;
        value.key_path = entry.key_path;
        value.has_value = entry.has_value;
        value.value_name = entry.value_name;
        value.type = entry.value_type;
        value.data = entry.value_data;
        value.raw = entry.value_raw;
        parsed.push_back(std::move(value));
    }
    defaults::Merge(
        session->data.get(),
        parsed,
        [](const std::wstring& path) { return trace::MapControlSetToCurrent(path); },
        affected_keys
    );
}

void MainWindow::Impl::StartTraceParseThread(TraceParseSession* session)
{
    if (!session || session->work.running())
    {
        return;
    }
    HWND hwnd = hwnd_;
    std::wstring source = session->source_path;
    std::wstring source_lower = session->source_lower;
    // runs here without a thread, its batches arrive like those of a thread
    session->work.StartOrRun(L"TraceParseThread", [this, session, hwnd, source, source_lower](uint64_t generation, std::atomic_bool& cancel) {
        constexpr size_t kBatchSize = 256;
        constexpr DWORD kBatchMs = 50;
        auto post_batch = [&](std::vector<KeyValueDialogEntry>* entries, bool done, const std::wstring& error) {
            auto payload = std::make_unique<ParseBatch>();
            payload->generation = generation;
            payload->source_lower = source_lower;
            if (entries)
            {
                MergeTraceEntries(session, *entries, &payload->affected_keys);
                payload->entries = std::move(*entries);
            }
            payload->done = done;
            payload->error = error;
            // only the receiver ends the session, run here it cannot wait for the queue it blocks
            while (!win32ui::PostPayload(hwnd, frame::message_id::kTraceParseBatch, static_cast<WPARAM>(generation), payload) && !cancel.load() &&
                   GetWindowThreadProcessId(hwnd, nullptr) != GetCurrentThreadId())
            {
                Sleep(50);
            }
        };

        std::vector<KeyValueDialogEntry> entries;
        entries.reserve(kBatchSize);
        uint64_t last_post = GetTickCount64();
        std::wstring parse_error;
        const bool parsed = trace::LoadEntries(
            source,
            trace::PathNormalizers(),
            [&](trace::Entry&& parsed_entry) {
                KeyValueDialogEntry entry;
                entry.key_path = std::move(parsed_entry.key_path);
                entry.display_path = std::move(parsed_entry.display_path);
                entry.has_value = true;
                entry.value_name = std::move(parsed_entry.value_name);
                entries.push_back(std::move(entry));
                const uint64_t now = GetTickCount64();
                if (entries.size() >= kBatchSize || now - last_post >= kBatchMs)
                {
                    post_batch(&entries, false, L"");
                    entries.clear();
                    last_post = now;
                }
                return !cancel.load();
            },
            &parse_error,
            &cancel
        );
        if (!parsed)
        {
            post_batch(nullptr, true, cancel.load() ? L"" : parse_error);
            return;
        }
        if (!entries.empty())
        {
            post_batch(&entries, false, L"");
            entries.clear();
        }
        trace::Sort(session->data.get());
        post_batch(nullptr, true, L"");
    });
}

void MainWindow::Impl::StartDefaultParseThread(DefaultParseSession* session)
{
    if (!session || session->work.running())
    {
        return;
    }
    HWND hwnd = hwnd_;
    std::wstring source = session->source_path;
    std::wstring source_lower = session->source_lower;
    // runs here without a thread, its batches arrive like those of a thread
    session->work.StartOrRun(L"DefaultParseThread", [this, session, hwnd, source, source_lower](uint64_t generation, std::atomic_bool& cancel) {
        constexpr size_t kBatchSize = 256;
        constexpr DWORD kBatchMs = 50;
        auto post_batch = [&](std::vector<KeyValueDialogEntry>* entries, bool done, const std::wstring& error) {
            auto payload = std::make_unique<ParseBatch>();
            payload->generation = generation;
            payload->source_lower = source_lower;
            if (entries)
            {
                MergeDefaultEntries(session, *entries, &payload->affected_keys);
                payload->entries = std::move(*entries);
            }
            payload->done = done;
            payload->error = error;
            // only the receiver ends the session, run here it cannot wait for the queue it blocks
            while (!win32ui::PostPayload(hwnd, frame::message_id::kDefaultParseBatch, static_cast<WPARAM>(generation), payload) && !cancel.load() &&
                   GetWindowThreadProcessId(hwnd, nullptr) != GetCurrentThreadId())
            {
                Sleep(50);
            }
        };

        std::vector<defaults::Entry> parsed_entries;
        std::wstring parse_error;
        if (!defaults::Load(
                source,
                [](const std::wstring& path) { return trace::NormalizeKeyPathBasic(path); },
                nullptr,
                &parsed_entries,
                &parse_error,
                &cancel
            ))
        {
            post_batch(nullptr, true, cancel.load() ? L"" : parse_error);
            return;
        }

        std::vector<KeyValueDialogEntry> entries;
        entries.reserve(kBatchSize);
        uint64_t last_post = GetTickCount64();
        auto flush_if_needed = [&] {
            const uint64_t now = GetTickCount64();
            if (entries.size() >= kBatchSize || now - last_post >= kBatchMs)
            {
                post_batch(&entries, false, L"");
                entries.clear();
                last_post = now;
            }
        };

        for (auto& parsed : parsed_entries)
        {
            if (cancel.load())
            {
                post_batch(nullptr, true, L"");
                return;
            }
            KeyValueDialogEntry entry;
            entry.key_path = std::move(parsed.key_path);
            entry.display_path = trace::NormalizeSelectionPath(parsed.source_path);
            if (entry.display_path.empty())
            {
                entry.display_path = entry.key_path;
            }
            entry.has_value = parsed.has_value;
            entry.value_name = std::move(parsed.value_name);
            entry.value_type = parsed.type;
            entry.value_data = std::move(parsed.data);
            entry.value_raw = std::move(parsed.raw);
            entries.push_back(std::move(entry));
            flush_if_needed();
        }

        if (!entries.empty())
        {
            post_batch(&entries, false, L"");
        }
        post_batch(nullptr, true, L"");
    });
}

}
