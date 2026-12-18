// Copyright (C) 2026 nohuto
// SPDX-License-Identifier: AGPL-3.0-or-later

#pragma once

#include "trace/trace_data.h"

#include <win32ui/system/worker.h>

#include <memory>
#include <vector>

namespace regkit::window_detail
{

using DefaultSelections = std::unordered_map<std::wstring, trace::Selection>;
bool ReadDefaultSelections(const std::wstring& path, std::vector<std::wstring>* entries, DefaultSelections* selections, std::wstring* error);

template <typename Task>
uint64_t StartSourceWorker(win32ui::Session& work, const wchar_t* name, HWND hwnd, UINT message, Task task)
{
    std::vector<std::unique_ptr<win32ui::PostedPayload>> pending;
    const DWORD caller = GetCurrentThreadId();
    const uint64_t generation = work.StartOrRun(name, [=, &pending, task = std::move(task)](uint64_t id, const std::atomic_bool& cancel) mutable {
        auto publish = [&](auto& payload) {
            payload->generation = id;
            // only the inline task can touch pending, its handler can destroy the session
            if (GetCurrentThreadId() == caller)
            {
                pending.push_back(std::move(payload));
                return;
            }
            while (!cancel.load() && IsWindow(hwnd) && !win32ui::PostPayload(hwnd, message, static_cast<WPARAM>(id), payload))
            {
                Sleep(50);
            }
        };
        task(cancel, publish);
    });
    for (auto& payload : pending)
    {
        if (pending.size() == 1 && win32ui::PostPayload(hwnd, message, static_cast<WPARAM>(generation), payload))
        {
            break;
        }
        if (IsWindow(hwnd))
        {
            SendMessageW(hwnd, message, static_cast<WPARAM>(generation), reinterpret_cast<LPARAM>(payload.release()));
        }
    }
    return generation;
}

}
