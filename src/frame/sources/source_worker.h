// Copyright (C) 2026 nohuto
// SPDX-License-Identifier: AGPL-3.0-or-later

#pragma once

#include <win32ui/system/worker.h>

#include <memory>
#include <utility>
#include <vector>

namespace regkit::window_detail
{

template <typename Task>
bool StartSourceWorker(win32ui::Session& work, const wchar_t* name, HWND hwnd, UINT message, Task task)
{
    std::vector<std::unique_ptr<win32ui::PostedPayload>> pending;
    std::unique_ptr<win32ui::PostedPayload> done;
    const DWORD caller = GetCurrentThreadId();
    const uint64_t generation = work.StartOrRun(name, [=, &pending, &done, task = std::make_shared<Task>(std::move(task))](uint64_t id, const std::atomic_bool& cancel) {
        auto publish = [&](auto& payload, bool terminal = true) {
            payload->generation = id;
            // defer inline delivery, the handler can destroy the session
            if (GetCurrentThreadId() == caller)
            {
                if (terminal)
                {
                    done = std::move(payload);
                }
                else
                {
                    pending.push_back(std::move(payload));
                }
                return;
            }
            while (!cancel.load() && IsWindow(hwnd) && !win32ui::PostPayload(hwnd, message, static_cast<WPARAM>(id), payload))
            {
                Sleep(50);
            }
        };
        (*task)(cancel, publish);
    });
    if (done && pending.empty() && win32ui::PostPayload(hwnd, message, static_cast<WPARAM>(generation), done))
    {
        return true;
    }
    for (auto& payload : pending)
    {
        if (!IsWindow(hwnd))
        {
            return true;
        }
        SendMessageW(hwnd, message, static_cast<WPARAM>(generation), reinterpret_cast<LPARAM>(payload.release()));
    }
    if (done && IsWindow(hwnd))
    {
        SendMessageW(hwnd, message, static_cast<WPARAM>(generation), reinterpret_cast<LPARAM>(done.release()));
    }
    return generation != 0;
}

void StopSessions(auto& sessions)
{
    for (auto& entry : sessions)
    {
        entry.second->work.CancelAndJoin();
    }
    sessions.clear();
}

} // namespace regkit::window_detail
