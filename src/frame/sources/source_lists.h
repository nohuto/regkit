// Copyright (C) 2026 nohuto
// SPDX-License-Identifier: AGPL-3.0-or-later

#pragma once

#include "dialogs/trace_dialog.h"
#include "trace/trace_data.h"
#include "ui/feedback.h"
#include "win32/translation.h"

#include <win32ui/dialog/dialog_window.h>
#include <win32ui/system/paths.h>
#include <win32ui/system/strings.h>

#include <algorithm>
#include <atomic>
#include <memory>
#include <new>
#include <string>
#include <unordered_set>
#include <utility>
#include <vector>

namespace regkit::window_detail
{

template <typename Source>
void ActivateSource(std::vector<Source>& active, Source source)
{
    const auto it = std::ranges::find_if(active, [&](const Source& entry) {
        return win32ui::EqualsInsensitive(entry.source_path, source.source_path);
    });
    if (it == active.end())
    {
        active.push_back(std::move(source));
    }
    else
    {
        *it = std::move(source);
    }
}

template <typename Session>
bool RegisterSource(HWND owner, const std::wstring& label, const wchar_t* title, std::unique_ptr<Session> session, auto& sessions, auto& active, auto start)
{
    const auto key = session->source_lower;
    const auto data = session->data;
    sessions.emplace(key, std::move(session));

    trace::Selection selection;
    bool started = false;
    auto ready = [&](HWND dialog) {
        const auto it = sessions.find(key);
        if (it != sessions.end() && it->second->data == data)
        {
            it->second->dialog = dialog;
            try
            {
                started = start(it->second.get());
            }
            catch (const std::bad_alloc&)
            {
            }
        }
        if (!started)
        {
            win32ui::EndDialogWindow(dialog, IDABORT);
        }
    };
    TraceDialogOptions options;
    options.title = std::wstring(title) + L" - " + label;
    const INT_PTR result = ShowTraceDialog(owner, options, &selection, [](HWND dialog, void* context) { (*static_cast<decltype(ready)*>(context))(dialog); }, &ready);

    const auto it = sessions.find(key);
    if (it == sessions.end() || it->second->data != data)
    {
        return false;
    }
    Session& current = *it->second;
    if (result != IDOK || !started)
    {
        current.work.CancelAndJoin();
        sessions.erase(it);
        if (result == IDABORT)
        {
            ui::ShowError(owner, util::Tr(L"RegKit couldn't load the selection tree."));
        }
        else if (!started && result == IDOK)
        {
            ui::ShowError(owner, util::Tr(L"The file couldn't be read."));
        }
        return false;
    }
    current.dialog = nullptr;
    ActivateSource(active, {label, current.source_path, data, std::make_shared<trace::Selection>(std::move(selection))});
    current.added_to_active = true;
    if (current.parsing_done)
    {
        sessions.erase(it);
    }
    return true;
}

void LoadSources(
    const std::vector<std::wstring>& entries,
    const std::atomic_bool& cancel,
    const wchar_t* fallback,
    const wchar_t* missing,
    const auto& resolve,
    const auto& load,
    std::vector<std::pair<std::wstring, std::wstring>>& errors
)
{
    std::unordered_set<std::wstring> loaded;
    for (const auto& entry : entries)
    {
        if (cancel.load())
        {
            return;
        }
        try
        {
            const bool direct = win32ui::IsFile(entry.c_str());
            const std::wstring source = win32ui::FullPath(direct ? entry.c_str() : resolve(entry).c_str());
            if (!direct && (source.empty() || !win32ui::IsFile(source.c_str())))
            {
                if (missing)
                {
                    errors.emplace_back(entry, missing);
                }
                continue;
            }
            std::wstring label = direct || entry.empty() ? win32ui::FileBaseName(source) : entry;
            if (label.empty())
            {
                label = fallback;
            }
            const auto key = win32ui::ToLower(source);
            if (loaded.insert(key).second)
            {
                load(source, label, key);
            }
        }
        catch (...)
        {
            errors.emplace_back(entry, util::Tr(L"The file couldn't be read."));
        }
    }
}

void StopSessions(auto& sessions)
{
    for (auto& entry : sessions)
    {
        entry.second->work.CancelAndJoin();
    }
    sessions.clear();
}

}
