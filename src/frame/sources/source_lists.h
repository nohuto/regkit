// Copyright (C) 2026 nohuto
// SPDX-License-Identifier: AGPL-3.0-or-later

#pragma once

#include "dialogs/trace_dialog.h"
#include "frame/detail/file_detail.h"
#include "win32/translation.h"

#include <win32ui/dialog/dialog_window.h>
#include <win32ui/system/strings.h>

#include <memory>
#include <unordered_map>
#include <unordered_set>
#include <vector>

namespace regkit::window_detail
{

using DefaultSelections = std::unordered_map<std::wstring, trace::Selection>;
bool ReadDefaultSelections(const std::wstring& path, std::vector<std::wstring>* entries, DefaultSelections* selections, std::wstring* error);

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
        if (!started && dialog)
        {
            win32ui::EndDialogWindow(dialog, IDABORT);
        }
    };
    INT_PTR result = IDOK;
    if (title)
    {
        TraceDialogOptions options;
        options.title = std::wstring(title) + L" - " + label;
        result = ShowTraceDialog(owner, options, &selection, [](HWND dialog, void* context) { (*static_cast<decltype(ready)*>(context))(dialog); }, &ready);
    }
    else
    {
        ready(nullptr);
    }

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
    if (title)
    {
        current.dialog = nullptr;
        current.selection = std::move(selection);
    }
    current.added_to_active = true;
    active.push_back({label, current.source_path, data, std::make_shared<trace::Selection>(current.selection)});
    if (current.parsing_done)
    {
        sessions.erase(it);
    }
    return true;
}

void LoadSources(const std::vector<std::wstring>& entries, const std::atomic_bool& cancel, const wchar_t* fallback, const wchar_t* missing, auto resolve, auto load, auto* errors)
{
    std::unordered_set<std::wstring> loaded;
    for (const auto& entry : entries)
    {
        if (cancel.load())
        {
            return;
        }
        std::wstring source;
        std::wstring label;
        try
        {
            if (!ResolveActiveSource(entry, resolve, fallback, &source, &label))
            {
                if (missing)
                {
                    errors->emplace_back(entry, missing);
                }
                continue;
            }
            const auto key = win32ui::ToLower(source);
            if (loaded.insert(key).second)
            {
                load(source, label, key);
            }
        }
        catch (...)
        {
            errors->emplace_back(entry, util::Tr(L"The file couldn't be read."));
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
