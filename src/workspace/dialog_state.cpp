// Copyright (C) 2026 nohuto
// SPDX-License-Identifier: AGPL-3.0-or-later

#include "workspace/dialog_state.h"

#include "records/escaped_fields.h"
#include "win32/file_text.h"
#include "win32/shell_paths.h"
#include "workspace/state_file.h"

#include <win32ui/system/strings.h>

#include <utility>

namespace regkit::workspace
{
std::wstring DialogStatePath()
{
    return util::GetCacheFolder(L"dialog_state.ini");
}

DialogState LoadDialogState(std::wstring* error)
{
    DialogState state;
    std::wstring content;
    const std::wstring path = DialogStatePath();
    if (path.empty() || !util::ReadStateFile(path, &content, error))
    {
        NoteStateRead(path, !path.empty());
        return state;
    }
    const std::vector<std::wstring_view> lines = win32ui::LineViews(content);
    for (size_t index = 0; index < lines.size(); ++index)
    {
        const std::wstring_view line = lines[index];
        const size_t separator = line.find(L'=');
        if (separator == std::wstring_view::npos && !win32ui::IsBlank(line))
        {
            if (error)
            {
                *error = util::BadLineReason(index + 1);
            }
            NoteStateRead(path, true);
            return {};
        }
        if (separator != std::wstring_view::npos)
        {
            const std::wstring_view value = line.substr(separator + 1);
            state.insert_or_assign(win32ui::ToLower(win32ui::TrimWhitespace(line.substr(0, separator))), std::wstring(value));
        }
    }
    NoteStateRead(path, false);
    return state;
}

DWORD SaveDialogState(const DialogState& state, const DialogState& before)
{
    const StateLock lock(util::GetCacheFolder());
    if (!lock.owned())
    {
        return ERROR_LOCK_VIOLATION;
    }
    DialogState current = LoadDialogState();
    const auto changed = [&](std::wstring_view key) {
        const auto field = state.find(key);
        const auto previous = before.find(key);
        return field != state.end() && (previous == before.end() || previous->second != field->second);
    };
    const auto should_save = [&](std::wstring_view key) {
        // the display path alone cannot distinguish embedded nulls from literal null symbols
        for (const auto& [path, subkey] : {std::pair{L"find_start_key", L"find_start_subkey"}, std::pair{L"replace_start_key", L"replace_start_subkey"}})
        {
            if (key == path || key == subkey)
            {
                return changed(path) || changed(subkey);
            }
        }
        return changed(key);
    };
    for (const auto& [key, value] : state)
    {
        if (!should_save(key))
        {
            continue;
        }
        if (value.find_first_of(L"\r\n") == std::wstring::npos)
        {
            current[key] = value;
        }
        else
        {
            current.erase(key);
        }
    }
    std::wstring content;
    for (const auto& [key, value] : current)
    {
        content.append(key).append(L"=").append(value).push_back(L'\n');
    }
    return WriteStateFile(DialogStatePath(), content);
}

void DialogFields::Field(std::wstring_view key, std::wstring* value)
{
    if (write_)
    {
        state_->insert_or_assign(std::wstring(key), *value);
    }
    else if (const auto found = state_->find(key); found != state_->end())
    {
        *value = found->second;
    }
}

void DialogFields::Scope(std::wstring_view prefix, std::wstring* path, std::wstring* subkey)
{
    Field(std::wstring(prefix) + L"_start_key", path);
    std::wstring text = record_fields::Escape(*subkey);
    Field(std::wstring(prefix) + L"_start_subkey", &text);
    if (!write_)
    {
        *subkey = record_fields::Unescape(text);
    }
}

void DialogFields::Field(std::wstring_view key, bool* value)
{
    std::wstring text = *value ? L"1" : L"0";
    Field(key, &text);
    *value = win32ui::ParseBool(text);
}

void DialogFields::Field(std::wstring_view key, uint64_t* value)
{
    std::wstring text = std::to_wstring(*value);
    Field(key, &text);
    record_fields::ParseUnsigned(text, UINT64_MAX, value);
}

} // namespace regkit::workspace
