// Copyright (C) 2026 nohuto
// SPDX-License-Identifier: AGPL-3.0-or-later

#include "workspace/dialog_state.h"

#include "records/escaped_fields.h"
#include "win32/file_text.h"
#include "win32/shell_paths.h"
#include "workspace/state_file.h"

#include <win32ui/system/strings.h>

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
    for (const auto& [key, value] : state)
    {
        const auto previous = before.find(key);
        if (previous != before.end() && previous->second == value)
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

}
