// Copyright (C) 2026 nohuto
// SPDX-License-Identifier: AGPL-3.0-or-later

#include "workspace/dialog_state.h"

#include "records/escaped_fields.h"
#include "win32/file_text.h"
#include "win32/shell_paths.h"
#include "win32/text_transform.h"
#include "workspace/state_file.h"

namespace regkit::workspace
{
namespace
{

constexpr std::wstring_view kHeader = L"#regkit-dialog-state-2";

}

std::wstring DialogStatePath()
{
    const std::wstring folder = util::GetCacheFolder();
    return folder.empty() ? std::wstring() : util::JoinPath(folder, L"dialog_state.ini");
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
    // files without the header hold plain values
    const bool escaped = !lines.empty() && lines.front() == kHeader;
    for (size_t index = escaped ? 1 : 0; index < lines.size(); ++index)
    {
        const std::wstring_view line = lines[index];
        const size_t separator = line.find(L'=');
        if (separator == std::wstring_view::npos && !util::IsBlank(line))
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
            state.insert_or_assign(util::ToLower(util::TrimWhitespace(line.substr(0, separator))), escaped ? record_fields::Unescape(value) : std::wstring(value));
        }
    }
    NoteStateRead(path, false);
    return state;
}

DWORD SaveDialogState(const DialogState& state)
{
    std::wstring content(kHeader);
    content.push_back(L'\n');
    for (const auto& [key, value] : state)
    {
        content.append(key).append(L"=").append(record_fields::Escape(value)).append(L"\n");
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
    *value = util::ParseBool(text);
}

void DialogFields::Field(std::wstring_view key, uint64_t* value)
{
    std::wstring text = std::to_wstring(*value);
    Field(key, &text);
    record_fields::ParseUnsigned(text, UINT64_MAX, value);
}

}
