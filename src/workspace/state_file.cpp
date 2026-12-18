// Copyright (C) 2026 nohuto
// SPDX-License-Identifier: AGPL-3.0-or-later

#include "workspace/state_file.h"

#include "win32/file_text.h"

#include <mutex>
#include <set>

namespace regkit::workspace
{
namespace
{

std::mutex g_lock;
std::set<std::wstring> g_unread;

}

void NoteStateRead(const std::wstring& path, bool unread)
{
    const std::lock_guard guard(g_lock);
    if (unread)
    {
        g_unread.insert(path);
    }
    else
    {
        g_unread.erase(path);
    }
}

DWORD WriteStateFile(const std::wstring& path, std::wstring_view content)
{
    if (path.empty())
    {
        return ERROR_PATH_NOT_FOUND;
    }
    // a file over the read limit would not load again
    if (static_cast<uint64_t>(WideCharToMultiByte(CP_UTF8, 0, content.data(), static_cast<int>(content.size()), nullptr, 0, nullptr, nullptr)) > util::kMaxStateFileBytes)
    {
        return ERROR_FILE_TOO_LARGE;
    }
    {
        const std::lock_guard guard(g_lock);
        if (g_unread.contains(path) && GetFileAttributesW(path.c_str()) != INVALID_FILE_ATTRIBUTES)
        {
            return ERROR_FILE_CORRUPT;
        }
    }
    return win32ui::WriteTextFileAtomic(path.c_str(), content);
}

}
