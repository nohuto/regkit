// Copyright (C) 2026 nohuto
// SPDX-License-Identifier: AGPL-3.0-or-later

#include "workspace/state_file.h"

#include "win32/file_text.h"

#include <win32ui/system/file_io.h>
#include <win32ui/system/strings.h>

#include <mutex>
#include <set>

namespace regkit::workspace
{
namespace
{

std::mutex g_lock;
std::set<std::wstring> g_unread;

} // namespace

StateLock::StateLock(const std::wstring& folder, std::wstring_view name)
{
    const win32ui::UniqueHandle directory(CreateFileW(folder.c_str(), 0, FILE_SHARE_READ | FILE_SHARE_WRITE | FILE_SHARE_DELETE, nullptr, OPEN_EXISTING, FILE_FLAG_BACKUP_SEMANTICS, nullptr));
    BY_HANDLE_FILE_INFORMATION info = {};
    if (!directory || !GetFileInformationByHandle(directory.get(), &info) || (!info.nFileIndexHigh && !info.nFileIndexLow))
    {
        return;
    }
    const std::wstring id = L"Local\\RegKit." + std::wstring(name) + L"." + std::to_wstring(info.dwVolumeSerialNumber) + L"." + std::to_wstring(info.nFileIndexHigh) + L"." + std::to_wstring(info.nFileIndexLow);
    mutex_.reset(CreateMutexW(nullptr, FALSE, id.c_str()));
    const DWORD wait = mutex_ ? WaitForSingleObject(mutex_.get(), 10000) : WAIT_FAILED;
    if (wait != WAIT_OBJECT_0 && wait != WAIT_ABANDONED)
    {
        mutex_.reset();
    }
}

StateLock::~StateLock()
{
    if (mutex_)
    {
        ReleaseMutex(mutex_.get());
    }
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

namespace
{

DWORD StateWriteError(const std::wstring& path)
{
    if (path.empty())
    {
        return ERROR_PATH_NOT_FOUND;
    }
    const std::lock_guard guard(g_lock);
    if (!g_unread.contains(path))
    {
        return ERROR_SUCCESS;
    }
    if (GetFileAttributesW(path.c_str()) != INVALID_FILE_ATTRIBUTES)
    {
        return ERROR_FILE_CORRUPT;
    }
    const DWORD error = GetLastError();
    if (error != ERROR_FILE_NOT_FOUND && error != ERROR_PATH_NOT_FOUND)
    {
        return error;
    }
    g_unread.erase(path);
    return ERROR_SUCCESS;
}

} // namespace

DWORD WriteStateFile(const std::wstring& path, std::wstring_view content)
{
    const auto bytes = win32ui::WideToUtf8(content);
    if (!bytes)
    {
        return ERROR_NO_UNICODE_TRANSLATION;
    }
    if (bytes->size() > util::kMaxStateFileBytes)
    {
        return ERROR_FILE_TOO_LARGE;
    }
    const DWORD error = StateWriteError(path);
    return error == ERROR_SUCCESS ? win32ui::WriteFileAtomic(path.c_str(), *bytes) : error;
}

} // namespace regkit::workspace
