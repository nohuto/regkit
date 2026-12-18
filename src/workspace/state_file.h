// Copyright (C) 2026 nohuto
// SPDX-License-Identifier: AGPL-3.0-or-later

#pragma once

#include <win32ui/handle_owner.h>

#include <windows.h>

#include <string>
#include <string_view>

namespace regkit::workspace
{

class StateLock
{
  public:
    explicit StateLock(const std::wstring& folder, std::wstring_view name = L"Cache");
    ~StateLock();
    StateLock(const StateLock&) = delete;
    StateLock& operator=(const StateLock&) = delete;
    bool owned() const noexcept
    {
        return mutex_.get() != nullptr;
    }

  private:
    win32ui::UniqueHandle mutex_;
};

void NoteStateRead(const std::wstring& path, bool unread);
DWORD StateWriteError(const std::wstring& path);
DWORD WriteStateFile(const std::wstring& path, std::wstring_view content);

}
