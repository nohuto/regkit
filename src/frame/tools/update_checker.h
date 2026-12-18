// Copyright (C) 2026 nohuto
// SPDX-License-Identifier: AGPL-3.0-or-later

#pragma once

#include <win32ui/handle_owner.h>
#include <win32ui/system/worker.h>

#include <windows.h>

#include <functional>
#include <string>

namespace regkit::frame
{

struct UpdateCheckPayload : win32ui::PostedPayload
{
    ~UpdateCheckPayload() override;

    uint64_t generation = 0;
    bool silent = false;
    bool failed = false;
    bool installed = false;
    bool setup_exited = false;
    DWORD exit_code = 0;
    std::wstring version;
    std::wstring download_url;
    std::wstring file_name;
    std::string sha256;
    win32ui::UniqueFile verified;
    std::wstring download_path;
    std::wstring error;
};

class UpdateChecker
{
  public:
    using StatusCallback = std::function<void(const std::wstring&)>;

    void Attach(HWND owner, StatusCallback status);
    void Check(bool silent);
    void Apply(UpdateCheckPayload* payload);
    void Cancel();

    bool SetupPending() const
    {
        return !setup_path_.empty();
    }
    bool SetupRunning() const
    {
        return setup_running_ || (unwatched_setup_ && WaitForSingleObject(unwatched_setup_.get(), 0) == WAIT_TIMEOUT);
    }
    bool StartSetup();
    void DropSetup();

  private:
    void Download(const UpdateCheckPayload& release);
    void SetStatus(const std::wstring& text) const;

    HWND owner_ = nullptr;
    StatusCallback status_;
    win32ui::Session session_;
    std::wstring setup_path_;
    win32ui::UniqueFile setup_file_;
    win32ui::UniqueHandle unwatched_setup_;
    bool setup_running_ = false;
    bool download_pending_ = false;
};

}
