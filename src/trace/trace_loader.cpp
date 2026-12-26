// Copyright (C) 2026 nohuto
// SPDX-License-Identifier: AGPL-3.0-or-later

#include "trace/trace_loader.h"

#include "trace/trace_data.h"
#include "win32/translation.h"

#include <win32ui/system/file_io.h>

#include <utility>

namespace regkit::trace
{

bool LoadEntries(const std::wstring& path, const Normalizers& normalizers, const EntryCallback& callback, std::wstring* error, const std::atomic_bool* cancel)
{
    constexpr uint64_t kMaxTraceFileBytes = 128ull * 1024 * 1024;
    if (cancel && cancel->load())
    {
        return false;
    }
    std::wstring content;
    const DWORD code = win32ui::ReadTextFile(path.c_str(), &content, kMaxTraceFileBytes, false);
    if (code != ERROR_SUCCESS || content.empty())
    {
        const bool unreadable = code != ERROR_SUCCESS && code != ERROR_INVALID_DATA;
        *error = unreadable ? util::Tr(L"Failed to read trace file.") : util::Tr(L"Trace file has no readable entries.");
        return false;
    }
    return ParseEntries(content, normalizers, callback, error, cancel);
}

bool Load(const std::wstring& path, const Normalizers& normalizers, Data* data, std::wstring* error, const std::atomic_bool* cancel)
{
    Data parsed;
    const bool ok = LoadEntries(
        path,
        normalizers,
        [&](Entry&& entry) {
            AddEntry(&parsed, entry);
            return !cancel || !cancel->load();
        },
        error,
        cancel
    );
    if (!ok)
    {
        return false;
    }
    Sort(&parsed);
    *data = std::move(parsed);
    return true;
}

} // namespace regkit::trace
