// Copyright (C) 2026 nohuto
// SPDX-License-Identifier: AGPL-3.0-or-later

#include "trace/trace_loader.h"

#include "trace/trace_data.h"
#include "win32/translation.h"

#include <win32ui/system/file_io.h>

#include <string_view>
#include <utility>
#include <vector>

namespace regkit::trace
{

bool LoadEntries(const std::wstring& path, const Normalizers& normalizers, const EntryCallback& callback, std::wstring* error, const std::atomic_bool* cancel)
{
    constexpr uint64_t kMaxTraceFileBytes = 128ull * 1024 * 1024;
    if (cancel && cancel->load())
    {
        return false;
    }
    std::vector<BYTE> bytes;
    if (win32ui::ReadFileBytes(path.c_str(), &bytes, kMaxTraceFileBytes) != ERROR_SUCCESS || bytes.empty())
    {
        if (error)
        {
            *error = util::Tr(L"Failed to read trace file.");
        }
        return false;
    }
    const std::string_view buffer(reinterpret_cast<const char*>(bytes.data()), bytes.size());
    return ParseEntries(buffer, normalizers, callback, error, cancel);
}

bool Load(const std::wstring& path, const Normalizers& normalizers, Data* data, std::wstring* error, const std::atomic_bool* cancel)
{
    if (!data)
    {
        return false;
    }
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
