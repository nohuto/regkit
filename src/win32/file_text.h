// Copyright (C) 2026 nohuto
// SPDX-License-Identifier: AGPL-3.0-or-later

#pragma once

#include <cstddef>
#include <cstdint>
#include <string>

namespace regkit::util
{

inline constexpr uint64_t kMaxStateFileBytes = 4ull * 1024ull * 1024ull;
inline constexpr uint64_t kMaxCommentFileBytes = 16ull * 1024ull * 1024ull;
inline constexpr size_t kMaxCommentTextLength = 65536;
inline constexpr size_t kMaxCommentPathLength = 32767;
inline constexpr uint64_t kMaxHistoryFileBytes = 64ull * 1024ull * 1024ull;

bool ReadStateFile(const std::wstring& path, std::wstring* output, std::wstring* error = nullptr, uint64_t max_bytes = kMaxStateFileBytes);
std::wstring BadLineReason(size_t line);

} // namespace regkit::util
