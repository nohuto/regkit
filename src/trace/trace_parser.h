// Copyright (C) 2026 nohuto
// SPDX-License-Identifier: AGPL-3.0-or-later

#pragma once

#include <atomic>
#include <functional>
#include <string>
#include <string_view>

namespace regkit::trace
{

struct Entry;

struct Normalizers
{
    std::function<std::wstring(const std::wstring&)> key;
    std::wstring (*display)(const std::wstring&) = nullptr;
};

using EntryCallback = std::function<bool(Entry&& entry)>;

bool ParseEntries(std::wstring_view content, const Normalizers& normalizers, const EntryCallback& callback, std::wstring* error, const std::atomic_bool* cancel = nullptr);

} // namespace regkit::trace
