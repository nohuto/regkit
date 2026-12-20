// Copyright (C) 2026 nohuto
// SPDX-License-Identifier: AGPL-3.0-or-later

#pragma once

#include <windows.h>

#include <string>
#include <vector>

namespace regkit::trace
{
struct Selection;
}

namespace regkit
{

struct KeyValueDialogEntry
{
    std::wstring key_path;
    std::wstring display_path;
    bool has_value = false;
    std::wstring value_name;
};

using TraceDialogReadyCallback = void (*)(HWND hwnd, void* context);

INT_PTR ShowTraceDialog(HWND owner, std::wstring title, trace::Selection* selection, TraceDialogReadyCallback on_ready, void* context);

void TraceDialogPostEntries(HWND dialog, std::vector<KeyValueDialogEntry> entries);
void TraceDialogPostDone(HWND dialog);

} // namespace regkit
