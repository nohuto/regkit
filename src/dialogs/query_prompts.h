// Copyright (C) 2026 nohuto
// SPDX-License-Identifier: AGPL-3.0-or-later

#pragma once

#include <windows.h>

#include <string>
#include <vector>

namespace regkit
{
struct RegistryNode;
struct RegistryRootEntry;
} // namespace regkit

namespace regkit::query_prompts
{

bool ShowDataTypes(HWND owner, std::vector<DWORD>* types);
bool ShowRegistryKey(HWND owner, std::wstring* selected_path);
bool ShowRegistryKey(HWND owner, RegistryNode* selected, const std::vector<RegistryRootEntry>& roots);

} // namespace regkit::query_prompts
