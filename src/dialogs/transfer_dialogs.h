// Copyright (C) 2026 nohuto
// SPDX-License-Identifier: AGPL-3.0-or-later

#pragma once

#include <windows.h>

#include <functional>
#include <string>
#include <vector>

namespace regkit
{

struct RegistryNode;

namespace win32
{
enum class OpenAfter;
}

bool ExportRegFile(HWND owner, const RegistryNode& node, bool allow_hive, std::wstring* error, std::wstring* saved_path, win32::OpenAfter* open_after);
bool ExportRegFileSelection(HWND owner, const RegistryNode& base, const std::vector<std::wstring>& value_names, const std::vector<std::wstring>& subkey_names, size_t* key_count, size_t* value_count, std::wstring* error, std::wstring* saved_path, win32::OpenAfter* open_after, const std::wstring& value_path, std::function<bool()> validate);
bool LoadHive(HWND owner, HKEY* root);
bool UnloadHive(HKEY root, const std::wstring& subkey, std::wstring* error);

} // namespace regkit
