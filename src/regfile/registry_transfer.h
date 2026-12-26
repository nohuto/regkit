// Copyright (C) 2026 nohuto
// SPDX-License-Identifier: AGPL-3.0-or-later

#pragma once

#include "win32/registry_view.h"

#include <win32ui/handle_owner.h>

#include <windows.h>

#include <string>

namespace regkit
{

std::wstring ExportFileName(const std::wstring& name, const wchar_t* extension);
std::wstring DefaultExportPath(const std::wstring& key_path, const wchar_t* extension);
bool ImportRegFileFromPath(const std::wstring& path, std::wstring* error, REGSAM view = win32::kDefaultRegistryView, const std::wstring& current_user_sid = {});
bool IsMountedHive(HKEY root, const std::wstring& subkey);
LONG SaveKeyToHive(HKEY root, const std::wstring& subkey, REGSAM view, const std::wstring& path, bool overwrite);
LONG RestoreKeyFromHive(HKEY root, const std::wstring& subkey, REGSAM view, const std::wstring& path);
// hive copy in a temp file that goes away with its handle, restored by the kernel in one step
LONG SaveKeyCopy(HKEY root, const std::wstring& subkey, REGSAM view, win32ui::UniqueFile* file);
// native_name receives the kernel name of the key restored into, a recorded one must match it, a hive remounted at that name passes
LONG RestoreKeyCopy(HKEY root, const std::wstring& subkey, REGSAM view, HANDLE file, std::wstring* native_name);
std::wstring HiveTransferError(LONG status, const std::wstring& path);

} // namespace regkit
