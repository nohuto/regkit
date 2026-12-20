// Copyright (C) 2026 nohuto
// SPDX-License-Identifier: AGPL-3.0-or-later

#pragma once

#include <windows.h>

#include <memory>
#include <string>
#include <unordered_map>
#include <vector>

namespace regkit
{

struct RegistryNode;

struct OfflineHiveCandidate
{
    std::wstring path;
    std::wstring label;
};

bool IsHiveFile(const std::wstring& path);
std::wstring NormalizeHiveFilePath(const std::wstring& raw_path);
std::shared_ptr<const std::unordered_map<std::wstring, std::wstring>> ReadHiveList(HKEY hklm);
void CollectOfflineHivesInFolder(const std::wstring& folder, std::vector<OfflineHiveCandidate>* out);
std::wstring ResolveOfflineRootName(const std::wstring& path, bool is_dir, const RegistryNode* current_node);

} // namespace regkit
