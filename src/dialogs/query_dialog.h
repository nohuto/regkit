// Copyright (C) 2026 nohuto
// SPDX-License-Identifier: AGPL-3.0-or-later

#pragma once

#include "search/search.h"

#include <windows.h>

#include <cstdint>
#include <string>
#include <vector>

namespace regkit::workspace
{
class DialogFields;
}

namespace regkit
{

enum class SearchScope
{
    kEntireRegistry,
    kCurrentKey,
};

enum class SearchResultMode
{
    kReuseTab,
    kNewTab,
};

struct SearchSources
{
    std::vector<RegistryRootEntry> roots;
    bool traces = false;
    bool defaults = false;
    bool registry_root = true;
    bool offline = false;
    bool reg_files = false;
    bool remote = false;
    bool extra_hives = false;
    bool anomalies = true;
};

struct SearchPreferences
{
    bool recursive = true;
    uint32_t anomalies = 0;
    bool registry_root = false;
    bool trace_values = true;
    bool default_data = false;
    bool offline_hives = false;
    bool reg_files = false;
    bool remote_registry = false;
};

struct SearchDialogResult
{
    SearchPreferences preferences;
    search::Criteria criteria;
    std::wstring start_key;
    RegistryNode start_node;
    std::vector<std::wstring> root_paths;
    bool search_standard_hives = true;
    bool search_registry_root = false;
    bool search_trace_values = true;
    bool search_default_data = false;
    bool search_offline_hives = false;
    bool search_reg_files = false;
    bool search_remote_registry = false;
    SearchScope scope = SearchScope::kEntireRegistry;
    SearchResultMode result_mode = SearchResultMode::kNewTab;
    bool open_in_new_tab = false;
    bool use_exclude = false;
};

bool ShowSearchDialog(HWND owner, SearchDialogResult* result, const SearchSources& available);
void SearchDialogFields(workspace::DialogFields& fields, SearchDialogResult* result);

} // namespace regkit
