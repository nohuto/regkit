// Copyright (C) 2026 nohuto
// SPDX-License-Identifier: AGPL-3.0-or-later

#pragma once

#include <windows.h>

#include <string>
#include <utility>
#include <vector>

namespace regkit::workspace
{

inline constexpr wchar_t kIncompleteSearchSuffix[] = L".incomplete.tsv";

struct PersistedTab
{
    enum class Kind
    {
        kRegistry,
        kSearch,
        kRegFile,
    };

    Kind kind = Kind::kRegistry;
    std::wstring label;
    std::wstring selected_path;
    std::vector<std::wstring> selected_values;
    bool selected_link = false;
    std::vector<std::wstring> expanded_paths;
    std::wstring search_cache_file;
    std::wstring compare_cache_file;
    std::wstring source_path;
    std::wstring remote_machine;
    int registry_mode = 0;
    int registry_view = 0;
    int value_top_index = 0;
    bool is_compare = false;
    bool incomplete = false;
    bool open_in_new_tab = false;
    int compare_filter = 0;
    std::vector<int> source_kinds;
    std::vector<std::wstring> source_names;
    std::vector<int> source_views;
};

struct TabState
{
    int active_index = 0;
    std::vector<PersistedTab> tabs;
    std::vector<std::pair<std::wstring, DWORD>> remote_services;
};

TabState ParseTabs(std::wstring_view content, std::wstring* error = nullptr);
std::wstring SerializeTabs(const TabState& state);
bool LoadTabs(const std::wstring& path, TabState* state, std::wstring* error);
bool SaveTabs(const std::wstring& path, const TabState& state);

} // namespace regkit::workspace
