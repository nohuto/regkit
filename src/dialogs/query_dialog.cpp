// Copyright (C) 2026 nohuto
// SPDX-License-Identifier: AGPL-3.0-or-later

#include "dialogs/query_dialog.h"

#include "dialogs/query_prompts.h"
#include "records/escaped_fields.h"
#include "registry/registry_path.h"
#include "registry/registry_store.h"
#include "resource.h"
#include "ui/autocomplete.h"
#include "ui/feedback.h"
#include "win32/file_text.h"
#include "win32/shell_paths.h"
#include "win32/translation.h"
#include "workspace/dialog_state.h"
#include "workspace/state_file.h"

#include <win32ui/dialog/autocomplete.h>
#include <win32ui/dialog/combo_box.h>
#include <win32ui/dialog/dialog_layout.h>
#include <win32ui/dialog/dialog_window.h>
#include <win32ui/dialog/text_prompt.h>
#include <win32ui/dialog/tooltip.h>
#include <win32ui/menu/popup_menu.h>
#include <win32ui/system/date_time.h>
#include <win32ui/system/strings.h>
#include <win32ui/theme/theme.h>
#include <win32ui/window.h>

#include <commctrl.h>
#include <windowsx.h>

#include <algorithm>
#include <iterator>
#include <optional>
#include <span>
#include <utility>
#include <vector>

namespace regkit
{

namespace
{

struct SearchDialogState
{
    HWND dialog = nullptr;
    SearchDialogResult* out = nullptr;
    SearchSources sources;
    std::vector<std::wstring> root_names;
    std::vector<bool> root_selected;
    std::vector<DWORD> data_types;
};

HWND Item(const SearchDialogState* state, int id)
{
    return GetDlgItem(state->dialog, id);
}

constexpr std::pair<int, uint32_t> kAnomalyBoxes[] = {
    {IDC_FIND_NUL_NAMES, search::kAnomalyNulName},
    {IDC_FIND_ODD_NAMES, search::kAnomalyOddName},
    {IDC_FIND_INTEGER_SIZE, search::kAnomalyIntegerSize},
    {IDC_FIND_STRING_END, search::kAnomalyStringEnd},
    {IDC_FIND_MULTI_STRING, search::kAnomalyMultiString},
    {IDC_FIND_UNKNOWN_TYPE, search::kAnomalyUnknownType},
    {IDC_FIND_BROKEN_LINKS, search::kAnomalyBrokenLink},
    {IDC_FIND_VIRTUAL_STORE, search::kAnomalyVirtualStore},
};

std::wstring SearchHistoryPath()
{
    return util::GetCacheFolder(L"search_history.txt");
}

std::vector<std::wstring> LoadSearchHistory(const std::wstring& path, std::wstring* error, std::wstring_view query = {})
{
    std::vector<std::wstring> history;
    if (!query.empty())
    {
        history.emplace_back(query);
    }
    std::wstring content;
    if (path.empty())
    {
        return history;
    }
    const bool loaded = util::ReadStateFile(path, &content, error);
    workspace::NoteStateRead(path, !loaded);
    if (!loaded)
    {
        return history;
    }
    for (const auto line : win32ui::LineViews(content))
    {
        if (!line.empty() && std::ranges::find(history, line) == history.end())
        {
            history.emplace_back(line);
            if (history.size() == 20)
            {
                break;
            }
        }
    }
    return history;
}

DWORD SaveSearchHistory(const std::wstring& path, std::wstring_view query)
{
    if (query.empty())
    {
        return ERROR_SUCCESS;
    }
    const workspace::StateLock lock(util::GetCacheFolder());
    if (!lock.owned())
    {
        return ERROR_LOCK_VIOLATION;
    }
    const auto history = LoadSearchHistory(path, nullptr, query);
    return workspace::WriteStateFile(path, win32ui::JoinLines(history, L"\n") + L"\n");
}

void UpdateScopeComboText(SearchDialogState* state)
{
    if (!state || !Item(state, IDC_FIND_SCOPE_ROOTS))
    {
        return;
    }
    size_t total = state->root_selected.size();
    size_t selected = 0;
    std::wstring first;
    for (size_t i = 0; i < state->root_selected.size(); ++i)
    {
        if (state->root_selected[i])
        {
            ++selected;
            if (first.empty() && i < state->root_names.size())
            {
                first = state->root_names[i];
            }
        }
    }
    std::wstring text;
    if (selected == 0)
    {
        text = util::Tr(L"No top level keys");
    }
    else if (selected == total)
    {
        text = util::Tr(L"All top level keys");
    }
    else if (selected == 1)
    {
        text = first;
    }
    else
    {
        text = util::Tr(L"Multiple keys");
    }
    win32ui::SetComboItems(Item(state, IDC_FIND_SCOPE_ROOTS), {text});
    win32ui::SetComboIndex(Item(state, IDC_FIND_SCOPE_ROOTS), 0);
}

void ShowRootSelectionMenu(HWND owner, SearchDialogState* state)
{
    if (!owner || !state || !Item(state, IDC_FIND_SCOPE_ROOTS))
    {
        return;
    }
    RECT rect = {};
    GetWindowRect(Item(state, IDC_FIND_SCOPE_ROOTS), &rect);
    HMENU menu = CreatePopupMenu();
    for (size_t i = 0; i < state->root_names.size(); ++i)
    {
        UINT flags = MF_STRING;
        if (i < state->root_selected.size() && state->root_selected[i])
        {
            flags |= MF_CHECKED;
        }
        AppendMenuW(menu, flags, static_cast<UINT>(1000 + i), state->root_names[i].c_str());
    }
    const int cmd = win32ui::TrackDropdownMenu(menu, rect, owner);
    DestroyMenu(menu);
    if (cmd >= 1000)
    {
        size_t index = static_cast<size_t>(cmd - 1000);
        if (index < state->root_selected.size())
        {
            state->root_selected[index] = !state->root_selected[index];
            UpdateScopeComboText(state);
        }
    }
}

bool ParseUint64(const std::wstring& text, uint64_t* out)
{
    const std::optional<uint64_t> value = win32ui::ParseUnsigned(text, 10, true);
    *out = value.value_or(0);
    return value.has_value();
}

bool GetDateTimeValue(HWND control, FILETIME* out)
{
    if (!control || !out)
    {
        return false;
    }
    SYSTEMTIME local = {};
    DWORD result = static_cast<DWORD>(SendMessageW(control, DTM_GETSYSTEMTIME, 0, reinterpret_cast<LPARAM>(&local)));
    return result == GDT_VALID && win32ui::LocalToFileTime(local, out);
}

void SetDateTimeValue(HWND control, const FILETIME& value)
{
    if (!control)
    {
        return;
    }
    SYSTEMTIME local = {};
    if (!win32ui::FileTimeToLocal(value, &local))
    {
        return;
    }
    SendMessageW(control, DTM_SETSYSTEMTIME, GDT_VALID, reinterpret_cast<LPARAM>(&local));
}

std::vector<std::wstring> SplitExcludePaths(const std::wstring& text, size_t* last_start = nullptr)
{
    std::vector<std::wstring> items;
    std::wstring current;
    bool quoted = false;
    bool kept = false;
    size_t start = 0;
    auto finish = [&] {
        if (!last_start && !kept)
        {
            current.erase(current.begin(), std::find_if(current.begin(), current.end(), [](wchar_t c) { return c != L' '; }));
            while (!current.empty() && current.back() == L' ')
            {
                current.pop_back();
            }
        }
        if (!last_start && !current.empty())
        {
            items.push_back(std::move(current));
        }
        current.clear();
        kept = false;
    };
    for (size_t i = 0; i < text.size(); ++i)
    {
        const wchar_t ch = text[i];
        if (quoted)
        {
            if (ch != L'"')
            {
                current.push_back(ch);
            }
            else if (i + 1 < text.size() && text[i + 1] == L'"')
            {
                current.push_back(L'"');
                ++i;
            }
            else
            {
                quoted = false;
            }
        }
        else if (ch == L'\r' || ch == L'\n' || ch == L';' || ch == L',')
        {
            finish();
            start = i + 1;
        }
        else if (ch == L'"' && !kept && std::all_of(current.begin(), current.end(), [](wchar_t c) { return c == L' '; }))
        {
            current.clear();
            quoted = kept = true;
        }
        else if (!kept || ch != L' ')
        {
            current.push_back(ch);
        }
    }
    if (last_start)
    {
        *last_start = std::min(text.find_first_not_of(L' ', start), text.size());
        items.push_back(kept ? std::move(current) : text.substr(*last_start));
    }
    else
    {
        finish();
    }
    return items;
}

std::wstring JoinExcludePaths(std::span<const std::wstring> items)
{
    std::wstring out;
    for (const auto& item : items)
    {
        if (item.empty())
        {
            continue;
        }
        if (!out.empty())
        {
            out.append(L", ");
        }
        if (item.find_first_of(L",;\"\r\n") == std::wstring::npos && !item.starts_with(L' ') && !item.ends_with(L' '))
        {
            out.append(item);
            continue;
        }
        out.push_back(L'"');
        for (const wchar_t ch : item)
        {
            if (ch == L'"')
            {
                out.push_back(L'"');
            }
            out.push_back(ch);
        }
        out.push_back(L'"');
    }
    return out;
}

bool IsChecked(HWND button)
{
    return Button_GetCheck(button) == BST_CHECKED;
}

void SetChecked(HWND button, bool checked)
{
    Button_SetCheck(button, checked ? BST_CHECKED : BST_UNCHECKED);
}

void UpdateDialogEnableState(SearchDialogState* state)
{
    if (!state)
    {
        return;
    }

    bool scope_top = IsChecked(Item(state, IDC_FIND_SCOPE_TOP));
    bool scope_key = IsChecked(Item(state, IDC_FIND_SCOPE_KEY));
    bool standard_roots = IsChecked(Item(state, IDC_FIND_ROOT_KEYS));
    bool enable_roots = scope_top;
    EnableWindow(Item(state, IDC_FIND_SCOPE_ROOTS), enable_roots && standard_roots);
    EnableWindow(Item(state, IDC_FIND_SCOPE_EDIT), scope_key);
    EnableWindow(Item(state, IDC_FIND_BROWSE), scope_key);
    EnableWindow(Item(state, IDC_FIND_RECURSIVE), scope_key);

    bool search_data = IsChecked(Item(state, IDC_FIND_DATA));
    EnableWindow(Item(state, IDC_FIND_DATA_TYPES), search_data);
    EnableWindow(Item(state, IDC_FIND_MIN_SIZE), search_data);
    EnableWindow(Item(state, IDC_FIND_MAX_SIZE), search_data);

    bool min_checked = IsChecked(Item(state, IDC_FIND_MIN_SIZE));
    bool max_checked = IsChecked(Item(state, IDC_FIND_MAX_SIZE));
    EnableWindow(Item(state, IDC_FIND_MIN_SIZE_EDIT), search_data && min_checked);
    EnableWindow(Item(state, IDC_FIND_MAX_SIZE_EDIT), search_data && max_checked);

    bool exclude_checked = IsChecked(Item(state, IDC_FIND_EXCLUDE));
    EnableWindow(Item(state, IDC_FIND_EXCLUDE_EDIT), exclude_checked);

    bool limit_checked = IsChecked(Item(state, IDC_FIND_LIMIT));
    EnableWindow(Item(state, IDC_FIND_LIMIT_EDIT), limit_checked);
    EnableWindow(Item(state, IDC_FIND_EXCLUDE_BUTTON), exclude_checked);

    EnableWindow(Item(state, IDC_FIND_TRACE), state->sources.traces);
    EnableWindow(Item(state, IDC_FIND_DEFAULTS), state->sources.defaults);
    EnableWindow(Item(state, IDC_FIND_REGISTRY), state->sources.registry_root);
    EnableWindow(Item(state, IDC_FIND_OFFLINE), state->sources.offline);
    EnableWindow(Item(state, IDC_FIND_REG_FILES), state->sources.reg_files);
    EnableWindow(Item(state, IDC_FIND_REMOTE), state->sources.remote);
}

void LoadInitialState(SearchDialogState* state)
{
    const SearchDialogResult& initial = *state->out;
    const auto& prefs = initial.preferences;
    const auto& criteria = initial.criteria;
    const std::wstring history_path = SearchHistoryPath();
    std::wstring error;
    const auto history = LoadSearchHistory(history_path, &error);
    if (!error.empty())
    {
        // find disables its owner after initialization
        ui::ShowError(GetWindow(state->dialog, GW_OWNER), util::TrDetail(L"RegKit couldn't read this file and didn't use it.", history_path + L"\n" + error));
    }
    win32ui::SetComboItems(Item(state, IDC_FIND_WHAT), history);
    if (!criteria.query.empty() || (state->sources.anomalies && prefs.anomalies))
    {
        SetWindowTextW(Item(state, IDC_FIND_WHAT), criteria.query.c_str());
    }
    else if (!history.empty())
    {
        SetWindowTextW(Item(state, IDC_FIND_WHAT), history.front().c_str());
    }

    auto roots = RegistryStore::DefaultRoots(state->sources.extra_hives);
    state->root_names.clear();
    state->root_selected.clear();
    state->root_names.reserve(roots.size());
    std::ranges::transform(roots, std::back_inserter(state->root_names), &RegistryRootEntry::path_name);
    state->root_selected.assign(state->root_names.size(), true);
    if (!initial.root_paths.empty())
    {
        state->root_selected.assign(state->root_names.size(), false);
        for (size_t i = 0; i < state->root_names.size(); ++i)
        {
            for (const auto& path : initial.root_paths)
            {
                if (win32ui::EqualsInsensitive(state->root_names[i], path))
                {
                    state->root_selected[i] = true;
                    break;
                }
            }
        }
    }
    UpdateScopeComboText(state);

    state->data_types = criteria.allowed_types;
    SetChecked(Item(state, IDC_FIND_KEYS), criteria.search_keys);
    SetChecked(Item(state, IDC_FIND_VALUES), criteria.search_values);
    SetChecked(Item(state, IDC_FIND_DATA), criteria.search_data);
    SetChecked(Item(state, IDC_FIND_COMMENTS), criteria.search_comments);
    SetChecked(Item(state, IDC_FIND_CASE), criteria.match_case);
    SetChecked(Item(state, IDC_FIND_WHOLE), criteria.match_whole);
    SetChecked(Item(state, IDC_FIND_REGEX), criteria.use_regex);
    SetChecked(Item(state, IDC_FIND_SKIP_LINKS), criteria.skip_links);
    for (const auto& [id, kind] : kAnomalyBoxes)
    {
        SetChecked(Item(state, id), state->sources.anomalies && (prefs.anomalies & kind) != 0);
    }
    SetChecked(Item(state, IDC_FIND_MIN_SIZE), criteria.use_min_size);
    SetChecked(Item(state, IDC_FIND_MAX_SIZE), criteria.use_max_size);
    if (criteria.use_min_size || criteria.min_size)
    {
        SetWindowTextW(Item(state, IDC_FIND_MIN_SIZE_EDIT), std::to_wstring(criteria.min_size).c_str());
    }
    if (criteria.use_max_size || criteria.max_size)
    {
        SetWindowTextW(Item(state, IDC_FIND_MAX_SIZE_EDIT), std::to_wstring(criteria.max_size).c_str());
    }
    if (criteria.use_modified_from)
    {
        SetDateTimeValue(Item(state, IDC_FIND_MODIFIED_FROM), criteria.modified_from);
    }
    if (criteria.use_modified_to)
    {
        SetDateTimeValue(Item(state, IDC_FIND_MODIFIED_TO), criteria.modified_to);
    }
    SetChecked(Item(state, IDC_FIND_ROOT_KEYS), initial.search_standard_hives);
    SetChecked(Item(state, IDC_FIND_REGISTRY), prefs.registry_root && state->sources.registry_root);
    SetChecked(Item(state, IDC_FIND_TRACE), prefs.trace_values && state->sources.traces);
    SetChecked(Item(state, IDC_FIND_DEFAULTS), prefs.default_data && state->sources.defaults);
    SetChecked(Item(state, IDC_FIND_OFFLINE), prefs.offline_hives && state->sources.offline);
    SetChecked(Item(state, IDC_FIND_REG_FILES), prefs.reg_files && state->sources.reg_files);
    SetChecked(Item(state, IDC_FIND_REMOTE), prefs.remote_registry && state->sources.remote);
    const bool scope_top = initial.scope == SearchScope::kEntireRegistry;
    SetChecked(Item(state, IDC_FIND_SCOPE_TOP), scope_top);
    SetChecked(Item(state, IDC_FIND_SCOPE_KEY), !scope_top);
    if (!initial.start_key.empty())
    {
        SetWindowTextW(Item(state, IDC_FIND_SCOPE_EDIT), initial.start_key.c_str());
    }
    const bool new_tab = initial.result_mode == SearchResultMode::kNewTab;
    SetChecked(Item(state, IDC_FIND_RESULT_REUSE), !new_tab);
    SetChecked(Item(state, IDC_FIND_RESULT_NEW), new_tab);
    SetChecked(Item(state, IDC_FIND_RESULT_TAB), initial.open_in_new_tab);
    SetChecked(Item(state, IDC_FIND_EXCLUDE), initial.use_exclude);
    SetWindowTextW(Item(state, IDC_FIND_EXCLUDE_EDIT), JoinExcludePaths(criteria.exclude_paths).c_str());
    const bool limited = criteria.max_results > 0;
    SetChecked(Item(state, IDC_FIND_LIMIT), limited);
    SetWindowTextW(Item(state, IDC_FIND_LIMIT_EDIT), std::to_wstring(limited ? criteria.max_results : 1000).c_str());
    SendMessageW(Item(state, IDC_FIND_LIMIT_EDIT), EM_SETSEL, 0, 0);
    EnableWindow(Item(state, IDC_FIND_LIMIT_EDIT), limited);
    SetChecked(Item(state, IDC_FIND_RECURSIVE), prefs.recursive);
}

bool ReadSearchResult(HWND hwnd, SearchDialogState* state, SearchDialogResult* out)
{
    std::wstring query_text = win32ui::WindowText(Item(state, IDC_FIND_WHAT));
    uint32_t anomalies = 0;
    for (const auto& [id, kind] : kAnomalyBoxes)
    {
        anomalies |= IsChecked(Item(state, id)) ? kind : 0u;
    }
    if (query_text.empty() && !anomalies)
    {
        ui::ShowWarning(hwnd, util::Tr(L"Enter a search term."));
        return false;
    }
    if (IsChecked(Item(state, IDC_FIND_REGEX)) && query_text.size() > search::regex::kMaxPatternLength)
    {
        ui::ShowWarning(hwnd, util::Tr(L"The regular expression is too long."));
        return false;
    }
    bool keys = IsChecked(Item(state, IDC_FIND_KEYS));
    bool values = IsChecked(Item(state, IDC_FIND_VALUES));
    bool data = IsChecked(Item(state, IDC_FIND_DATA));
    bool comments = IsChecked(Item(state, IDC_FIND_COMMENTS));
    bool default_data = state->sources.defaults && IsChecked(Item(state, IDC_FIND_DEFAULTS));
    bool standard_hives = IsChecked(Item(state, IDC_FIND_ROOT_KEYS));
    bool registry_root = state->sources.registry_root && IsChecked(Item(state, IDC_FIND_REGISTRY));
    bool trace_values = state->sources.traces && IsChecked(Item(state, IDC_FIND_TRACE));
    bool offline_hives = state->sources.offline && IsChecked(Item(state, IDC_FIND_OFFLINE));
    bool reg_files = state->sources.reg_files && IsChecked(Item(state, IDC_FIND_REG_FILES));
    bool remote_registry = state->sources.remote && IsChecked(Item(state, IDC_FIND_REMOTE));
    const bool registry = standard_hives || registry_root || offline_hives || reg_files || remote_registry;
    if (!registry && (!trace_values || anomalies))
    {
        ui::ShowWarning(hwnd, util::Tr(L"Select at least one search source."));
        return false;
    }
    if (!keys && !values && !(registry && (data || comments || (anomalies ? query_text.empty() : default_data))))
    {
        ui::ShowWarning(hwnd, util::Tr(L"Select at least one search option."));
        return false;
    }

    SearchDialogResult& result = *out;
    result.criteria.query = query_text;
    result.criteria.search_keys = keys;
    result.criteria.search_values = values;
    result.criteria.search_data = data;
    result.criteria.search_comments = comments;
    result.criteria.match_case = IsChecked(Item(state, IDC_FIND_CASE));
    result.criteria.match_whole = IsChecked(Item(state, IDC_FIND_WHOLE));
    result.criteria.use_regex = IsChecked(Item(state, IDC_FIND_REGEX));
    result.criteria.skip_links = IsChecked(Item(state, IDC_FIND_SKIP_LINKS));
    result.criteria.anomalies = anomalies;
    // retain unused data filters for next time, StartSearch applies them only with Search data
    result.criteria.allowed_types = state->data_types;
    result.criteria.use_min_size = IsChecked(Item(state, IDC_FIND_MIN_SIZE));
    result.criteria.use_max_size = IsChecked(Item(state, IDC_FIND_MAX_SIZE));
    if (!ParseUint64(win32ui::WindowText(Item(state, IDC_FIND_MIN_SIZE_EDIT)), &result.criteria.min_size) && data && result.criteria.use_min_size)
    {
        ui::ShowWarning(hwnd, util::Tr(L"Enter a valid minimum data size."));
        return false;
    }
    if (!ParseUint64(win32ui::WindowText(Item(state, IDC_FIND_MAX_SIZE_EDIT)), &result.criteria.max_size) && data && result.criteria.use_max_size)
    {
        ui::ShowWarning(hwnd, util::Tr(L"Enter a valid maximum data size."));
        return false;
    }
    FILETIME modified_from = {};
    FILETIME modified_to = {};
    bool has_modified_from = GetDateTimeValue(Item(state, IDC_FIND_MODIFIED_FROM), &modified_from);
    bool has_modified_to = GetDateTimeValue(Item(state, IDC_FIND_MODIFIED_TO), &modified_to);
    if (has_modified_from)
    {
        result.criteria.use_modified_from = true;
        result.criteria.modified_from = modified_from;
    }
    if (has_modified_to)
    {
        result.criteria.use_modified_to = true;
        result.criteria.modified_to = modified_to;
    }
    if (data && result.criteria.use_min_size && result.criteria.use_max_size &&
        result.criteria.min_size > result.criteria.max_size)
    {
        ui::ShowWarning(hwnd, util::Tr(L"Minimum data size can't exceed maximum data size."));
        return false;
    }
    if (has_modified_from && has_modified_to && CompareFileTime(&modified_from, &modified_to) > 0)
    {
        ui::ShowWarning(hwnd, util::Tr(L"Modified date range is invalid."));
        return false;
    }
    result.search_standard_hives = standard_hives;
    result.search_registry_root = registry_root;
    result.search_trace_values = trace_values;
    result.search_default_data = default_data;
    result.search_offline_hives = offline_hives;
    result.search_reg_files = reg_files;
    result.search_remote_registry = remote_registry;

    bool scope_top = IsChecked(Item(state, IDC_FIND_SCOPE_TOP));
    result.scope = scope_top ? SearchScope::kEntireRegistry : SearchScope::kCurrentKey;
    const auto& prior = state->out->preferences;
    auto& prefs = result.preferences;
    prefs.recursive = IsChecked(Item(state, IDC_FIND_RECURSIVE));
    prefs.anomalies = state->sources.anomalies ? anomalies : prior.anomalies;
    prefs.registry_root = state->sources.registry_root ? registry_root : prior.registry_root;
    prefs.trace_values = state->sources.traces ? trace_values : prior.trace_values;
    prefs.default_data = state->sources.defaults ? default_data : prior.default_data;
    prefs.offline_hives = state->sources.offline ? offline_hives : prior.offline_hives;
    prefs.reg_files = state->sources.reg_files ? reg_files : prior.reg_files;
    prefs.remote_registry = state->sources.remote ? remote_registry : prior.remote_registry;
    result.criteria.recursive = scope_top || prefs.recursive;
    result.result_mode = IsChecked(Item(state, IDC_FIND_RESULT_NEW)) ? SearchResultMode::kNewTab : SearchResultMode::kReuseTab;
    result.open_in_new_tab = IsChecked(Item(state, IDC_FIND_RESULT_TAB));
    if (IsChecked(Item(state, IDC_FIND_LIMIT)))
    {
        uint64_t limit = 0;
        if (!ParseUint64(win32ui::WindowText(Item(state, IDC_FIND_LIMIT_EDIT)), &limit) || limit == 0)
        {
            ui::ShowWarning(hwnd, util::Tr(L"Enter a valid result limit."));
            return false;
        }
        result.criteria.max_results = limit;
    }
    else
    {
        result.criteria.max_results = 0;
    }

    result.use_exclude = IsChecked(Item(state, IDC_FIND_EXCLUDE));
    result.criteria.exclude_paths = SplitExcludePaths(win32ui::WindowText(Item(state, IDC_FIND_EXCLUDE_EDIT)));

    result.start_key = win32ui::WindowText(Item(state, IDC_FIND_SCOPE_EDIT));
    if (scope_top && standard_hives)
    {
        for (size_t i = 0; i < state->root_selected.size(); ++i)
        {
            if (state->root_selected[i])
            {
                result.root_paths.push_back(state->root_names[i]);
            }
        }
        if (result.root_paths.empty())
        {
            ui::ShowWarning(hwnd, util::Tr(L"Select at least one top level key."));
            return false;
        }
        if (!state->sources.extra_hives)
        {
            const auto& saved = state->out->root_paths;
            for (const auto& root : RegistryStore::DefaultRoots(true))
            {
                if (std::ranges::find(state->root_names, root.path_name) == state->root_names.end() &&
                    std::ranges::any_of(saved, [&](const auto& path) { return win32ui::EqualsInsensitive(path, root.path_name); }))
                {
                    result.root_paths.push_back(root.path_name);
                }
            }
        }
    }
    else
    {
        result.root_paths = state->out->root_paths;
    }

    return true;
}

INT_PTR CALLBACK SearchDialogProc(HWND hwnd, UINT msg, WPARAM wparam, LPARAM lparam)
{
    auto* state = reinterpret_cast<SearchDialogState*>(GetWindowLongPtrW(hwnd, DWLP_USER));
    if (msg == WM_INITDIALOG)
    {
        state = reinterpret_cast<SearchDialogState*>(lparam);
        state->dialog = hwnd;
        const std::wstring time_format = win32ui::DateTimePattern();
        for (const int id : {IDC_FIND_MODIFIED_FROM, IDC_FIND_MODIFIED_TO})
        {
            SendDlgItemMessageW(hwnd, id, DTM_SETFORMAT, 0, reinterpret_cast<LPARAM>(time_format.c_str()));
            SendDlgItemMessageW(hwnd, id, DTM_SETSYSTEMTIME, GDT_NONE, 0);
        }
        win32ui::AttachAutoComplete(Item(state, IDC_FIND_SCOPE_EDIT), appearance::SuggestKeys);
        win32ui::AttachAutoComplete(Item(state, IDC_FIND_EXCLUDE_EDIT), [](const std::wstring& text) {
            size_t start = 0;
            const auto paths = SplitExcludePaths(text, &start);
            const std::wstring head = text.substr(0, start);
            std::vector<std::wstring> items = appearance::SuggestKeys(paths.back());
            for (auto& item : items)
            {
                item = head + JoinExcludePaths({&item, 1});
            }
            return items;
        });
        win32ui::ApplyThemeToWindow(win32ui::AddTooltip(
            hwnd,
            Item(state, IDC_FIND_REGEX),
            util::Tr(L"PCRE syntax: ^ $ anchors, character classes, greedy, lazy (*?) and possessive (*+) quantifiers,\n"
                     L"(?<name>...) groups, lookaround (?=...) (?<=...), backreferences \\1 and Unicode classes \\p{L}, \\w, "
                     L"\\X.\n"
                     L"Matching is unicode aware and ignores case unless 'Match case' is set.")
        ));
        SetDlgItemTextW(hwnd, IDC_FIND_LIMIT_EDIT, L"1000");
        LoadInitialState(state);
        SetWindowLongPtrW(hwnd, DWLP_USER, reinterpret_cast<LONG_PTR>(state));
        UpdateDialogEnableState(state);
        if (!state->sources.anomalies)
        {
            win32ui::CollapseSection(hwnd, IDC_FIND_NUL_NAMES);
        }
        SetFocus(Item(state, IDC_FIND_WHAT));
        SendDlgItemMessageW(hwnd, IDC_FIND_WHAT, CB_SETEDITSEL, 0, MAKELPARAM(0, -1));
        return FALSE;
    }
    if (!state)
    {
        return FALSE;
    }
    switch (msg)
    {
    case WM_COMMAND:
        {
            if (HIWORD(wparam) == CBN_DROPDOWN && LOWORD(wparam) == IDC_FIND_SCOPE_ROOTS)
            {
                ShowRootSelectionMenu(hwnd, state);
                SendMessageW(Item(state, IDC_FIND_SCOPE_ROOTS), CB_SHOWDROPDOWN, FALSE, 0);
                return TRUE;
            }
            if (HIWORD(wparam) == BN_CLICKED)
            {
                switch (LOWORD(wparam))
                {
                case IDC_FIND_SCOPE_TOP:
                case IDC_FIND_SCOPE_KEY:
                case IDC_FIND_DATA:
                case IDC_FIND_MIN_SIZE:
                case IDC_FIND_MAX_SIZE:
                case IDC_FIND_ROOT_KEYS:
                case IDC_FIND_REGISTRY:
                case IDC_FIND_TRACE:
                case IDC_FIND_OFFLINE:
                case IDC_FIND_REG_FILES:
                case IDC_FIND_REMOTE:
                case IDC_FIND_EXCLUDE:
                case IDC_FIND_LIMIT:
                    UpdateDialogEnableState(state);
                    break;
                default:
                    break;
                }
            }
            switch (LOWORD(wparam))
            {
            case IDC_FIND_SCOPE_EDIT:
                if (HIWORD(wparam) == EN_CHANGE)
                {
                    state->out->start_node = {};
                }
                break;
            case IDC_FIND_BROWSE:
                {
                    RegistryNode selected;
                    if (query_prompts::ShowRegistryKey(hwnd, &selected, state->sources.roots))
                    {
                        SetWindowTextW(Item(state, IDC_FIND_SCOPE_EDIT), registry_path::Build(selected).c_str());
                        state->out->start_node = std::move(selected);
                        SetChecked(Item(state, IDC_FIND_SCOPE_KEY), true);
                        SetChecked(Item(state, IDC_FIND_SCOPE_TOP), false);
                        UpdateDialogEnableState(state);
                    }
                    return TRUE;
                }
            case IDC_FIND_DATA_TYPES:
                query_prompts::ShowDataTypes(hwnd, &state->data_types);
                return TRUE;
            case IDC_FIND_EXCLUDE_BUTTON:
                {
                    std::wstring keys = win32ui::JoinLines(SplitExcludePaths(win32ui::WindowText(Item(state, IDC_FIND_EXCLUDE_EDIT))));
                    const win32ui::TextPrompt prompt = {
                        .title = util::Tr(L"Exclude Keys"),
                        .label = util::Tr(L"Each line should include one key."),
                        .multiline = true,
                        .browse = query_prompts::ShowRegistryKey,
                    };
                    if (win32ui::PromptText(hwnd, prompt, &keys) == 0)
                    {
                        const auto lines = win32ui::LineViews(keys);
                        const std::vector<std::wstring> paths(lines.begin(), lines.end());
                        SetWindowTextW(Item(state, IDC_FIND_EXCLUDE_EDIT), JoinExcludePaths(paths).c_str());
                    }
                    return TRUE;
                }
            case IDOK:
                {
                    SearchDialogResult result;
                    if (!ReadSearchResult(hwnd, state, &result))
                    {
                        return TRUE;
                    }
                    const std::wstring path = SearchHistoryPath();
                    ui::ReportSaveFailure(hwnd, path, SaveSearchHistory(path, result.criteria.query));

                    result.start_node = std::move(state->out->start_node);
                    *state->out = std::move(result);
                    win32ui::EndDialogWindow(hwnd, IDOK);
                    return TRUE;
                }
            case IDCANCEL:
                win32ui::EndDialogWindow(hwnd, IDCANCEL);
                return TRUE;
            default:
                break;
            }
            break;
        }
    default:
        break;
    }
    return FALSE;
}

}

bool ShowSearchDialog(HWND owner, SearchDialogResult* result, const SearchSources& available)
{
    SearchDialogState state;
    state.out = result;
    state.sources = available;
    return result && win32ui::RunProcDialog(owner, MAKEINTRESOURCEW(IDD_FIND), SearchDialogProc, reinterpret_cast<LPARAM>(&state)) == IDOK;
}

void SearchDialogFields(workspace::DialogFields& fields, SearchDialogResult* result)
{
    search::Criteria& criteria = result->criteria;
    auto& prefs = result->preferences;
    fields.Field(L"find_keys", &criteria.search_keys);
    fields.Field(L"find_values", &criteria.search_values);
    fields.Field(L"find_data", &criteria.search_data);
    fields.Field(L"find_comments", &criteria.search_comments);
    fields.Field(L"find_match_case", &criteria.match_case);
    fields.Field(L"find_match_whole", &criteria.match_whole);
    fields.Field(L"find_regex", &criteria.use_regex);
    fields.Field(L"find_recursive", &prefs.recursive);
    fields.Field(L"find_skip_links", &criteria.skip_links);
    fields.Field(L"find_use_min_size", &criteria.use_min_size);
    fields.Field(L"find_use_max_size", &criteria.use_max_size);
    fields.Field(L"find_use_modified_from", &criteria.use_modified_from);
    fields.Field(L"find_use_modified_to", &criteria.use_modified_to);
    fields.Field(L"find_root_keys", &result->search_standard_hives);
    fields.Field(L"find_registry", &prefs.registry_root);
    fields.Field(L"find_trace_values", &prefs.trace_values);
    fields.Field(L"find_default_data", &prefs.default_data);
    fields.Field(L"find_offline_hives", &prefs.offline_hives);
    fields.Field(L"find_reg_files", &prefs.reg_files);
    fields.Field(L"find_network", &prefs.remote_registry);
    fields.Field(L"find_result_in_new_tab", &result->open_in_new_tab);
    fields.Field(L"find_use_exclude", &result->use_exclude);
    fields.Field(L"find_min_size", &criteria.min_size);
    fields.Field(L"find_max_size", &criteria.max_size);
    fields.Field(L"find_max_results", &criteria.max_results);
    fields.Field(L"find_anomalies", &prefs.anomalies, UINT32_MAX);
    fields.Field(L"find_scope", &result->scope, SearchScope::kCurrentKey);
    fields.Field(L"find_result_mode", &result->result_mode, SearchResultMode::kNewTab);
    fields.Field(L"find_start_key", &result->start_key);
    std::wstring subkey = record_fields::Escape(result->start_node.subkey);
    fields.Field(L"find_start_subkey", &subkey);
    if (!result->start_node.root)
    {
        result->start_node.subkey = record_fields::Unescape(subkey);
    }
    for (const auto& [key, time] : {std::pair{L"find_modified_from", &criteria.modified_from}, std::pair{L"find_modified_to", &criteria.modified_to}})
    {
        uint64_t ticks = win32ui::FileTimeTicks(*time);
        fields.Field(key, &ticks);
        *time = win32ui::FileTimeFromTicks(ticks);
    }
    std::wstring exclude = JoinExcludePaths(criteria.exclude_paths);
    std::wstring roots = JoinExcludePaths(result->root_paths);
    std::wstring types;
    for (const DWORD type : criteria.allowed_types)
    {
        types.append(types.empty() ? L"" : L",").append(std::to_wstring(type));
    }
    fields.Field(L"find_exclude", &exclude);
    fields.Field(L"find_root_paths", &roots);
    fields.Field(L"find_data_types", &types);
    criteria.exclude_paths = SplitExcludePaths(exclude);
    result->root_paths = SplitExcludePaths(roots);
    criteria.allowed_types.clear();
    for (const std::wstring& item : SplitExcludePaths(types))
    {
        uint64_t type = 0;
        if (record_fields::ParseUnsigned(item, MAXDWORD, &type))
        {
            criteria.allowed_types.push_back(static_cast<DWORD>(type));
        }
    }
}

}
