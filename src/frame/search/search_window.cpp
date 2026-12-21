// Copyright (C) 2026 nohuto
// SPDX-License-Identifier: AGPL-3.0-or-later

#include "frame/window_impl.h"

#include "defaults/default_data.h"
#include "dialogs/query_dialog.h"
#include "frame/detail/control_detail.h"
#include "frame/detail/draw_detail.h"
#include "frame/detail/file_detail.h"
#include "registry/registry_path.h"
#include "registry/value_format.h"
#include "search/replace.h"
#include "trace/trace_data.h"
#include "trace/trace_paths.h"
#include "ui/feedback.h"
#include "win32/process_rights.h"
#include "win32/translation.h"

#include <win32ui/list_view/sort.h>
#include <win32ui/system/error_text.h>
#include <win32ui/system/process_token.h>
#include <win32ui/system/strings.h>
#include <win32ui/system/worker.h>

#include <shared_mutex>
#include <unordered_map>
#include <unordered_set>

namespace regkit
{

using namespace window_detail;

namespace
{

bool RestoreScopeSubkey(RegistryNode* node, const std::wstring& subkey)
{
    const std::wstring display = registry_path::DisplayName(node->subkey);
    if (display.find(registry_path::kNullSymbol) == std::wstring::npos)
    {
        return true;
    }
    if (registry_path::DisplayName(subkey) != display)
    {
        return false;
    }
    node->subkey = subkey;
    return true;
}

} // namespace

std::vector<std::wstring> MainWindow::Impl::RegistryPathContexts() const
{
    std::vector<std::wstring> contexts = {TreeRootLabel()};
    if (session_->mode == RegistryMode::kRemote)
    {
        contexts.push_back(StripMachinePrefix(session_->remote_machine));
    }
    return contexts;
}

std::wstring MainWindow::Impl::NormalizeRegistryPath(std::wstring_view input) const
{
    return NormalizeRegistryPath(input, util::GetCurrentUserSidString(), RegistryPathContexts());
}

std::wstring MainWindow::Impl::NormalizeRegistryPath(std::wstring_view input, std::wstring_view sid, const std::vector<std::wstring>& contexts)
{
    auto normalize = [&](std::wstring_view text) {
        return !text.empty() && iswspace(text.back()) ? registry_path::Normalize(L"[" + std::wstring(text) + L"]", sid) : registry_path::Normalize(text, sid);
    };
    std::wstring path = normalize(input);
    for (const std::wstring& label : contexts)
    {
        if (!label.empty() && win32ui::StartsWithInsensitive(path, label + L"\\"))
        {
            path.erase(0, label.size() + 1);
        }
    }
    return normalize(path);
}

bool MainWindow::Impl::KeyPathExists(const std::wstring& path, RegistryNode* node) const
{
    return !path.empty() && ResolvePathToNode(path, node) && RegistryStore::KeyExists(*node);
}

bool MainWindow::Impl::FindNearestExistingPath(const std::wstring& path, std::wstring* nearest_path) const
{
    nearest_path->clear();
    RegistryNode node;
    for (std::wstring candidate = path; !candidate.empty(); candidate = registry_path::Parent(candidate))
    {
        if (KeyPathExists(candidate, &node))
        {
            *nearest_path = std::move(candidate);
            return true;
        }
    }
    return false;
}

LONG MainWindow::Impl::CreateRegistryPath(const RegistryNode& node)
{
    RegistryNode current = node;
    current.subkey.clear();
    bool created = false;
    for (const auto& part : registry_path::Split(node.subkey))
    {
        RegistryNode child = registry_path::ChildNode(current, part);
        KeyInfo info = {};
        if (!RegistryStore::QueryKeyInfo(child, &info))
        {
            const LONG status = RegistryStore::CreateKey(current, part);
            if (status != ERROR_SUCCESS)
            {
                return status;
            }
            created = true;
        }
        current = std::move(child);
    }
    if (created)
    {
        MarkOfflineDirty();
    }
    return ERROR_SUCCESS;
}

void MainWindow::Impl::SetStatusMessage(const std::wstring& text, UINT ms)
{
    win32ui::ShowStatusMessage(status_bar_, text, compare_session_.running() ? 0 : ms);
    UpdateStatus();
}

void MainWindow::Impl::UpdateStatus()
{
    UpdateToolbarStates();
    if (!status_bar_)
    {
        return;
    }
    const std::wstring message = win32ui::StatusMessage(status_bar_);
    auto show_one = [this](const std::wstring& text, bool searching) {
        std::vector<win32ui::StatusPart> parts = {{L"", 0, true}};
        if (searching)
        {
            parts.push_back({L"", 120});
        }
        win32ui::SetStatusParts(status_bar_, parts);
        win32ui::ShowStatusProgress(status_bar_, 1, searching);
        win32ui::SetStatusText(status_bar_, 0, text);
        if (searching)
        {
            win32ui::SetStatusText(status_bar_, 1, L"");
        }
    };
    if (IsSearchTabSelected())
    {
        const size_t count = SearchRowCount(SearchIndexFromTab(TabCtrl_GetCurSel(tab_)));
        unsigned long long count_value = static_cast<unsigned long long>(count);
        wchar_t buffer[256] = {};
        bool searching = false;
        if (const SearchTab* shown = ShownSearchTab(); shown && shown->run)
        {
            searching = true;
            uint64_t searched = shown->run->searched.load();
            if (searched > 0)
            {
                _snwprintf_s(buffer, _TRUNCATE, util::Tr(L"Searching... Results: ~%llu | Scanned: %llu"), count_value, searched);
            }
            else
            {
                _snwprintf_s(buffer, _TRUNCATE, util::Tr(L"Searching... Results: ~%llu"), count_value);
            }
        }
        else if (shown && shown->stopped)
        {
            _snwprintf_s(buffer, _TRUNCATE, util::Tr(L"Results: %llu (stopped)"), count_value);
        }
        else if (shown && shown->duration_ms > 0)
        {
            const double seconds = static_cast<double>(shown->duration_ms) / 1000.0;
            if (shown->unread_keys > 0)
            {
                _snwprintf_s(buffer, _TRUNCATE, util::Tr(L"Results: %llu (%.2fs, unreadable keys: %llu)"), count_value, seconds, static_cast<unsigned long long>(shown->unread_keys));
            }
            else if (shown->incomplete)
            {
                _snwprintf_s(buffer, _TRUNCATE, util::Tr(L"Results: %llu (%.2fs, sources still loading)"), count_value, seconds);
            }
            else
            {
                _snwprintf_s(buffer, _TRUNCATE, util::Tr(L"Results: %llu (%.2fs)"), count_value, seconds);
            }
        }
        else if (shown && shown->incomplete)
        {
            _snwprintf_s(buffer, _TRUNCATE, util::Tr(L"Results: %llu (incomplete)"), count_value);
        }
        else
        {
            _snwprintf_s(buffer, _TRUNCATE, util::Tr(L"Results: %llu"), count_value);
        }
        show_one(message.empty() ? std::wstring(buffer) : message, searching);
        return;
    }
    if (IsRegFileTabSelected())
    {
        int sel = TabCtrl_GetCurSel(tab_);
        if (IsTabKind(sel, TabEntry::Kind::kRegFile))
        {
            const TabEntry& entry = tabs_[static_cast<size_t>(sel)];
            if (entry.reg_file_loading)
            {
                show_one(util::TrLabel(L"Loading", entry.reg_file_label), false);
                return;
            }
        }
    }

    win32ui::ShowStatusProgress(status_bar_, 1, false);
    int selected = ListView_GetSelectedCount(browse_.values().hwnd());
    wchar_t buffer[256] = {};
    std::wstring path_text = message;
    if (path_text.empty() && value_list_error_ != ERROR_SUCCESS && browse_.current_node())
    {
        path_text = std::wstring(util::Tr(L"The contents of this key couldn't be read.")) + L" " + win32ui::FormatWin32Error(static_cast<DWORD>(value_list_error_));
    }
    if (path_text.empty() && browse_.current_node())
    {
        path_text = registry_path::Build(*browse_.current_node());
    }
    std::wstring mode_text;
    if (session_->mode == RegistryMode::kLocal && (util::ShellUserDiffers() || win32ui::IsProcessSystem()))
    {
        const std::wstring sid = util::GetCurrentUserSidString();
        const std::wstring classes_sid = util::GetClassesUserSidString();
        if (sid != status_account_sid_ || classes_sid != status_classes_sid_)
        {
            status_account_sid_ = sid;
            status_classes_sid_ = classes_sid;
            status_account_ = util::TrLabel(L"HKCU", win32ui::AccountName(sid));
            if (classes_sid != sid)
            {
                status_account_.append(L", ").append(util::TrLabel(L"HKCR", win32ui::AccountName(classes_sid)));
            }
        }
        mode_text = status_account_;
    }
    if (backup_privileges_)
    {
        mode_text.append(mode_text.empty() ? L"" : L", ").append(util::Tr(L"Backup/restore mode"));
    }
    _snwprintf_s(buffer, _TRUNCATE, util::Tr(L"Keys: %d"), current_key_count_);
    std::wstring keys_text = buffer;
    _snwprintf_s(buffer, _TRUNCATE, util::Tr(L"Values: %d"), current_value_count_);
    std::wstring values_text = buffer;
    _snwprintf_s(buffer, _TRUNCATE, util::Tr(L"Selected: %d"), selected);
    std::wstring selected_text = buffer;

    std::vector<win32ui::StatusPart> parts = {{L"", 0, true}};
    if (!mode_text.empty())
    {
        parts.push_back({mode_text});
    }
    for (const auto& [format, count] : {std::pair{util::Tr(L"Values: %d"), current_value_count_}, std::pair{util::Tr(L"Selected: %d"), selected}, std::pair{util::Tr(L"Keys: %d"), current_key_count_}})
    {
        _snwprintf_s(buffer, _TRUNCATE, format, std::max(count, 99999));
        parts.push_back({buffer});
    }
    win32ui::SetStatusParts(status_bar_, parts);
    int part = 0;
    for (const std::wstring* text : {&path_text, &mode_text, &values_text, &selected_text, &keys_text})
    {
        if (text != &mode_text || !mode_text.empty())
        {
            win32ui::SetStatusText(status_bar_, part++, *text);
        }
    }
}

bool MainWindow::Impl::IsSearchTabSelected() const
{
    if (!tab_)
    {
        return false;
    }
    int index = TabCtrl_GetCurSel(tab_);
    return IsTabKind(index, TabEntry::Kind::kSearch);
}

bool MainWindow::Impl::IsRegFileTabSelected() const
{
    if (!tab_)
    {
        return false;
    }
    int index = TabCtrl_GetCurSel(tab_);
    return IsTabKind(index, TabEntry::Kind::kRegFile);
}

bool MainWindow::Impl::IsCompareTabSelected()
{
    const SearchTab* tab = ShownSearchTab();
    return tab && tab->is_compare;
}

bool MainWindow::Impl::IsTabKind(int index, TabEntry::Kind kind) const
{
    return index >= 0 && static_cast<size_t>(index) < tabs_.size() && tabs_[static_cast<size_t>(index)].kind == kind;
}

int MainWindow::Impl::SearchIndexFromTab(int index) const
{
    if (!IsTabKind(index, TabEntry::Kind::kSearch))
    {
        return -1;
    }
    const int result = tabs_[static_cast<size_t>(index)].search_index;
    return static_cast<size_t>(result) < search_tabs_.size() ? result : -1;
}

bool MainWindow::Impl::IsLocalRegistryTabIndex(int index) const
{
    if (!IsTabKind(index, TabEntry::Kind::kRegistry))
    {
        return false;
    }
    const TabEntry& entry = tabs_[static_cast<size_t>(index)];
    return entry.registry_mode == RegistryMode::kLocal && !entry.registry_view;
}

int MainWindow::Impl::FindLocalRegistryTabIndex() const
{
    for (size_t i = 0; i < tabs_.size(); ++i)
    {
        if (IsLocalRegistryTabIndex(static_cast<int>(i)))
        {
            return static_cast<int>(i);
        }
    }
    return -1;
}

int MainWindow::Impl::FindFirstRegistryTabIndex() const
{
    const auto tab = std::ranges::find(tabs_, TabEntry::Kind::kRegistry, &TabEntry::kind);
    return tab == tabs_.end() ? -1 : static_cast<int>(tab - tabs_.begin());
}

bool MainWindow::Impl::SyncRegFileTabSelection(bool opening)
{
    const int index = tab_ ? TabCtrl_GetCurSel(tab_) : -1;
    if (!IsTabKind(index, TabEntry::Kind::kRegFile))
    {
        return false;
    }
    TabEntry& entry = tabs_[static_cast<size_t>(index)];
    const bool fresh = ActivateTabTree(index);
    if (!entry.tree)
    {
        if (!opening)
        {
            ui::ShowError(hwnd_, util::Tr(L"The tab couldn't be opened."));
        }
        return false;
    }
    const bool parse = !opening && !entry.session && !entry.reg_file_path.empty() && !entry.reg_file_loading;
    if (opening || parse)
    {
        entry.reg_file_loading = true;
    }
    if (!entry.session)
    {
        entry.session = std::make_shared<RegistrySession>();
    }
    session_ = entry.session;
    UpdateToolbarStates();
    const auto& roots = session_->roots;
    const bool shown = !fresh && roots.size() == browse_.roots().size() &&
                       std::equal(roots.begin(), roots.end(), browse_.roots().begin(), [](const auto& left, const auto& right) { return left.root == right.root; });
    if (shown)
    {
        ResumeTabTree(index);
    }
    else
    {
        ApplyRegistryRoots(roots);
        RestoreRegistryTabState(index);
    }
    if (parse)
    {
        StartRegFileParse(entry.reg_file_path, RegFileSessionKey(entry));
    }
    return true;
}

void MainWindow::Impl::UpdateSearchResultsView()
{
    if (!search_results_list_)
    {
        return;
    }
    int sel = TabCtrl_GetCurSel(tab_);
    int search_index = SearchIndexFromTab(sel);
    if (search_index < 0)
    {
        return;
    }
    bool force_redraw = (search_results_view_tab_index_ != sel);
    if (force_redraw)
    {
        win32ui::ApplyListSelection(search_results_list_, {});
    }
    EnsureSearchTabResultsLoaded(search_index);
    search_results_view_tab_index_ = sel;
    auto& tab = search_tabs_[static_cast<size_t>(search_index)];
    const bool compare = tab.is_compare;
    if (tab.sort_dirty && !tab.run && !value_rename_ && !ListView_GetEditControl(search_results_list_))
    {
        SortSearchTabResults(&tab);
    }
    const bool show_result = compare && tab.compare_filter == search::compare::RowFilter::kAll;
    if (compare != compare_columns_active_ || show_result != compare_result_column_active_ || (compare && force_redraw))
    {
        ApplySearchColumns(compare ? &tab : nullptr, show_result);
        force_redraw = true;
    }
    int max_sort_col = compare ? (show_result ? 4 : 3) : 6;
    if (tab.sort_column > max_sort_col)
    {
        tab.sort_column = -1;
    }
    win32ui::UpdateListViewSort(search_results_list_, tab.sort_column, tab.sort_ascending);
    const size_t count = std::min<size_t>(compare ? tab.compare_rows.size() : tab.results.size(), 100000000);
    const size_t old_count = static_cast<size_t>(ListView_GetItemCount(search_results_list_));
    if (force_redraw || count != old_count)
    {
        if (!ListView_SetItemCountEx(search_results_list_, static_cast<int>(count), LVSICF_NOINVALIDATEALL | LVSICF_NOSCROLL))
        {
            search_results_view_tab_index_ = -1;
            return;
        }
        if (force_redraw || count < old_count)
        {
            RedrawWindow(search_results_list_, nullptr, nullptr, RDW_INVALIDATE | RDW_NOERASE);
        }
        else if (count > old_count)
        {
            int first = static_cast<int>(old_count);
            int last = static_cast<int>(count - 1);
            ListView_RedrawItems(search_results_list_, first, last);
        }
    }
}

bool MainWindow::Impl::CollectSearchStartNodes(const SearchDialogResult& options, const std::wstring& registry_scope_path, std::vector<search::StartNode>* out_nodes, SearchTab* search_tab, bool* out_remote, bool* out_loading)
{
    std::vector<search::StartNode>& start_nodes = *out_nodes;
    auto& sources = search_tab->sources;
    auto& sessions = search_tab->source_sessions;
    bool& remote_nodes = *out_remote;
    auto& user = sources.emplace_back().name;
    sessions.emplace_back();
    user = util::GetCurrentUserSidString();
    const auto classes = util::GetClassesUserSidString();
    if (classes != user)
    {
        user += L"," + classes;
    }
    if (!options.search_standard_hives && !options.search_registry_root && !options.search_offline_hives && !options.search_reg_files && !options.search_remote_registry)
    {
        return true;
    }
    auto source_index = [&](const search::Source& wanted) -> uint16_t {
        const auto found = std::ranges::find_if(sources, [&](const auto& source) { return search::SameSource(source, wanted); });
        if (found != sources.end())
        {
            return static_cast<uint16_t>(found - sources.begin());
        }
        if (sources.size() > UINT16_MAX)
        {
            return 0;
        }
        sources.push_back(wanted);
        sessions.emplace_back();
        return static_cast<uint16_t>(sources.size() - 1);
    };
    if (options.scope == SearchScope::kCurrentKey)
    {
        const auto owner = std::ranges::find(tabs_, &browse_.tree(), &TabEntry::tree);
        if (owner == tabs_.end() || owner->session != session_)
        {
            ui::ShowError(hwnd_, util::Tr(L"Select a starting key first."));
            return false;
        }
        RegistryNode node;
        if (options.start_node.root)
        {
            node = options.start_node;
        }
        else if (options.start_key.empty() && browse_.current_node())
        {
            node = *browse_.current_node();
        }
        else if (!registry_scope_path.empty())
        {
            if (!ResolvePathToNode(registry_scope_path, &node))
            {
                const std::wstring normalized = NormalizeRegistryPath(registry_scope_path);
                if (normalized.empty() || !ResolvePathToNode(normalized, &node))
                {
                    ui::ShowError(hwnd_, util::Tr(L"Starting key path wasn't found."));
                    return false;
                }
            }
            if (!RestoreScopeSubkey(&node, options.start_node.subkey))
            {
                ui::ShowError(hwnd_, util::Tr(L"Select a starting key first."));
                return false;
            }
        }
        else
        {
            ui::ShowError(hwnd_, util::Tr(L"Select a starting key first."));
            return false;
        }
        auto source = TabSource(*owner);
        using Kind = search::Source::Kind;
        if (source.kind == Kind::kLocal)
        {
            source.name = user;
        }
        if ((source.kind == Kind::kLocal && !(node.root == registry_root_.get() ? options.search_registry_root : options.search_standard_hives)) ||
            (source.kind == Kind::kRegFile && !options.search_reg_files) ||
            (source.kind == Kind::kOffline && !options.search_offline_hives) ||
            (source.kind == Kind::kRemote && !options.search_remote_registry))
        {
            ui::ShowError(hwnd_, util::Tr(L"No keys to search in the selected sources."));
            return false;
        }
        if (node.view != source.view)
        {
            ui::ShowError(hwnd_, util::Tr(L"Starting key path wasn't found."));
            return false;
        }
        const uint16_t index = source_index(source);
        sessions[index] = owner->session;
        if (source.kind == search::Source::Kind::kLocal)
        {
            search_tab->source_roots.resize(sources.size());
            search_tab->source_roots[index] = owner->session->roots;
        }
        start_nodes.push_back({std::move(node), index});
    }
    else
    {
        std::unordered_set<std::wstring> seen;
        auto add_root = [&](const RegistryRootEntry& entry, uint16_t source, const std::shared_ptr<RegistrySession>& session) {
            std::wstring key = win32ui::ToLower(entry.path_name.empty() ? entry.display_name : entry.path_name);
            if (key.empty())
            {
                return;
            }
            key.append(L"|").append(std::to_wstring(reinterpret_cast<uintptr_t>(entry.root)));
            if (!seen.insert(key).second)
            {
                return;
            }
            RegistryNode node;
            node.root = entry.root;
            node.view = entry.view;
            node.root_name = entry.path_name;
            start_nodes.push_back({std::move(node), source});
            sessions[source] = session;
        };

        auto& local_roots = search_tab->source_roots.emplace_back(RegistryStore::DefaultRoots(settings_.show_extra_hives));
        AppendRealRegistryRoot(&local_roots);
        if (options.search_standard_hives)
        {
            for (const auto& path : options.root_paths)
            {
                const auto root = std::ranges::find_if(local_roots, [&](const auto& entry) {
                    return win32ui::EqualsInsensitive(entry.path_name, path) || win32ui::EqualsInsensitive(entry.display_name, path);
                });
                if (root != local_roots.end())
                {
                    add_root(*root, 0, local_session_);
                }
            }
            if (start_nodes.empty())
            {
                for (const auto& root : local_roots)
                {
                    if (root.group == RegistryRootGroup::kStandard)
                    {
                        add_root(root, 0, local_session_);
                    }
                }
            }
        }
        if (options.search_registry_root)
        {
            const auto root = std::ranges::find(local_roots, RegistryRootGroup::kReal, &RegistryRootEntry::group);
            if (root != local_roots.end())
            {
                add_root(*root, 0, local_session_);
            }
        }
        if (options.search_offline_hives && session_->mode == RegistryMode::kOffline && !session_->roots.empty())
        {
            const auto found = std::ranges::find_if(tabs_, [&](const auto& tab) {
                return tab.kind == TabEntry::Kind::kRegistry && tab.registry_mode == RegistryMode::kOffline && tab.session == session_;
            });
            const uint16_t source = source_index(found == tabs_.end() ? search::Source{search::Source::Kind::kOffline} : TabSource(*found));
            for (const auto& entry : session_->roots)
            {
                add_root(entry, source, session_);
            }
        }
        if (options.search_reg_files)
        {
            for (auto& tab : tabs_)
            {
                if (tab.kind != TabEntry::Kind::kRegFile)
                {
                    continue;
                }
                // restored tabs parse on first selection, a search starts that instead of skipping them silently
                if (tab.reg_file_loading || (!tab.session && !tab.reg_file_path.empty()))
                {
                    if (!tab.reg_file_loading)
                    {
                        tab.reg_file_loading = true;
                        StartRegFileParse(tab.reg_file_path, RegFileSessionKey(tab));
                    }
                    *out_loading = true;
                    continue;
                }
                if (!tab.session || tab.session->roots.empty())
                {
                    continue;
                }
                const uint16_t source = source_index(TabSource(tab));
                if (!source)
                {
                    ui::ShowError(hwnd_, util::Tr(L"Too many search sources."));
                    return false;
                }
                for (const auto& root : tab.session->roots)
                {
                    add_root(root, source, tab.session);
                }
            }
        }
        if (options.search_remote_registry && session_->remote_hklm)
        {
            const uint16_t source = source_index({search::Source::Kind::kRemote, session_->remote_machine});
            if (!source)
            {
                ui::ShowError(hwnd_, util::Tr(L"Too many search sources."));
                return false;
            }
            remote_nodes = true;
            for (const auto& root : session_->roots)
            {
                add_root(root, source, session_);
            }
        }
    }
    if (start_nodes.empty() && !*out_loading)
    {
        ui::ShowError(hwnd_, util::Tr(L"No keys to search in the selected sources."));
        return false;
    }
    return true;
}

void MainWindow::Impl::StartSearch(const SearchDialogResult& options)
{
    const bool anomalies = options.criteria.anomalies != 0;
    if (options.criteria.query.empty() && !anomalies)
    {
        ui::ShowWarning(hwnd_, util::Tr(L"Enter text to find."));
        return;
    }

    search::TextOptions match_options;
    match_options.query = options.criteria.query;
    match_options.match_case = options.criteria.match_case;
    match_options.match_whole = options.criteria.match_whole;
    match_options.use_regex = options.criteria.use_regex;
    match_options.match_all = options.criteria.query.empty();
    auto matcher = std::make_shared<const search::Matcher>(match_options);
    if (!matcher->valid())
    {
        ui::ShowError(hwnd_, search::regex::ErrorText(matcher->error()));
        return;
    }

    bool want_trace = options.search_trace_values && !sources_.traces().empty() && !anomalies;
    std::wstring registry_scope_path;
    std::wstring scope_path;
    if (options.scope == SearchScope::kCurrentKey)
    {
        if (!options.start_key.empty())
        {
            registry_scope_path = options.start_key;
        }
        else if (browse_.current_node())
        {
            registry_scope_path = registry_path::Build(*browse_.current_node());
        }
        else
        {
            ui::ShowError(hwnd_, util::Tr(L"Select a starting key first."));
            return;
        }
        if (want_trace)
        {
            scope_path = NormalizeRegistryPath(registry_scope_path);
        }
    }

    std::vector<search::StartNode> start_nodes;
    SearchTab created;
    bool remote_nodes = false;
    bool sources_loading = false;
    if (!CollectSearchStartNodes(options, registry_scope_path, &start_nodes, &created, &remote_nodes, &sources_loading))
    {
        return;
    }

    const bool want_registry = !start_nodes.empty();
    if (!want_registry && !want_trace && !sources_loading)
    {
        return;
    }
    if (!tab_)
    {
        return;
    }

    search::Criteria criteria = options.criteria;
    criteria.start_nodes = std::move(start_nodes);
    auto hold = std::make_shared<SourceHold>();
    hold->sessions.push_back(session_);
    for (search::StartNode& start : criteria.start_nodes)
    {
        start.node.root = hold->Hold(start.node.root);
    }
    if (!options.use_exclude)
    {
        criteria.exclude_paths.clear();
    }
    if (!criteria.search_data)
    {
        criteria.allowed_types.clear();
        criteria.use_min_size = false;
        criteria.use_max_size = false;
    }
    std::vector<std::wstring> trace_paths;
    if (want_trace)
    {
        trace_paths = criteria.exclude_paths;
    }
    for (std::wstring& path : criteria.exclude_paths)
    {
        const bool remote = session_->mode == RegistryMode::kRemote && registry_path::HasComponentPrefix(path, session_->remote_machine);
        path = NormalizeRegistryPath(path);
        if (remote)
        {
            path = registry_path::JoinSubkey(session_->remote_machine, path);
        }
        path.resize(path.find_last_not_of(L'\\') + 1);
    }
    if (criteria.search_comments)
    {
        const auto comments = std::make_shared<const std::pair<changes::ValueComments, changes::ValueComments>>(value_comments_, default_comments_);
        std::unordered_map<HKEY, std::pair<changes::CommentRoot, std::wstring>> roots;
        for (const auto& start : criteria.start_nodes)
        {
            auto node = start.node;
            node.subkey.clear();
            roots.try_emplace(node.root, CommentSource(created.sources[start.source], node.root), CommentKeyPath(node));
        }
        criteria.comment_text = [comments, roots = std::move(roots)](const RegistryNode& node, uint16_t, const std::wstring* name, DWORD type, DWORD size) {
            const auto& [root, prefix] = roots.at(node.root);
            return changes::ResolveComment(comments->first, comments->second, {registry_path::JoinSubkey(prefix, node.subkey), name ? *name : std::wstring(), type, size, !name, root}).rule.text;
        };
    }
    if (options.search_default_data && !sources_.defaults().empty() && !anomalies)
    {
        criteria.default_text = [defaults = sources_.defaults()](const std::wstring& path, const std::wstring& name) {
            thread_local std::wstring last_path;
            thread_local std::wstring key_lower;
            if (path != last_path)
            {
                last_path = path;
                key_lower = trace::LookupPathLower(path, false);
            }
            const std::wstring value_lower = win32ui::ToLower(name);
            std::vector<std::wstring> values;
            for (const auto& set : defaults)
            {
                if (!set.data || !set.selection || !trace::IncludesKey(*set.selection, key_lower) || !trace::IncludesValue(*set.selection, key_lower, value_lower))
                {
                    continue;
                }
                std::shared_lock lock(*set.data->mutex);
                const auto key = set.data->values_by_key.find(key_lower);
                if (key == set.data->values_by_key.end())
                {
                    continue;
                }
                const auto value = key->second.values.find(value_lower);
                if (value != key->second.values.end())
                {
                    values.push_back(value->second.data);
                }
            }
            return values;
        };
    }

    std::wstring label = anomalies && criteria.query.empty() ? util::Tr(L"Anomalies") : util::Tr(L"Find");
    if (!criteria.query.empty())
    {
        label = util::TrLabel(L"Find", criteria.query);
        constexpr size_t kMaxLabel = 48;
        if (label.size() > kMaxLabel)
        {
            label.resize(kMaxLabel - 3);
            label.append(L"...");
        }
    }

    int tab_index = -1;
    int search_index = -1;
    bool reuse_tab = options.result_mode == SearchResultMode::kReuseTab;
    if (reuse_tab)
    {
        int sel = TabCtrl_GetCurSel(tab_);
        const int candidate = IsTabKind(sel, TabEntry::Kind::kSearch) ? sel : active_search_tab_index_;
        const int index = SearchIndexFromTab(candidate);
        if (index >= 0 && !search_tabs_[static_cast<size_t>(index)].is_compare)
        {
            tab_index = candidate;
            search_index = index;
        }
    }

    SearchTab& tab = search_index < 0 ? created : search_tabs_[static_cast<size_t>(search_index)];
    if (search_index >= 0)
    {
        CancelSearch(&tab);
        tab.results.clear();
        tab.pending_changes.clear();
        tab.cache_reader.reset();
        tab.cache_file.clear();
        tab.load_pending = false;
        tab.load_generation = 0;
        tab.sort_dirty = false;
        tab.sources = std::move(created.sources);
        tab.source_sessions = std::move(created.source_sessions);
        tab.source_roots = std::move(created.source_roots);
    }
    tab.label = std::move(label);
    tab.start_key = std::move(registry_scope_path);
    tab.max_results = criteria.max_results;
    tab.open_in_new_tab = options.open_in_new_tab;
    tab.undo_session = session_;
    TCITEMW item = {};
    item.mask = TCIF_TEXT;
    item.pszText = tab.label.data();
    if (search_index >= 0)
    {
        TabCtrl_SetItem(tab_, tab_index, &item);
    }
    else
    {
        tab_index = TabCtrl_GetItemCount(tab_);
        if (TabCtrl_InsertItem(tab_, tab_index, &item) < 0)
        {
            ui::ShowError(hwnd_, util::Tr(L"The tab couldn't be opened."));
            return;
        }
        search_tabs_.push_back(std::move(created));
        search_index = static_cast<int>(search_tabs_.size() - 1);
        tabs_.push_back({TabEntry::Kind::kSearch, search_index});
    }

    UpdateTabWidth();
    SelectTabIndex(tab_index);
    active_search_tab_index_ = tab_index;
    search_results_view_tab_index_ = -1;
    search_last_refresh_tick_ = 0;
    const auto run = std::make_shared<SearchRun>();
    run->start_tick = GetTickCount64();
    const uint64_t generation = ++search_generation_;
    SearchTab& started = search_tabs_[static_cast<size_t>(search_index)];
    started.run = run;
    started.generation = generation;
    started.duration_ms = 0;
    started.stopped = false;
    started.incomplete = true;
    started.unread_keys = 0;

    ApplyViewVisibility();
    UpdateSearchResultsView();
    UpdateStatus();

    criteria.remote = options.scope == SearchScope::kEntireRegistry ? remote_nodes : session_->mode == RegistryMode::kRemote;
    criteria.share_classes = options.scope == SearchScope::kEntireRegistry && !backup_privileges_ && util::GetClassesUserSidString() == util::GetCurrentUserSidString();
    criteria.value_revision = &search_revision_;
    run->incomplete = sources_loading || (want_trace && sources_.traces_parsing()) || (want_registry && criteria.default_text && sources_.defaults_parsing());

    const uint64_t thread = run->session.Start(L"SearchThread", [hwnd = hwnd_, run = run.get(), generation, criteria = std::move(criteria), matcher, traces = sources_.traces(), trace_paths = std::move(trace_paths), scope = std::move(scope_path), want_trace, want_registry, hold](uint64_t, std::atomic_bool& cancel) {
        auto should_stop = [&]() { return cancel.load(); };

        // a lost wake up can strand a producer waiting for queue space
        auto wake = [&]() {
            if (!run->posted.exchange(true))
            {
                while (!PostMessageW(hwnd, frame::message_id::kSearchResults, static_cast<WPARAM>(generation), 0) && !cancel.load())
                {
                    Sleep(50);
                }
            }
        };

        auto publish_batch = [&](search::ResultBatch&& rows) -> bool {
            if (rows.empty())
            {
                return !cancel.load();
            }
            {
                std::unique_lock<std::mutex> lock(run->mutex);
                run->space.wait(lock, [&]() { return cancel.load() || run->pending_rows + rows.size() <= kSearchPendingRowLimit; });
                if (cancel.load() && !criteria.max_results)
                {
                    return false;
                }
                run->pending_rows += rows.size();
                run->batches.push_back(std::move(rows));
            }
            wake();
            return !cancel.load();
        };

        search::regex::Status regex_status = search::regex::Status::kNoMatch;
        search::ResultBatch rows;
        if (want_trace)
        {
            const auto scope_lower = trace::LookupPathLower(scope, !criteria.skip_links);
            std::vector<std::wstring> trace_excludes;
            std::vector<std::wstring> display_excludes;
            auto native_path = [](const std::wstring& display) {
                RegistryNode node;
                if (!registry_path::ParseRoot(L"[" + display + L"]", &node))
                {
                    return display;
                }
                auto native = registry_path::BuildNative(node, true);
                if (native.empty())
                {
                    return registry_path::Build(node);
                }
                return native;
            };
            auto unresolved = [&](const std::wstring& display) {
                auto path = native_path(display);
                constexpr wchar_t kCurrentSet[] = L"\\REGISTRY\\MACHINE\\SYSTEM\\CurrentControlSet";
                if (registry_path::HasComponentPrefix(path, kCurrentSet))
                {
                    static const auto active = native_path(trace::NormalizeKeyPathBasic(kCurrentSet));
                    path.replace(0, std::size(kCurrentSet) - 1, active);
                }
                return path;
            };
            for (const auto& path : trace_paths)
            {
                if (should_stop())
                {
                    break;
                }
                auto& display = display_excludes.emplace_back(unresolved(trace::NormalizeSelectionPath(path)));
                display.resize(display.find_last_not_of(L'\\') + 1);
                auto& recorded = trace_excludes.emplace_back(trace::LookupPathLower(path, false));
                recorded.resize(recorded.find_last_not_of(L'\\') + 1);
                auto resolved = trace::LookupPathLower(path, true);
                resolved.resize(resolved.find_last_not_of(L'\\') + 1);
                if (resolved != recorded)
                {
                    trace_excludes.push_back(std::move(resolved));
                }
            }
            const search::Matcher trace_matcher(*matcher, &cancel);
            auto accept = [&](search::Result&& result) {
                if (criteria.max_results)
                {
                    search::KeepRankedResult(&rows, std::move(result), criteria.max_results);
                    return;
                }
                rows.push_back(std::move(result));
                if (rows.size() == search::kResultBatchSize)
                {
                    publish_batch(std::move(rows));
                    rows.clear();
                }
            };
            auto find = [&](std::wstring_view text) {
                const auto match = trace_matcher.Find(text);
                if (!match.matched)
                {
                    regex_status = match.status;
                }
                return match;
            };
            for (const auto& trace : traces)
            {
                if (should_stop() || regex_status != search::regex::Status::kNoMatch)
                {
                    break;
                }
                if (!trace.data || !trace.selection)
                {
                    continue;
                }
                // parsing can sort the keys, queue waits must not hold the parser lock
                std::vector<std::wstring> keys;
                std::unordered_set<std::wstring> excluded_targets;
                {
                    std::shared_lock lock(*trace.data->mutex);
                    keys = trace.data->key_paths;
                    if (!display_excludes.empty())
                    {
                        // a link may point elsewhere by the time the search runs
                        for (const auto& [display, target] : trace.data->display_to_key)
                        {
                            if (should_stop())
                            {
                                break;
                            }
                            if (search::IsExcludedPath(unresolved(display), display_excludes))
                            {
                                excluded_targets.insert(win32ui::ToLower(target));
                            }
                        }
                    }
                }
                for (const auto& key_path : keys)
                {
                    if (should_stop() || regex_status != search::regex::Status::kNoMatch)
                    {
                        break;
                    }
                    if (key_path.empty() || search::IsExcludedPath(key_path, trace_excludes))
                    {
                        continue;
                    }
                    const std::wstring key_lower = win32ui::ToLower(key_path);
                    if (excluded_targets.contains(key_lower))
                    {
                        continue;
                    }
                    if (!scope_lower.empty() && key_lower != scope_lower &&
                        (!criteria.recursive || !key_lower.starts_with(scope_lower) || key_lower[scope_lower.size()] != L'\\'))
                    {
                        continue;
                    }
                    if (!trace::IncludesKey(*trace.selection, key_lower))
                    {
                        continue;
                    }
                    if (criteria.search_keys)
                    {
                        const std::wstring key_name = registry_path::Leaf(key_path);
                        const auto match = find(key_name);
                        if (match.matched)
                        {
                            search::Result result;
                            result.key_path = key_path;
                            result.kind = search::ResultKind::kTraceKey;
                            result.data_state = search::DataState::kNotApplicable;
                            result.match_field = search::MatchField::kPath;
                            result.match_start = static_cast<uint32_t>(key_path.size() - key_name.size() + match.start);
                            result.match_length = static_cast<uint32_t>(match.length);
                            accept(std::move(result));
                        }
                    }
                    if (!criteria.search_values || regex_status != search::regex::Status::kNoMatch)
                    {
                        continue;
                    }
                    std::vector<std::wstring> names;
                    {
                        std::shared_lock lock(*trace.data->mutex);
                        const auto it = trace.data->values_by_key.find(key_lower);
                        if (it != trace.data->values_by_key.end())
                        {
                            names = it->second.values_display;
                        }
                    }
                    for (const auto& name : names)
                    {
                        if (should_stop() || regex_status != search::regex::Status::kNoMatch)
                        {
                            break;
                        }
                        if (!trace::IncludesValue(*trace.selection, key_lower, win32ui::ToLower(name)))
                        {
                            continue;
                        }
                        const auto match = find(name.empty() ? std::wstring_view(util::Tr(L"(Default)")) : std::wstring_view(name));
                        if (match.matched)
                        {
                            search::Result result;
                            result.key_path = key_path;
                            result.value_name = name;
                            result.kind = search::ResultKind::kTraceValue;
                            result.data_state = search::DataState::kNotApplicable;
                            result.match_field = search::MatchField::kName;
                            result.match_start = static_cast<uint32_t>(match.start);
                            result.match_length = static_cast<uint32_t>(match.length);
                            accept(std::move(result));
                        }
                    }
                }
            }
            if (!criteria.max_results && !rows.empty())
            {
                publish_batch(std::move(rows));
                rows.clear();
            }
        }

        if (!should_stop() && want_registry && regex_status == search::regex::Status::kNoMatch)
        {
            std::atomic<uint64_t> last_progress_tick{0};
            auto progress_cb = [&](uint64_t searched, uint64_t total) {
                run->searched.store(searched);
                uint64_t now = GetTickCount64();
                uint64_t last = last_progress_tick.load();
                if (now - last < kSearchProgressUiMs && searched < total)
                {
                    return;
                }
                if (last_progress_tick.compare_exchange_strong(last, now))
                {
                    if (!run->progress_posted.exchange(true) &&
                        !PostMessageW(hwnd, frame::message_id::kSearchProgress, static_cast<WPARAM>(generation), 0))
                    {
                        run->progress_posted.store(false);
                    }
                }
            };
            search::Run(criteria, *matcher, cancel, publish_batch, progress_cb, &regex_status, &rows, &run->unread_keys);
        }
        if (criteria.max_results && !rows.empty())
        {
            if (!should_stop())
            {
                std::sort_heap(rows.begin(), rows.end(), [](const auto& a, const auto& b) { return search::CompareLocation(a, b) < 0; });
            }
            for (size_t i = 0; i < rows.size(); i += search::kResultBatchSize)
            {
                const auto first = rows.begin() + i;
                if (should_stop())
                {
                    rows.erase(rows.begin(), first);
                    publish_batch(std::move(rows));
                    break;
                }
                const auto last = rows.begin() + std::min(rows.size(), i + search::kResultBatchSize);
                publish_batch(search::ResultBatch(std::make_move_iterator(first), std::make_move_iterator(last)));
            }
        }
        if (regex_status != search::regex::Status::kNoMatch)
        {
            while (!PostMessageW(hwnd, frame::message_id::kSearchFailed, static_cast<WPARAM>(generation), static_cast<LPARAM>(regex_status)) && !cancel.load())
            {
                Sleep(50);
            }
            return;
        }

        {
            std::lock_guard<std::mutex> lock(run->mutex);
            run->producer_done = true;
        }
        wake();
    });
    if (!thread)
    {
        CancelSearch(&started);
        ui::ShowStartError(hwnd_);
    }
}

namespace
{

enum class DataReplace
{
    kUnchanged,
    kChanged,
    kRejected,
    kFailed
};

bool ParseHexBytesStrict(std::wstring_view text, std::vector<BYTE>* out)
{
    out->clear();
    constexpr std::wstring_view kSeparators = L" \t,";
    size_t start = text.find_first_not_of(kSeparators);
    while (start != std::wstring_view::npos)
    {
        const size_t end = text.find_first_of(kSeparators, start);
        const std::wstring_view token = text.substr(start, end - start);
        if (token.size() != 2 || token.find_first_not_of(L"0123456789abcdefABCDEF") != std::wstring_view::npos)
        {
            return false;
        }
        start = text.find_first_not_of(kSeparators, end);
    }
    return win32ui::ParseHexBytes(text, out);
}

DataReplace ReplaceValueData(const auto& apply, const search::ReplaceOptions& options, DWORD type, const std::vector<BYTE>& data, std::vector<BYTE>* out)
{
    switch (value_format::HasTypedForm(type, data) ? type : REG_BINARY)
    {
    case REG_SZ:
    case REG_EXPAND_SZ:
    case REG_LINK:
    case REG_MULTI_SZ:
        {
            const bool multi = type == REG_MULTI_SZ;
            const std::wstring text(reinterpret_cast<const wchar_t*>(data.data()), data.size() / sizeof(wchar_t));
            const size_t body = multi ? text.size() : text.find_last_not_of(L'\0') + 1;
            std::wstring updated;
            bool changed = false;
            size_t start = 0;
            while (start < body)
            {
                const size_t end = multi ? std::min(text.find(L'\0', start), body) : body;
                const std::wstring part = text.substr(start, end - start);
                if (multi && part.empty())
                {
                    break;
                }
                std::wstring replaced;
                const DataReplace applied = apply(part, &replaced);
                if (applied == DataReplace::kRejected || applied == DataReplace::kFailed)
                {
                    return applied;
                }
                changed = changed || applied == DataReplace::kChanged;
                const std::wstring& kept = applied == DataReplace::kChanged ? replaced : part;
                if (multi && (kept.empty() || kept.find(L'\0') != kept.npos))
                {
                    return DataReplace::kRejected;
                }
                if (kept.size() + (end < body) > search::regex::kMaxReplaceLength - updated.size())
                {
                    return DataReplace::kRejected;
                }
                updated += kept;
                start = end;
                if (end < body)
                {
                    updated.push_back(L'\0');
                    ++start;
                }
            }
            if (!changed)
            {
                return DataReplace::kUnchanged;
            }
            if (text.size() - start > search::regex::kMaxReplaceLength - updated.size())
            {
                return DataReplace::kRejected;
            }
            updated.append(text, start);
            out->assign(reinterpret_cast<const BYTE*>(updated.data()), reinterpret_cast<const BYTE*>(updated.data() + updated.size()));
            return DataReplace::kChanged;
        }
    case REG_DWORD:
    case REG_DWORD_BIG_ENDIAN:
    case REG_QWORD:
        {
            const bool big_endian = type == REG_DWORD_BIG_ENDIAN;
            const size_t width = type == REG_QWORD ? sizeof(uint64_t) : sizeof(DWORD);
            const uint64_t number = value_format::ReadUnsigned(data, width, big_endian);
            const std::wstring decimal = std::to_wstring(number);
            const std::wstring prefixed_hex = win32ui::FormatHex(number, static_cast<int>(width * 2));
            const std::wstring bare_hex = prefixed_hex.substr(2);

            struct NumberForm
            {
                const std::wstring* text;
                int base;
            };

            std::vector<NumberForm> forms;
            if (options.number_decimal)
            {
                forms.push_back({&decimal, 10});
            }
            if (options.number_hex)
            {
                forms.push_back({&prefixed_hex, 16});
                forms.push_back({&bare_hex, 16});
            }

            for (const auto& form : forms)
            {
                std::wstring updated;
                const DataReplace applied = apply(*form.text, &updated);
                if (applied == DataReplace::kRejected || applied == DataReplace::kFailed)
                {
                    return applied;
                }
                if (applied == DataReplace::kUnchanged)
                {
                    continue;
                }
                const std::optional<uint64_t> parsed = win32ui::ParseUnsigned(updated, form.base, true);
                if (!parsed || (width == sizeof(DWORD) && *parsed > MAXDWORD))
                {
                    return DataReplace::kRejected;
                }
                *out = value_format::UnsignedBytes(*parsed, width, big_endian);
                return DataReplace::kChanged;
            }
            return DataReplace::kUnchanged;
        }
    default:
        {
            const std::wstring text = win32ui::HexBytes(data);
            std::wstring updated;
            const DataReplace applied = apply(text, &updated);
            if (applied != DataReplace::kChanged)
            {
                return applied;
            }
            std::vector<BYTE> bytes;
            if (!ParseHexBytesStrict(updated, &bytes))
            {
                return DataReplace::kRejected;
            }
            *out = std::move(bytes);
            return DataReplace::kChanged;
        }
    }
}

} // namespace

bool MainWindow::Impl::Replacing(const std::shared_ptr<RegistrySession>& session) const
{
    return replace_result_pending_ && replace_target_.lock() == session;
}

void MainWindow::Impl::StartReplace(const search::ReplaceOptions& options, const std::optional<search::Source>& source)
{
    if (settings_.read_only)
    {
        ui::ShowWarning(hwnd_, util::Tr(L"Read only mode is enabled."));
        return;
    }
    if (options.find_text.empty())
    {
        return;
    }

    RegistryNode start;
    if (options.start_node.root)
    {
        start = options.start_node;
    }
    else if (options.start_key.empty() && browse_.current_node())
    {
        start = *browse_.current_node();
    }
    else if (!options.start_key.empty())
    {
        if (!ResolvePathToNode(options.start_key, &start))
        {
            ui::ShowError(hwnd_, util::Tr(L"Starting key path wasn't found."));
            return;
        }
        if (!RestoreScopeSubkey(&start, options.start_node.subkey))
        {
            ui::ShowError(hwnd_, util::Tr(L"Select a starting key first."));
            return;
        }
    }
    else
    {
        ui::ShowError(hwnd_, util::Tr(L"Select a starting key first."));
        return;
    }

    auto base = std::make_shared<const search::Matcher>(search::TextOptions{options.find_text, options.match_case, options.match_whole, options.use_regex});
    if (!base->valid())
    {
        ui::ShowError(hwnd_, search::regex::ErrorText(base->error()));
        return;
    }

    if (replace_result_pending_)
    {
        ui::ShowWarning(hwnd_, util::Tr(L"Replace is already running."));
        return;
    }

    const HWND hwnd = hwnd_;
    const uint64_t started = replace_session_.Start(L"ReplaceThread", [&replace_result = replace_result_, &revision = search_revision_, start, options, base, hwnd, session = std::weak_ptr<RegistrySession>(session_), source](uint64_t generation, std::atomic_bool& cancel) mutable {
        std::unique_ptr<ReplacePayload> payload;
        size_t committed = 0;
        try
        {
            payload = std::make_unique<ReplacePayload>();
            payload->generation = generation;
            payload->session = session;
            payload->source = std::move(source);
            const search::Matcher matcher(*base, &cancel);
            auto apply = [&](const std::wstring& text, std::wstring* updated) {
                const auto status = matcher.Replace(text, options.replace_text, updated);
                if (cancel.load())
                {
                    return DataReplace::kFailed;
                }
                if (status == search::regex::Status::kMatch)
                {
                    return *updated == text ? DataReplace::kUnchanged : DataReplace::kChanged;
                }
                if (status == search::regex::Status::kNoMatch)
                {
                    return DataReplace::kUnchanged;
                }
                if (!options.use_regex)
                {
                    return DataReplace::kRejected;
                }
                ++payload->failures;
                payload->regex_status = status;
                return DataReplace::kFailed;
            };
            auto can_visit = [](const RegistryNode& node) {
                const KeyInspection inspected = RegistryStore::InspectKey(node, false);
                return !inspected.link && !inspected.link_query_failed && !inspected.denied;
            };
            std::vector<RegistryNode> stack;
            const auto committed_write = [&](LONG status) {
                if (status == ERROR_SUCCESS)
                {
                    ++committed;
                    return true;
                }
                payload->changes.pop_back();
                ++payload->failures;
                if (payload->write_error == ERROR_SUCCESS)
                {
                    payload->write_error = status;
                }
                return false;
            };
            std::vector<std::pair<RegistryNode, std::wstring>> key_renames;
            RegistryNode prefix = start;
            size_t end = 0;
            while ((end = start.subkey.find(L'\\', end)) != std::wstring::npos)
            {
                prefix.subkey = start.subkey.substr(0, end++);
                if (!can_visit(prefix))
                {
                    break;
                }
            }
            if (end == std::wstring::npos)
            {
                stack.push_back(start);
            }
            else
            {
                ++payload->failures;
            }

            while (!stack.empty() && !cancel.load())
            {
                RegistryNode node = std::move(stack.back());
                stack.pop_back();
                if (!can_visit(node))
                {
                    ++payload->failures;
                    continue;
                }

                std::vector<RegistryValue> values;
                std::unordered_set<std::wstring> names;
                RegistryStore::KeyEnumResult enum_result;
                auto collect = [&](const ValueInfo& info, const BYTE* data, DWORD data_size) {
                    if (values.empty() && enum_result.info_valid)
                    {
                        values.reserve(enum_result.info.value_count);
                    }
                    if (options.replace_values)
                    {
                        names.insert(win32ui::ToLower(info.name));
                    }
                    RegistryValue value;
                    value.name = info.name;
                    value.type = info.type;
                    if (data_size > 0 && data)
                    {
                        value.data.assign(data, data + data_size);
                    }
                    values.push_back(std::move(value));
                    return !cancel.load();
                };
                const bool listed = RegistryStore::EnumKeyStreaming(node, {.values = true, .data = true, .open_link = true}, &enum_result, collect, {});
                if (!cancel.load() && (!listed || enum_result.error != ERROR_SUCCESS))
                {
                    ++payload->failures;
                }

                for (const auto& value : values)
                {
                    if (cancel.load())
                    {
                        break;
                    }

                    std::wstring current_name = value.name;
                    if (options.replace_values && listed && enum_result.error == ERROR_SUCCESS && !current_name.empty())
                    {
                        std::wstring replaced_name;
                        const auto outcome = apply(current_name, &replaced_name);
                        if (outcome == DataReplace::kRejected || (outcome == DataReplace::kChanged && replaced_name.empty()))
                        {
                            ++payload->rejected;
                        }
                        else if (outcome == DataReplace::kChanged)
                        {
                            // a case-only change collides with the name itself
                            LONG status = win32ui::EqualsInsensitive(replaced_name, current_name) ? ERROR_SUCCESS : MakeUniqueValueName(names, &replaced_name);
                            auto& change = payload->changes.emplace_back();
                            change.undo.type = changes::UndoOperation::Type::kRenameValue;
                            change.undo.node = node;
                            change.undo.name = current_name;
                            change.undo.new_name = replaced_name;
                            change.history = ValueHistoryEntry(L"Rename value " + current_name, current_name, replaced_name, node, replaced_name);
                            bool both_names_left = false;
                            if (status == ERROR_SUCCESS)
                            {
                                status = RegistryStore::RenameValue(node, current_name, replaced_name, &both_names_left);
                            }
                            if (committed_write(status))
                            {
                                names.erase(win32ui::ToLower(current_name));
                                names.insert(win32ui::ToLower(replaced_name));
                                current_name = std::move(replaced_name);
                            }
                            else if (both_names_left)
                            {
                                names.insert(win32ui::ToLower(replaced_name));
                                ++payload->partial_renames;
                            }
                        }
                    }

                    if (!options.replace_data || value.data.empty())
                    {
                        continue;
                    }

                    std::vector<BYTE> new_data;
                    const DataReplace outcome = ReplaceValueData(apply, options, value.type, value.data, &new_data);
                    if (outcome == DataReplace::kRejected)
                    {
                        ++payload->rejected;
                        continue;
                    }
                    if (outcome != DataReplace::kChanged)
                    {
                        continue;
                    }
                    auto& change = payload->changes.emplace_back();
                    change.undo.type = changes::UndoOperation::Type::kModifyValue;
                    change.undo.node = node;
                    change.undo.old_value = value;
                    change.undo.old_value.name = current_name;
                    change.undo.new_value = {current_name, value.type, std::move(new_data)};
                    change.history = ValueHistoryEntry(
                        L"Modify value " + current_name,
                        value_format::Data(value.type, value.data.data(), static_cast<DWORD>(value.data.size())),
                        value_format::Data(value.type, change.undo.new_value.data.data(), static_cast<DWORD>(change.undo.new_value.data.size())),
                        node,
                        current_name,
                        &change.undo.old_value,
                        &change.undo.new_value
                    );
                    RegistryValue latest;
                    if (!RegistryStore::QueryValue(node, current_name, &latest) || latest.type != value.type || latest.data != value.data)
                    {
                        committed_write(ERROR_REVISION_MISMATCH);
                        continue;
                    }
                    committed_write(RegistryStore::SetValue(node, current_name, value.type, change.undo.new_value.data));
                }

                if (options.replace_keys && !node.subkey.empty())
                {
                    const std::wstring leaf = LeafName(node);
                    std::wstring renamed;
                    const auto outcome = apply(leaf, &renamed);
                    if (outcome == DataReplace::kRejected || (outcome == DataReplace::kChanged && (renamed.empty() || renamed.find(L'\\') != std::wstring::npos)))
                    {
                        ++payload->rejected;
                    }
                    else if (outcome == DataReplace::kChanged)
                    {
                        key_renames.emplace_back(node, renamed);
                    }
                }

                if (options.recursive && !cancel.load())
                {
                    RegistryStore::KeyEnumResult children;
                    const auto visit = [&](const std::wstring& name) {
                        stack.push_back(ChildNode(node, name));
                        return !cancel.load();
                    };
                    const bool enumerated = RegistryStore::EnumKeyStreaming(node, {.subkeys = true, .ordered = false, .open_link = true}, &children, {}, visit);
                    if (!cancel.load() && (!enumerated || children.error != ERROR_SUCCESS))
                    {
                        ++payload->failures;
                    }
                }
            }

            std::stable_sort(key_renames.begin(), key_renames.end(), [](const auto& left, const auto& right) {
                return std::count(left.first.subkey.begin(), left.first.subkey.end(), L'\\') >
                       std::count(right.first.subkey.begin(), right.first.subkey.end(), L'\\');
            });
            for (const auto& rename : key_renames)
            {
                if (cancel.load())
                {
                    break;
                }
                const std::wstring leaf = LeafName(rename.first);
                RegistryNode parent = rename.first;
                parent.subkey = registry_path::Parent(rename.first.subkey);
                auto& change = payload->changes.emplace_back();
                change.undo.type = changes::UndoOperation::Type::kRenameKey;
                change.undo.node = parent;
                change.undo.name = leaf;
                change.undo.new_name = rename.second;
                change.history.action = L"Rename key " + leaf;
                change.history.old_data = leaf;
                change.history.new_data = rename.second;
                change.history.SetKey(parent);
                std::unique_lock lock(revision.mutex);
                if (committed_write(RegistryStore::RenameKey(rename.first, rename.second, &payload->temporary_key)))
                {
                    change.revision = ++revision.current;
                }
                if (!payload->temporary_key.empty())
                {
                    break;
                }
            }
        }
        catch (...)
        {
            if (payload)
            {
                payload->changes.resize(committed);
                ++payload->failures;
            }
        }

        if (payload)
        {
            payload->cancelled = cancel.load();
        }
        while (IsWindow(hwnd) && !win32ui::PostPayload(hwnd, frame::message_id::kReplaceReady, static_cast<WPARAM>(generation), payload) && !cancel.load())
        {
            Sleep(50);
        }
        replace_result = std::move(payload);
    });
    if (!started)
    {
        ui::ShowStartError(hwnd_);
        return;
    }
    replace_result_pending_ = true;
    replace_target_ = session_;
    UpdateToolbarStates();
}

void MainWindow::Impl::ApplyReplacePayload(WPARAM wparam, LPARAM lparam)
{
    if (!lparam && replace_session_.IsCurrent(wparam))
    {
        replace_session_.Join();
        replace_result_pending_ = false;
        UpdateToolbarStates();
        ui::ShowError(hwnd_, win32ui::FormatWin32Error(ERROR_OUTOFMEMORY));
        return;
    }
    auto owned = win32ui::TakePayload<ReplacePayload>(lparam);
    if (!owned || !replace_session_.IsCurrent(owned->generation))
    {
        return;
    }
    replace_session_.Join();
    replace_result_pending_ = false;
    CommitReplacePayload(std::move(owned), true);
}

void MainWindow::Impl::CommitReplacePayload(std::unique_ptr<ReplacePayload> payload, bool show_failures)
{
    if (!payload)
    {
        return;
    }
    std::vector<changes::UndoOperation> steps;
    std::vector<HistoryEntry> history;
    const bool renamed_keys = std::any_of(payload->changes.begin(), payload->changes.end(), [](const ReplacePayload::Change& change) {
        return change.undo.type == changes::UndoOperation::Type::kRenameKey;
    });
    steps.reserve(payload->changes.size());
    history.reserve(payload->changes.size());
    const auto session = payload->session.lock();
    for (auto& change : payload->changes)
    {
        steps.push_back(std::move(change.undo));
        history.push_back(std::move(change.history));
    }
    if (payload->source)
    {
        if (session)
        {
            ReconcileSearchOperations({session, 0, {}, *payload->source}, steps, true, payload->changes);
        }
        UpdateComments(steps, *payload->source, true);
    }
    AppendHistoryEntries(std::move(history), payload->source);
    if (session)
    {
        session->undo.Push(std::move(steps));
    }
    UpdateToolbarStates();
    if (session && (!payload->changes.empty() || payload->partial_renames > 0 || !payload->temporary_key.empty()))
    {
        MarkSessionDirty(*session);
    }
    // renamed keys can lie anywhere in the visible tree, not just under selection
    if (renamed_keys || !payload->temporary_key.empty())
    {
        RefreshWholeTree();
    }
    if (browse_.current_node())
    {
        UpdateValueListForNode(browse_.current_node());
    }
    if (show_failures)
    {
        std::wstring summary = util::TrLabel(L"Replaced", std::to_wstring(payload->changes.size()));
        if (payload->failures > 0)
        {
            summary += L", " + util::TrLabel(L"Failed", std::to_wstring(payload->failures));
        }
        if (payload->rejected > 0)
        {
            summary += L", " + util::TrLabel(L"Skipped", std::to_wstring(payload->rejected));
        }
        if (payload->cancelled)
        {
            summary += L" (" + std::wstring(util::Tr(L"cancelled")) + L")";
        }
        SetStatusMessage(summary);
    }
    if (!payload->temporary_key.empty() || (show_failures && (payload->failures > 0 || payload->rejected > 0)))
    {
        std::wstring message = util::TrDetail(L"Replace finished with some failures.", util::TrLabel(L"Replaced", std::to_wstring(payload->changes.size()))) + L"\n" +
                               util::TrLabel(L"Failed", std::to_wstring(payload->failures));
        if (payload->regex_status != search::regex::Status::kNoMatch)
        {
            message += L"\n" + search::regex::StatusText(payload->regex_status);
        }
        if (payload->rejected > 0)
        {
            message += L"\n" + util::TrLabel(L"Skipped", std::to_wstring(payload->rejected));
        }
        if (payload->partial_renames > 0)
        {
            message += L"\n" + util::TrLabel(L"Copied to the new name, the old name couldn't be removed", std::to_wstring(payload->partial_renames));
        }
        if (!payload->temporary_key.empty())
        {
            message += L"\n" + util::TrLabel(L"Temporary name", payload->temporary_key);
        }
        if (payload->write_error != ERROR_SUCCESS)
        {
            message += L"\n" + win32ui::FormatWin32Error(payload->write_error);
        }
        ui::ShowError(hwnd_, message);
    }
}

void MainWindow::Impl::StopReplace()
{
    replace_session_.CancelAndJoin();
    CommitReplacePayload(std::move(replace_result_), false);
    MSG message = {};
    while (PeekMessageW(&message, hwnd_, frame::message_id::kReplaceReady, frame::message_id::kReplaceReady, PM_REMOVE))
    {
        CommitReplacePayload(win32ui::TakePayload<ReplacePayload>(message.lParam), false);
    }
    if (replace_result_pending_)
    {
        replace_result_pending_ = false;
        UpdateToolbarStates();
    }
}

void MainWindow::Impl::CancelSearch(SearchTab* tab)
{
    if (!tab || !tab->run)
    {
        return;
    }
    tab->run.reset();
    tab->pending_changes.clear();
    ApplyViewVisibility();
    UpdateStatus();
}

void MainWindow::Impl::CloseSearchTab(int tab_index)
{
    const int search_index = SearchIndexFromTab(tab_index);
    if (!tab_ || search_index < 0)
    {
        return;
    }
    int count = TabCtrl_GetItemCount(tab_);
    if (tab_index >= count)
    {
        return;
    }
    CancelSearch(&search_tabs_[static_cast<size_t>(search_index)]);

    const int previous_index = TabCtrl_GetCurSel(tab_);

    search_tabs_.erase(search_tabs_.begin() + search_index);
    tabs_.erase(tabs_.begin() + tab_index);
    for (auto& entry : tabs_)
    {
        if (entry.kind == TabEntry::Kind::kSearch && entry.search_index > search_index)
        {
            --entry.search_index;
        }
    }
    SelectTabAfterClose(tab_index, previous_index);
    UpdateTabWidth();
    UpdateSearchResultsView();
    ApplyViewVisibility();
    UpdateStatus();
}

} // namespace regkit
