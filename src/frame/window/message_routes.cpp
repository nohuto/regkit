// Copyright (C) 2026 nohuto
// SPDX-License-Identifier: AGPL-3.0-or-later

#include "frame/window_impl.h"

#include "dialogs/trace_dialog.h"
#include "frame/detail/control_detail.h"
#include "frame/detail/draw_detail.h"
#include "frame/detail/file_detail.h"
#include "frame/sources/source_lists.h"
#include "registry/registry_path.h"
#include "registry/value_format.h"
#include "trace/trace_paths.h"
#include "ui/feedback.h"
#include "win32/translation.h"

#include <win32ui/dialog/dialog_window.h>
#include <win32ui/focus.h>
#include <win32ui/gdi/buffered_paint.h>
#include <win32ui/system/error_text.h>
#include <win32ui/system/paths.h>
#include <win32ui/system/process_token.h>
#include <win32ui/system/single_instance.h>
#include <win32ui/system/strings.h>
#include <win32ui/theme/palette.h>
#include <win32ui/theme/theme.h>
#include <win32ui/window.h>
#include <win32ui/window_metrics.h>

#include <shellapi.h>
#include <windowsx.h>

#include <algorithm>
#include <array>
#include <utility>

namespace regkit
{

using namespace window_detail;

namespace
{

struct HandoffPayload : win32ui::PostedPayload
{
    std::wstring target;
};

bool AcceptHandoffFile(HWND owner, const std::wstring& path)
{
    if (!win32ui::IsProcessPrivileged() || !win32ui::IsUacEnabled())
    {
        return true;
    }
    bool local = win32ui::OnFixedDrive(path);
    DWORD attributes = FILE_ATTRIBUTE_DIRECTORY;
    for (std::wstring component = path; local && component.size() > 3; component.resize(component.find_last_of(L"\\/")))
    {
        const DWORD component_attributes = GetFileAttributesW(component.c_str());
        local = component_attributes != INVALID_FILE_ATTRIBUTES &&
                (component_attributes & FILE_ATTRIBUTE_REPARSE_POINT) == 0;
        attributes = component.size() == path.size() ? component_attributes : attributes;
    }
    if (!local || (attributes & FILE_ATTRIBUTE_DIRECTORY) != 0)
    {
        ui::ShowWarning(
            owner,
            util::Tr(L"RegKit is running with elevated rights and only opens local files handed to it by another instance.")
        );
        return false;
    }
    return ui::PromptKeyChoice(owner, util::Tr(L"Another RegKit instance asked this elevated window to open a .reg file.\n\nOpen it?"), path, util::Tr(L"Open .reg File"), util::Tr(L"Open"), L"", util::Tr(L"Cancel")) == IDYES;
}

}

bool MainWindow::Impl::HasUnsavedChanges() const
{
    const auto pending = replace_result_pending_ ? replace_target_.lock() : nullptr;
    return std::ranges::any_of(tabs_, [&](const TabEntry& tab) {
        return tab.reg_file_dirty || (tab.session && tab.session->offline_dirty) ||
               (pending && tab.session == pending && (tab.kind == TabEntry::Kind::kRegFile || pending->mode == RegistryMode::kOffline));
    });
}

LRESULT MainWindow::Impl::HandleMessage(UINT message, WPARAM wparam, LPARAM lparam)
{
    PostFileErrors();
    if (close_.phase == ClosePhase::kSetup && !updates_.SetupRunning())
    {
        FinishHandover();
    }
    static constexpr std::array handlers = {
        &Impl::HandleLifecycleMessage,
        &Impl::HandleBrowseMessage,
        &Impl::HandleAppearanceMessage,
        &Impl::HandleExternalMessage,
        &Impl::HandleSearchWorkerMessage,
        &Impl::HandleLoadWorkerMessage,
        &Impl::HandleRegFileWorkerMessage,
        &Impl::HandleTraceWorkerMessage,
        &Impl::HandleDefaultWorkerMessage,
        &Impl::HandleValueWorkerMessage,
    };
    std::optional<LRESULT> result;
    for (const auto handler : handlers)
    {
        result = (this->*handler)(message, wparam, lparam);
        if (result)
        {
            break;
        }
    }
    if (shutdown_blocked_ && (message == WM_ENDSESSION || message == WM_DESTROY ||
                              (message == WM_QUERYENDSESSION ? result == TRUE : !HasUnsavedChanges())))
    {
        ShutdownBlockReasonDestroy(hwnd_);
        shutdown_blocked_ = false;
    }
    return result ? *result : DefWindowProcW(hwnd_, message, wparam, lparam);
}

std::optional<LRESULT> MainWindow::Impl::HandleLifecycleMessage(UINT message, WPARAM wparam, LPARAM lparam)
{
    switch (message)
    {
    case WM_CREATE:
        return OnCreate() ? 0 : -1;
    case WM_DESTROY:
        OnDestroy();
        PostQuitMessage(0);
        return 0;
    case WM_NCDESTROY:
        ReleaseDrawingResources();
        return std::nullopt;
    case WM_NCPAINT:
    case WM_NCACTIVATE:
        {
            LRESULT result = DefWindowProcW(hwnd_, message, wparam, lparam);
            menu_bar_.PaintSeparator();
            return result;
        }
    case WM_GETMINMAXINFO:
        {
            auto* info = reinterpret_cast<MINMAXINFO*>(lparam);
            if (info)
            {
                const UINT dpi = win32ui::DpiForWindow(hwnd_);
                win32ui::RaiseMinTrackSize(hwnd_, info, {400, 200}, dpi, false);
                RECT window = {};
                if (content_rect_.right > 0 && GetWindowRect(hwnd_, &window))
                {
                    int panels = TextRowHeight(kPanelHeaderHeight);
                    if (settings_.show_history && !settings_.simple_mode && !IsSearchTabSelected())
                    {
                        panels += MinimumHistoryHeight(dpi) + win32ui::Scale(kHistoryGap + kHistorySplitterHeight, dpi);
                    }
                    const int chrome = (window.bottom - window.top) - (content_rect_.bottom - content_rect_.top);
                    info->ptMinTrackSize.y = std::max<LONG>(info->ptMinTrackSize.y, chrome + panels);
                }
            }
            return 0;
        }
    case WM_SIZE:
        LayoutControls(LOWORD(lparam), HIWORD(lparam));
        return 0;
    case frame::message_id::kDpiChanged:
        win32ui::ApplySuggestedRect(hwnd_, reinterpret_cast<const RECT*>(lparam));
        // font changes lay out the frame using the toolbar size
        ReloadThemeIcons();
        UpdateUIFont();
        return 0;
    case WM_ACTIVATE:
        if (const HWND last = win32ui::ActivationFocus(hwnd_, wparam, &last_focus_))
        {
            FocusPane(last);
            return 0;
        }
        if (LOWORD(wparam) == WA_ACTIVE && browse_.tree().hwnd())
        {
            if (last_focus_)
            {
                break;
            }
            int sel = TabCtrl_GetCurSel(tab_);
            if (sel >= 0 && static_cast<size_t>(sel) < tabs_.size() &&
                tabs_[static_cast<size_t>(sel)].kind == TabEntry::Kind::kRegistry)
            {
                SetFocus(browse_.tree().hwnd());
            }
        }
        break;
    case WM_CLOSE:
        OnClose();
        return 0;
    case WM_SETCURSOR:
        if (compare_session_.running() && LOWORD(lparam) == HTCLIENT)
        {
            SetCursor(LoadCursorW(nullptr, IDC_APPSTARTING));
            return TRUE;
        }
        return std::nullopt;
    case WM_QUERYENDSESSION:
        if ((lparam & ENDSESSION_CLOSEAPP) == 0 && HasUnsavedChanges())
        {
            if (!shutdown_blocked_)
            {
                shutdown_blocked_ = ShutdownBlockReasonCreate(hwnd_, util::Tr(L"Unsaved Changes")) != FALSE;
            }
            return FALSE;
        }
        return TRUE;
    case WM_ENDSESSION:
        if (!wparam)
        {
            return 0;
        }
        if (lparam & ENDSESSION_CLOSEAPP)
        {
            if (!updates_.SetupRunning())
            {
                return 0;
            }
            close_.action = std::max(close_.action, CloseAction::kRestart);
        }
        else
        {
            SaveSettings(false);
        }
        close_.phase = ClosePhase::kSealed;
        DestroyWindow(hwnd_);
        return 0;
    default:
        return std::nullopt;
    }
    return std::nullopt;
}

MainWindow::Impl::SearchTab* MainWindow::Impl::SearchTabByGeneration(uint64_t generation)
{
    const auto found = std::ranges::find_if(search_tabs_, [generation](const SearchTab& tab) {
        return tab.run && tab.generation == generation;
    });
    return found == search_tabs_.end() ? nullptr : &*found;
}

MainWindow::Impl::SearchTab* MainWindow::Impl::ShownSearchTab()
{
    const int index = tab_ ? SearchIndexFromTab(TabCtrl_GetCurSel(tab_)) : -1;
    return index >= 0 ? &search_tabs_[static_cast<size_t>(index)] : nullptr;
}

void MainWindow::Impl::SearchTab::AppendBatch(search::ResultBatch&& rows)
{
    for (auto& row : rows)
    {
        row.row_id = next_row_id++;
    }
    results.insert(results.end(), std::make_move_iterator(rows.begin()), std::make_move_iterator(rows.end()));
    sort_dirty = true;
}

void MainWindow::Impl::FinishSearch(SearchTab* tab)
{
    tab->run->session.Join();
    for (auto& batch : tab->run->batches)
    {
        tab->AppendBatch(std::move(batch));
    }
    tab->incomplete = tab->run->incomplete;
    tab->duration_ms = std::max<uint64_t>(GetTickCount64() - tab->run->start_tick, 1);
    tab->run.reset();
    if (tab->sort_dirty)
    {
        SortSearchTabResults(tab);
    }
    if (ShownSearchTab() == tab)
    {
        search_last_refresh_tick_ = GetTickCount64();
        UpdateSearchResultsView();
    }
    ApplyViewVisibility();
    UpdateStatus();
}

std::optional<LRESULT> MainWindow::Impl::HandleSearchWorkerMessage(UINT message, WPARAM wparam, LPARAM lparam)
{
    switch (message)
    {
    case frame::message_id::kSearchResults:
        {
            SearchTab* tab = SearchTabByGeneration(static_cast<uint64_t>(wparam));
            if (!tab)
            {
                return 0;
            }
            SearchRun& run = *tab->run;
            run.posted.store(false);
            const uint64_t start_tick = GetTickCount64();
            bool appended = false;
            bool more_pending = false;
            bool producer_done = false;
            for (;;)
            {
                std::vector<search::Result> rows;
                {
                    std::lock_guard<std::mutex> lock(run.mutex);
                    producer_done = run.producer_done;
                    if (run.batches.empty())
                    {
                        break;
                    }
                    rows = std::move(run.batches.front());
                    run.batches.pop_front();
                    run.pending_rows -= rows.size();
                    more_pending = !run.batches.empty();
                }
                run.space.notify_all();
                tab->AppendBatch(std::move(rows));
                appended = true;
                if (more_pending && GetTickCount64() - start_tick >= kSearchResultsMaxMs)
                {
                    if (run.posted.exchange(true) || PostMessageW(hwnd_, frame::message_id::kSearchResults, wparam, 0))
                    {
                        break;
                    }
                    run.posted.store(false);
                }
            }
            if (appended && ShownSearchTab() == tab)
            {
                const uint64_t now = GetTickCount64();
                if (now - search_last_refresh_tick_ >= kSearchResultsRefreshMs)
                {
                    search_last_refresh_tick_ = now;
                    UpdateSearchResultsView();
                    UpdateStatus();
                }
            }
            if (!more_pending && producer_done)
            {
                FinishSearch(tab);
            }
            return 0;
        }
    case frame::message_id::kSearchPreviewRequest:
        {
            search_preview_request_posted_ = false;
            if (!search_results_list_)
            {
                return 0;
            }
            const int top = ListView_GetTopIndex(search_results_list_);
            const int page = ListView_GetCountPerPage(search_results_list_);
            const int count = ListView_GetItemCount(search_results_list_);
            QueueSearchPreviews(std::max(0, top), std::min(count - 1, top + std::max(page, 1)));
            return 0;
        }
    case frame::message_id::kSearchPreviewReady:
        {
            auto owned = win32ui::TakePayload<SearchPreviewPayload>(lparam);
            if (!owned)
            {
                return 0;
            }
            const auto found = std::find_if(search_tabs_.begin(), search_tabs_.end(), [&](const SearchTab& tab) { return tab.generation == owned->generation; });
            if (found == search_tabs_.end())
            {
                return 0;
            }
            SearchTab& tab = *found;
            int first = -1;
            int last = -1;
            for (auto& item : owned->items)
            {
                int index = -1;
                if (item.index >= 0 && static_cast<size_t>(item.index) < tab.results.size() &&
                    tab.results[static_cast<size_t>(item.index)].row_id == item.row_id)
                {
                    index = item.index;
                }
                else
                {
                    const auto match = std::ranges::find(tab.results, item.row_id, &search::Result::row_id);
                    if (match != tab.results.end())
                    {
                        index = static_cast<int>(match - tab.results.begin());
                    }
                }
                if (index < 0)
                {
                    continue;
                }
                search::Result& row = tab.results[static_cast<size_t>(index)];
                row.data_text = std::move(item.preview);
                row.type = item.type;
                row.data_size = item.data_size;
                row.data_state = search::DataState::kLoaded;
                first = first < 0 ? index : std::min(first, index);
                last = std::max(last, index);
            }
            if (first >= 0 && search_results_list_ && ShownSearchTab() == &tab)
            {
                ListView_RedrawItems(search_results_list_, first, last);
            }
            return 0;
        }
    case frame::message_id::kSearchSortReady:
        {
            auto owned = win32ui::TakePayload<SearchSortPayload>(lparam);
            if (!owned)
            {
                return 0;
            }
            const auto found = std::find_if(search_tabs_.begin(), search_tabs_.end(), [&](const SearchTab& tab) { return tab.generation == owned->generation; });
            if (found == search_tabs_.end() || found->results.size() != owned->rows.size() || found->sort_revision != owned->sort_revision)
            {
                return 0;
            }
            ApplySortedSearchRows(&*found, std::move(owned->rows), ShownSearchTab() == &*found);
            return 0;
        }
    case frame::message_id::kSearchTabLoadReady:
        ApplySearchTabLoad(win32ui::TakePayload<SearchTabLoadPayload>(lparam));
        return 0;
    case frame::message_id::kSearchProgress:
        if (SearchTab* tab = SearchTabByGeneration(static_cast<uint64_t>(wparam)))
        {
            tab->run->progress_posted.store(false);
            if (ShownSearchTab() == tab)
            {
                UpdateStatus();
            }
        }
        return 0;
    case frame::message_id::kSearchFailed:
        if (SearchTab* tab = SearchTabByGeneration(static_cast<uint64_t>(wparam)))
        {
            CancelSearch(tab);
            const std::wstring detail = search::regex::StatusText(static_cast<search::regex::Status>(lparam));
            ui::ShowError(hwnd_, detail.empty() ? std::wstring(util::Tr(L"The find text isn't a valid regular expression.")) : detail);
        }
        return 0;
    case frame::message_id::kReplaceReady:
        if (!lparam && replace_session_.IsCurrent(wparam))
        {
            replace_session_.Join();
            replace_result_pending_ = false;
            ui::ShowError(hwnd_, win32ui::FormatWin32Error(ERROR_OUTOFMEMORY));
            return 0;
        }
        ApplyReplacePayload(win32ui::TakePayload<ReplacePayload>(lparam));
        return 0;
    case frame::message_id::kCompareReady:
        if (!lparam && compare_session_.IsCurrent(wparam))
        {
            compare_session_.Join();
            SetStatusMessage(L"");
            ui::ShowError(hwnd_, util::Tr(L"Registry comparison failed."));
            return 0;
        }
        ApplyComparePayload(win32ui::TakePayload<ComparePayload>(lparam));
        return 0;
    default:
        return std::nullopt;
    }
}

std::optional<LRESULT> MainWindow::Impl::HandleLoadWorkerMessage(UINT message, WPARAM wparam, LPARAM lparam)
{
    auto apply = [&]<typename Active>(std::vector<Active>& active, auto& sessions, win32ui::Session& worker) {
        auto loaded = win32ui::TakePayload<SourceLoadPayload<Active>>(lparam);
        if (!loaded || !worker.IsCurrent(loaded->generation))
        {
            return;
        }
        worker.Join();
        for (const auto& [path, reason] : loaded->file_errors)
        {
            ReportFileError(path, reason);
        }
        if (loaded->previous)
        {
            if (!loaded->file_errors.empty())
            {
                return;
            }
            for (const auto& old : *loaded->previous)
            {
                if (!std::erase_if(active, [&](const auto& entry) { return entry.data == old.data; }))
                {
                    std::erase_if(loaded->sources, [&](const auto& entry) { return win32ui::EqualsInsensitive(entry.source_path, old.source_path); });
                    continue;
                }
                if (auto it = sessions.find(win32ui::ToLower(old.source_path)); it != sessions.end())
                {
                    it->second->work.CancelAndJoin();
                    sessions.erase(it);
                }
            }
        }
        for (auto& added : active)
        {
            ActivateSource(loaded->sources, std::move(added));
        }
        const bool save = loaded->previous || !active.empty();
        active = std::move(loaded->sources);
        if (save)
        {
            if (message == frame::message_id::kTraceLoadReady)
            {
                SaveActiveTraces();
                if (loaded->previous)
                {
                    SaveTraceSettings();
                }
            }
            else
            {
                SaveActiveDefaults();
            }
        }
        if (message == frame::message_id::kTraceLoadReady)
        {
            RefreshTreeSelection();
        }
        UpdateValueListForNode(browse_.current_node());
        if (loaded->previous)
        {
            SaveSettings();
        }
    };
    switch (message)
    {
    case frame::message_id::kLoadTraces:
        StartTraceLoadWorker();
        return 0;
    case frame::message_id::kLoadDefaults:
        StartDefaultLoadWorker();
        return 0;
    case frame::message_id::kTraceLoadReady:
        apply(active_traces_, trace_parse_sessions_, trace_load_session_);
        return 0;
    case frame::message_id::kDefaultLoadReady:
        apply(active_defaults_, default_parse_sessions_, default_load_session_);
        return 0;
    case frame::message_id::kDeferredStartup:
        RunDeferredStartup(static_cast<int>(wparam));
        return 0;
    case frame::message_id::kStartupCacheReady:
        ApplyStartupCachePayload(win32ui::TakePayload<StartupCachePayload>(lparam));
        return 0;
    case frame::message_id::kShowFileErrors:
        ShowFileErrors();
        return 0;
    case frame::message_id::kUpdateCheckReady:
        {
            updates_.Apply(win32ui::TakePayload<frame::UpdateCheckPayload>(lparam).get());
            // a second close request could repeat a vetoed prompt
            if (updates_.SetupPending() && close_.action == CloseAction::kNone)
            {
                SendMessageW(hwnd_, WM_CLOSE, 0, 0);
            }
            return 0;
        }
    default:
        return std::nullopt;
    }
}

std::optional<LRESULT> MainWindow::Impl::HandleRegFileWorkerMessage(UINT message, WPARAM, LPARAM lparam)
{
    if (message != frame::message_id::kRegFileLoadReady)
    {
        return std::nullopt;
    }
    auto owned = win32ui::TakePayload<RegFileParsePayload>(lparam);
    if (!owned)
    {
        return 0;
    }
    auto session_it = reg_file_parse_sessions_.find(owned->source_lower);
    if (session_it == reg_file_parse_sessions_.end())
    {
        return 0;
    }
    if (!session_it->second || !session_it->second->work.IsCurrent(owned->generation))
    {
        return 0;
    }
    auto session = std::move(session_it->second);
    session->work.Join();
    reg_file_parse_sessions_.erase(session_it);

    const auto tab = std::ranges::find_if(tabs_, [&](const TabEntry& entry) {
        return entry.kind == TabEntry::Kind::kRegFile && entry.reg_file_session_key == owned->source_lower;
    });
    if (tab == tabs_.end())
    {
        return 0;
    }
    const int tab_index = static_cast<int>(tab - tabs_.begin());
    TabEntry& entry = *tab;
    entry.reg_file_loading = false;
    if (!owned->error.empty())
    {
        ui::ShowError(hwnd_, owned->error);
        UpdateStatus();
        return 0;
    }
    if (entry.reg_file_dirty)
    {
        UpdateStatus();
        return 0;
    }

    ReleaseRegFileRoots(&entry);
    std::vector<TabEntry::RegFileRoot> roots;
    roots.reserve(owned->roots.size());
    for (auto& parsed : owned->roots)
    {
        TabEntry::RegFileRoot root;
        root.data = std::move(parsed);
        root.root = RegistryStore::RegisterVirtualRoot(root.data);
        if (root.root)
        {
            roots.push_back(std::move(root));
        }
    }
    entry.reg_file_roots = std::move(roots);
    if (!session->selected_path.empty() && !entry.reg_file_roots.empty())
    {
        entry.selected_path = std::move(session->selected_path);
        entry.selected_values = std::move(session->selected_values);
        entry.value_top_index = 0;
    }
    entry.reg_file_dirty = false;
    if (tab_ && TabCtrl_GetCurSel(tab_) == tab_index)
    {
        SyncRegFileTabSelection();
        ApplyViewVisibility();
        UpdateStatus();
    }
    return 0;
}

std::optional<LRESULT> MainWindow::Impl::HandleTraceWorkerMessage(UINT message, WPARAM, LPARAM lparam)
{
    if (message != frame::message_id::kTraceParseBatch)
    {
        return std::nullopt;
    }
    auto owned = win32ui::TakePayload<ParseBatch>(lparam);
    if (!owned)
    {
        return 0;
    }
    auto it = trace_parse_sessions_.find(owned->source_lower);
    if (it == trace_parse_sessions_.end())
    {
        return 0;
    }
    TraceParseSession* session = it->second.get();
    if (!session || !session->work.IsCurrent(owned->generation))
    {
        return 0;
    }
    const auto* node = browse_.current_node();
    const bool touches_current = node && owned->affected_keys.contains(trace::LookupPathLower(SourceLookupPath(*node), true));
    if (session->dialog && IsWindow(session->dialog) && !owned->entries.empty())
    {
        TraceDialogPostEntries(session->dialog, std::move(owned->entries));
    }
    if (session->added_to_active && touches_current && browse_.current_node())
    {
        uint64_t now = GetTickCount64();
        if (now - last_trace_refresh_tick_ >= 100)
        {
            last_trace_refresh_tick_ = now;
            UpdateValueListForNode(browse_.current_node());
        }
    }
    if (!owned->affected_keys.empty())
    {
        return 0;
    }
    session->work.Join();
    const HWND dialog = session->dialog;
    const bool active = session->added_to_active;
    if (!owned->error.empty())
    {
        if (active)
        {
            std::erase_if(active_traces_, [&](const ActiveTrace& trace) { return trace.data == session->data; });
        }
        trace_parse_sessions_.erase(it);
        ui::ShowError(IsWindow(dialog) ? dialog : hwnd_, owned->error);
        if (IsWindow(dialog))
        {
            win32ui::EndDialogWindow(dialog, IDCANCEL);
        }
        if (active)
        {
            SaveActiveTraces();
            SaveTraceSettings();
            RefreshTreeSelection();
            UpdateValueListForNode(browse_.current_node());
            SaveSettings();
        }
        return 0;
    }
    session->parsing_done = true;
    if (active)
    {
        const auto source = std::ranges::find(active_traces_, session->data, &ActiveTrace::data);
        if (source != active_traces_.end())
        {
            auto selection = std::make_shared<trace::Selection>(*source->selection);
            trace::NormalizeSelection(*source->data, selection.get());
            source->selection = std::move(selection);
        }
        trace_parse_sessions_.erase(it);
        if (browse_.current_node())
        {
            UpdateValueListForNode(browse_.current_node());
        }
    }
    else if (IsWindow(dialog))
    {
        TraceDialogPostDone(dialog);
    }
    return 0;
}

std::optional<LRESULT> MainWindow::Impl::HandleDefaultWorkerMessage(UINT message, WPARAM, LPARAM lparam)
{
    if (message != frame::message_id::kDefaultParseBatch)
    {
        return std::nullopt;
    }
    auto owned = win32ui::TakePayload<ParseBatch>(lparam);
    if (!owned)
    {
        return 0;
    }
    auto it = default_parse_sessions_.find(owned->source_lower);
    if (it == default_parse_sessions_.end())
    {
        return 0;
    }
    DefaultParseSession* session = it->second.get();
    if (!session || !session->work.IsCurrent(owned->generation))
    {
        return 0;
    }
    const auto* node = browse_.current_node();
    const bool touches_current = node && owned->affected_keys.contains(trace::LookupPathLower(SourceLookupPath(*node), false));
    if (session->dialog && IsWindow(session->dialog) && !owned->entries.empty())
    {
        TraceDialogPostEntries(session->dialog, std::move(owned->entries));
    }
    if (session->added_to_active && touches_current && browse_.current_node())
    {
        uint64_t now = GetTickCount64();
        if (now - last_default_refresh_tick_ >= 100)
        {
            last_default_refresh_tick_ = now;
            UpdateValueListForNode(browse_.current_node());
        }
    }
    if (!owned->affected_keys.empty())
    {
        return 0;
    }
    session->work.Join();
    const HWND dialog = session->dialog;
    const bool active = session->added_to_active;
    if (!owned->error.empty())
    {
        if (active)
        {
            std::erase_if(active_defaults_, [&](const ActiveDefault& source) { return source.data == session->data; });
        }
        default_parse_sessions_.erase(it);
        ui::ShowError(IsWindow(dialog) ? dialog : hwnd_, owned->error);
        if (IsWindow(dialog))
        {
            win32ui::EndDialogWindow(dialog, IDCANCEL);
        }
        if (active)
        {
            SaveActiveDefaults();
            UpdateValueListForNode(browse_.current_node());
            SaveSettings();
        }
        return 0;
    }
    session->parsing_done = true;
    if (active)
    {
        default_parse_sessions_.erase(it);
        if (browse_.current_node())
        {
            UpdateValueListForNode(browse_.current_node());
        }
    }
    else if (IsWindow(dialog))
    {
        TraceDialogPostDone(dialog);
    }
    return 0;
}

std::optional<LRESULT> MainWindow::Impl::HandleValueWorkerMessage(UINT message, WPARAM, LPARAM lparam)
{
    switch (message)
    {
    case frame::message_id::kValuePreviewRequest:
        {
            value_preview_request_posted_ = false;
            HWND list = browse_.values().hwnd();
            if (!list)
            {
                return 0;
            }
            const int top = ListView_GetTopIndex(list);
            const int page = ListView_GetCountPerPage(list);
            const int count = ListView_GetItemCount(list);
            QueueValuePreviews(std::max(0, top), std::min(count - 1, top + std::max(page, 1)));
            return 0;
        }
    case frame::message_id::kValuePreviewReady:
        {
            auto owned = win32ui::TakePayload<ValuePreviewPayload>(lparam);
            if (!owned || owned->generation != value_list_generation_.load())
            {
                return 0;
            }
            int first = -1;
            int last = -1;
            for (const auto& item : owned->items)
            {
                int index = item.index;
                ListRow* row = browse_.values().MutableRowAt(index);
                if (!row || row->kind != rowkind::kValue || row->simulated || row->extra != item.name)
                {
                    row = nullptr;
                    const int count = static_cast<int>(browse_.values().RowCount());
                    for (int i = 0; i < count; ++i)
                    {
                        ListRow* candidate = browse_.values().MutableRowAt(i);
                        if (candidate && candidate->kind == rowkind::kValue && !candidate->simulated && candidate->extra == item.name)
                        {
                            row = candidate;
                            index = i;
                            break;
                        }
                    }
                }
                if (!row)
                {
                    continue;
                }
                row->data = item.preview;
                row->value_type = item.type;
                row->value_data_size = item.size;
                row->type = value_format::TypeName(item.type);
                row->size = std::to_wstring(item.size);
                row->data_ready = true;
                row->data_preview = item.size > kValuePreviewBytes || item.preview.size() >= kValuePreviewLimit;
                browse_.values().InvalidateFilterCache(row);
                first = first < 0 ? index : std::min(first, index);
                last = std::max(last, index);
            }
            browse_.values().RefreshFilter();
            if (first >= 0 && browse_.values().hwnd())
            {
                ListView_RedrawItems(browse_.values().hwnd(), first, last);
            }
            return 0;
        }
    case frame::message_id::kValueListReady:
        {
            auto owned = win32ui::TakePayload<ValueListPayload>(lparam);
            if (!owned || owned->generation != value_list_generation_.load())
            {
                return 0;
            }
            HWND list_hwnd = browse_.values().hwnd();
            const bool merge = owned->generation == merge_value_list_generation_ && browse_.current_node();
            if (list_hwnd && !merge)
            {
                SendMessageW(list_hwnd, WM_SETREDRAW, FALSE, 0);
            }
            bool merged = false;
            if (merge)
            {
                ApplyValueComments(&owned->rows);
                merged = browse_.values().MergeRows(std::move(owned->rows));
            }
            else
            {
                browse_.values().SetRows(std::move(owned->rows));
            }
            if (!merged)
            {
                RefreshValueListComments();
            }
            current_key_count_ = owned->key_count;
            current_value_count_ = owned->value_count;
            value_list_error_ = owned->error;
            if (!merged && list_hwnd && !jump_ui_batch_active_)
            {
                SendMessageW(list_hwnd, WM_SETREDRAW, TRUE, 0);
                RedrawWindow(list_hwnd, nullptr, nullptr, RDW_INVALIDATE | RDW_NOERASE);
            }
            FinishValueListLoad(owned->error == ERROR_SUCCESS);
            UpdateStatus();
            StartPendingValueListRename();
            if (!merge && !retained_value_key_path_.empty() && browse_.current_node() &&
                win32ui::EqualsInsensitive(registry_path::Build(*browse_.current_node()), retained_value_key_path_) &&
                !browse_.SelectValue(retained_value_name_, retained_value_link_) && !retained_value_link_)
            {
                SelectListRowAtIndex(browse_.values().hwnd(), retained_value_index_);
            }
            retained_value_name_.clear();
            retained_value_link_ = false;
            retained_value_key_path_.clear();
            retained_value_index_ = -1;
            if (!pending_value_selection_key_.empty() && browse_.current_node() &&
                win32ui::EqualsInsensitive(registry_path::Build(*browse_.current_node()), pending_value_selection_key_))
            {
                RestoreValueSelection();
            }
            if (auto pending = std::exchange(pending_value_, std::nullopt); pending && browse_.current_node())
            {
                if (browse_.SelectValue(pending->name) && pending->command != 0)
                {
                    FocusPane(browse_.values().hwnd());
                    HandleMenuCommand(pending->command);
                }
            }
            return 0;
        }
    default:
        return std::nullopt;
    }
}

std::optional<LRESULT> MainWindow::Impl::HandleExternalMessage(UINT message, WPARAM wparam, LPARAM lparam)
{
    switch (message)
    {
    case WM_DROPFILES:
        {
            win32ui::UniqueNative<HDROP, DragFinish> drop(reinterpret_cast<HDROP>(wparam));
            UINT count = DragQueryFileW(drop.get(), 0xFFFFFFFF, nullptr, 0);
            std::vector<std::wstring> reg_paths;
            std::wstring offline_candidate;
            for (UINT index = 0; index < count; ++index)
            {
                UINT path_len = DragQueryFileW(drop.get(), index, nullptr, 0);
                if (path_len == 0)
                {
                    continue;
                }
                std::wstring path(path_len + 1, L'\0');
                if (DragQueryFileW(drop.get(), index, path.data(), static_cast<UINT>(path.size())) == 0)
                {
                    continue;
                }
                path.resize(path_len);
                if (win32ui::HasFileExtension(path, L".reg"))
                {
                    reg_paths.push_back(path);
                }
                else if (offline_candidate.empty())
                {
                    offline_candidate = path;
                }
            }
            drop.reset();
            for (const auto& path : reg_paths)
            {
                OpenRegFileTab(path);
            }
            if (!offline_candidate.empty())
            {
                LoadOfflineRegistryFromPath(offline_candidate, true);
            }
            return 0;
        }
    case frame::message_id::kTreeRedraw:
        FlushTreeRedraw();
        return 0;
    case frame::message_id::kStatusUpdate:
        status_update_pending_ = false;
        UpdateStatus();
        return 0;
    case frame::message_id::kRegistryChanged:
        if (settings_.auto_refresh && wparam == static_cast<WPARAM>(key_watcher_.generation()))
        {
            const ULONGLONG elapsed = GetTickCount64() - auto_refresh_tick_;
            auto_refresh_timer_ = kAutoRefreshTimerId + wparam % (UINTPTR_MAX - kAutoRefreshTimerId);
            if (!SetTimer(hwnd_, auto_refresh_timer_, elapsed >= 750 ? 250 : static_cast<UINT>(1000 - elapsed), nullptr))
            {
                ApplyAutoRefresh();
            }
        }
        return 0;
    case WM_TIMER:
        if (auto_refresh_timer_ && wparam == auto_refresh_timer_ && settings_.auto_refresh)
        {
            ApplyAutoRefresh();
            return 0;
        }
        if (wparam == kCompatJumpTimerId)
        {
            FlushExternalNavigation();
            return 0;
        }
        if (wparam == kTreeStateTimerId)
        {
            KillTimer(hwnd_, kTreeStateTimerId);
            CaptureTreeStateNow();
            return 0;
        }
        break;
    case WM_COPYDATA:
        {
            ULONG_PTR id = 0;
            auto payload = std::make_unique<HandoffPayload>();
            // defer file access so the sender can return promptly
            if (close_.phase >= ClosePhase::kSealed || InstanceName().empty() || !GetPropW(hwnd_, InstanceName().c_str()) ||
                !win32ui::ReadInstanceText(wparam, lparam, kExternalMessageMaxBytes / sizeof(wchar_t) - 1, &id, &payload->target) ||
                (id != kExternalJumpCopyDataId && id != kEditRegFileCopyDataId))
            {
                return 0;
            }
            return win32ui::PostPayload(hwnd_, frame::message_id::kExternalHandoff, id, payload) ? TRUE : 0;
        }
    case frame::message_id::kExternalHandoff:
        {
            const std::unique_ptr<HandoffPayload> payload = win32ui::TakePayload<HandoffPayload>(lparam);
            const std::wstring& target = payload->target;
            const bool outer = close_.phase == ClosePhase::kIdle;
            if (outer)
            {
                close_.phase = ClosePhase::kOpening;
            }
            win32ui::BringToFront(hwnd_);
            if (wparam == kEditRegFileCopyDataId)
            {
                if (AcceptHandoffFile(hwnd_, target))
                {
                    OpenFile(target);
                }
            }
            else
            {
                if (!deferred_startup_complete_)
                {
                    QueueExternalJump(target);
                }
                else if (!NavigateToExternalJump(target))
                {
                    ui::ShowWarning(hwnd_, util::TrDetail(L"Registry path not found.", target));
                }
                FocusAddressBarForExternalJump(true);
            }
            if (outer)
            {
                const bool deferred = close_.phase == ClosePhase::kDeferred;
                close_.phase = ClosePhase::kIdle;
                if (deferred)
                {
                    OnClose();
                }
            }
            return 0;
        }
    case WM_SETFOCUS:
        if (last_focus_ && IsWindow(last_focus_) && IsChild(hwnd_, last_focus_) && IsWindowVisible(last_focus_) &&
            IsWindowEnabled(last_focus_))
        {
            FocusPane(last_focus_);
            return 0;
        }
        break;
    case frame::message_id::kFocusAddressBar:
        FocusAddressBarForExternalJump(false);
        return 0;
    case frame::message_id::kRetryRename:
        {
            const HWND control = reinterpret_cast<HWND>(wparam);
            HWND edit = nullptr;
            if (control == browse_.tree().hwnd())
            {
                const HTREEITEM item = TreeView_GetSelection(control);
                const RegistryNode* node = item ? browse_.tree().NodeFromItem(item) : nullptr;
                if (node && SameNode(*node, retry_rename_key_))
                {
                    SetFocus(control);
                    edit = TreeView_EditLabel(control, item);
                }
            }
            else if (control == browse_.values().hwnd())
            {
                StartPendingValueListRename();
                edit = ListView_GetEditControl(control);
            }
            if (edit)
            {
                SetWindowTextW(edit, retry_rename_text_.c_str());
                SendMessageW(edit, EM_SETSEL, 0, -1);
            }
            retry_rename_text_.clear();
            return 0;
        }
    default:
        return std::nullopt;
    }
    return std::nullopt;
}

std::optional<LRESULT> MainWindow::Impl::HandleAppearanceMessage(UINT message, WPARAM wparam, LPARAM lparam)
{
    switch (message)
    {
    case WM_ERASEBKGND:
    case WM_PAINT:
    case WM_PRINTCLIENT:
        return win32ui::HandleFillPaint(hwnd_, message, wparam, win32ui::ThemeBrush(win32ui::ThemeFill::kBackground));
    case WM_SETTINGCHANGE:
    case WM_SYSCOLORCHANGE:
    case WM_THEMECHANGED:
        // applying the theme can send another theme change
        if (!applying_theme_ && win32ui::ThemeMessage(message, lparam))
        {
            ApplySystemTheme();
        }
        if (message == WM_SETTINGCHANGE && wparam == SPI_SETNONCLIENTMETRICS)
        {
            UpdateUIFont();
        }
        return 0;
    case WM_CTLCOLORSTATIC:
        {
            HDC hdc = reinterpret_cast<HDC>(wparam);
            HWND target = reinterpret_cast<HWND>(lparam);
            const win32ui::ThemeColors& colors = win32ui::CurrentThemeColors();
            COLORREF background = colors.panel;
            HBRUSH brush = win32ui::ThemeBrush(win32ui::ThemeFill::kPanel);
            if (target == history_label_ || target == tree_header_)
            {
                background = colors.header;
                brush = win32ui::ThemeBrush(win32ui::ThemeFill::kHeader);
            }
            SetTextColor(hdc, colors.text);
            SetBkColor(hdc, background);
            return reinterpret_cast<LRESULT>(brush);
        }
    case WM_INITMENUPOPUP:
        if (!HIWORD(lparam))
        {
            UpdateMenuState(reinterpret_cast<HMENU>(wparam));
        }
        return 0;
    case WM_CTLCOLOREDIT:
        {
            return reinterpret_cast<LRESULT>(win32ui::ThemeControlColor(message, reinterpret_cast<HDC>(wparam), reinterpret_cast<HWND>(lparam)));
        }
    case WM_DRAWITEM:
        {
            auto* draw = reinterpret_cast<DRAWITEMSTRUCT*>(lparam);
            if (menu_bar_.Draw(draw))
            {
                return TRUE;
            }
            if (draw && draw->CtlType == ODT_BUTTON)
            {
                DrawPanelButton(draw);
                return TRUE;
            }
            if (draw && draw->CtlType == ODT_STATIC && (draw->CtlID == kTreeHeaderId || draw->CtlID == kHistoryLabelId))
            {
                HDC hdc = draw->hDC;
                RECT rect = draw->rcItem;
                UINT format = DT_SINGLELINE | DT_VCENTER | DT_END_ELLIPSIS;
                FillRect(hdc, &rect, win32ui::ThemeBrush(win32ui::ThemeFill::kHeader));

                wchar_t text[128] = {};
                GetWindowTextW(draw->hwndItem, text, static_cast<int>(_countof(text)));
                HFONT old_font = nullptr;
                if (ui_font_)
                {
                    old_font = reinterpret_cast<HFONT>(SelectObject(hdc, ui_font_));
                }
                SetBkMode(hdc, TRANSPARENT);
                SetTextColor(hdc, win32ui::CurrentThemeColors().text);
                const UINT dpi = win32ui::DpiForWindow(hwnd_);
                const int padding = win32ui::Scale(kHeaderTextPadding, dpi);
                RECT text_rect = rect;
                text_rect.left += padding;
                text_rect.right -= padding + win32ui::Scale(kPanelCloseInset + kPanelCloseSize, dpi);
                DrawTextW(hdc, text, -1, &text_rect, format);
                if (old_font)
                {
                    SelectObject(hdc, old_font);
                }
                return TRUE;
            }
            break;
        }
    case WM_MEASUREITEM:
        {
            auto* measure = reinterpret_cast<MEASUREITEMSTRUCT*>(lparam);
            if (menu_bar_.Measure(measure))
            {
                return TRUE;
            }
            break;
        }
    default:
        return std::nullopt;
    }
    return std::nullopt;
}

std::optional<LRESULT> MainWindow::Impl::HandleBrowseMessage(UINT message, WPARAM wparam, LPARAM lparam)
{
    switch (message)
    {
    case WM_COMMAND:
        {
            const int id = LOWORD(wparam);
            if (HIWORD(wparam) == BN_CLICKED && (id == kTreeHeaderCloseId || id == kHistoryHeaderCloseId))
            {
                bool& visible = id == kTreeHeaderCloseId ? settings_.show_tree : settings_.show_history;
                visible = false;
                SaveSettings();
                ApplyViewVisibility();
                return 0;
            }
            if (HIWORD(wparam) == BN_CLICKED && LOWORD(wparam) == kAddressGoId)
            {
                NavigateToAddress();
                return 0;
            }
            if (HIWORD(wparam) == BN_CLICKED && LOWORD(wparam) == kFilterClearId)
            {
                ClearValueFilter(true);
                return 0;
            }
            if (HIWORD(wparam) == EN_CHANGE && LOWORD(wparam) == kAddressEditId)
            {
                UpdateGoButtonState();
                return 0;
            }
            if (HIWORD(wparam) == EN_CHANGE && LOWORD(wparam) == kFilterEditId)
            {
                const std::wstring buffer = win32ui::WindowText(browse_.filter());
                bool needs_full_data = !buffer.empty();
                if (needs_full_data)
                {
                    needs_full_data = (value_list_loading_ && !browse_.values().HasFilter()) ||
                                      std::any_of(browse_.values().rows().begin(), browse_.values().rows().end(), [](const ListRow& row) { return row.kind == rowkind::kValue && (!row.data_ready || row.data_preview); });
                }
                browse_.values().SetFilter(buffer);
                if (needs_full_data && browse_.current_node())
                {
                    UpdateValueListForNode(browse_.current_node());
                }
                UpdateStatus();
                return 0;
            }
            if (HIWORD(wparam) <= 1 && HandleMenuCommand(LOWORD(wparam)))
            {
                return 0;
            }
            return 0;
        }
    case WM_CONTEXTMENU:
        {
            HWND source = reinterpret_cast<HWND>(wparam);
            POINT screen_pt = {GET_X_LPARAM(lparam), GET_Y_LPARAM(lparam)};
            if (source == browse_.tree().hwnd())
            {
                const HTREEITEM item = win32ui::ContextMenuTreeItem(source, lparam, &screen_pt);
                ShowTreeContextMenu(item, screen_pt);
                return 0;
            }
            if (source != browse_.values().hwnd() && source != history_list_ && source != search_results_list_)
            {
                break;
            }
            const int row = win32ui::ContextMenuRow(source, lparam, &screen_pt);
            if (source == browse_.values().hwnd())
            {
                ShowValueContextMenu(row, screen_pt);
            }
            else if (source == history_list_)
            {
                ShowHistoryContextMenu(row, screen_pt);
            }
            else
            {
                ShowSearchResultContextMenu(row, screen_pt);
            }
            return 0;
        }
    case WM_NOTIFY:
        {
            const auto* header = reinterpret_cast<const NMHDR*>(lparam);
            const bool end_edit = header && (header->code == TVN_ENDLABELEDITW || header->code == LVN_ENDLABELEDITW);
            const auto result = HandleNotification(lparam);
            if (end_edit && auto_refresh_pending_)
            {
                PostMessageW(hwnd_, WM_TIMER, auto_refresh_timer_, 0);
            }
            return result;
        }
    default:
        return std::nullopt;
    }
    return std::nullopt;
}

}
