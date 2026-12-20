// Copyright (C) 2026 nohuto
// SPDX-License-Identifier: AGPL-3.0-or-later

#include "frame/window_impl.h"

#include "frame/detail/control_detail.h"
#include "frame/detail/draw_detail.h"
#include "frame/sources/source_worker.h"
#include "frame/tools/launch_bridge.h"
#include "frame/window/message_ids.h"
#include "frame/window/shortcut_bindings.h"
#include "ui/autocomplete.h"
#include "ui/dialog_layout.h"
#include "ui/feedback.h"
#include "win32/file_text.h"
#include "win32/shell_paths.h"
#include "win32/translation.h"
#include "workspace/state_file.h"

#include <win32ui/dialog/autocomplete.h>
#include <win32ui/dialog/dialog_layout.h>
#include <win32ui/dialog/edit.h>
#include <win32ui/dialog/file_dialog.h>
#include <win32ui/dialog/tooltip.h>
#include <win32ui/gdi/fonts.h>
#include <win32ui/list_view/list_view.h>
#include <win32ui/system/paths.h>
#include <win32ui/system/process_token.h>
#include <win32ui/system_api.h>
#include <win32ui/theme/palette.h>
#include <win32ui/theme/theme.h>

#include <dwmapi.h>

#include <algorithm>
#include <unordered_set>
#include <utility>

namespace regkit
{
using namespace window_detail;

bool MainWindow::Impl::OnCreate()
{
    if (win32ui::IsProcessPrivileged() && win32ui::IsUacEnabled())
    {
        // vista only has the process wide filter
        static const auto filter_window = win32ui::ImportProc<BOOL(WINAPI*)(HWND, UINT, DWORD, void*)>(L"user32.dll", "ChangeWindowMessageFilterEx");
        if (filter_window)
        {
            constexpr DWORD kAllow = 1;
            filter_window(hwnd_, WM_COPYDATA, kAllow, nullptr);
        }
        else
        {
            ChangeWindowMessageFilter(WM_COPYDATA, MSGFLT_ADD);
        }
    }
    updates_.Attach(hwnd_, [this](const std::wstring& text) { SetStatusMessage(text); });
    win32ui::SetMissingDesktopPrompt([](HWND owner, const wchar_t* path) {
        return ui::PromptKeyChoice(owner, util::Tr(L"SYSTEM has no Desktop folder, so Windows reports \"Location is not available\" in file dialogs. Create this folder to prevent the error?"), path, util::Tr(L"Create Folder"), util::Tr(L"Create"), L"", util::Tr(L"Cancel")) == IDYES;
    });
    ui_font_ = static_cast<HFONT>(GetStockObject(DEFAULT_GUI_FONT));
    custom_font_ = win32ui::MessageFontLogFont(0);
    LoadSettings();
    ApplySavedWindowPlacement();
    if (theme_mode_ != win32ui::ThemeMode::kCustom || !ApplyThemePresetByName(settings_.theme_preset, false))
    {
        win32ui::SetThemeMode(theme_mode_);
        ApplySystemTheme();
    }
    UpdateUIFont();
    BuildMenus();
    if (shortcuts_.Create(frame::kShortcutBindings) != ERROR_SUCCESS)
    {
        return false;
    }

    toolbar_hooks_.frame = appearance::DialogThemeHooks();
    toolbar_hooks_.icon = [](void* context, int command, UINT dpi) { return static_cast<const MainWindow::Impl*>(context)->ToolbarIconFor(command, dpi); };
    toolbar_hooks_.tip = [](void*, int command) { return CommandTooltipText(command); };
    toolbar_hooks_.shortcut = [](int command) { return frame::ShortcutText(command); };
    toolbar_hooks_.context = this;
    std::vector<win32ui::ToolbarButton> buttons;
    for (const int command : {cmd::kRegistryLocal, cmd::kRegistryNetwork, cmd::kRegistryOffline, 0, cmd::kEditFind, cmd::kEditReplace, 0, cmd::kEditUndo, cmd::kEditRedo, cmd::kEditCopy, cmd::kEditPaste, cmd::kEditDelete, cmd::kViewRefresh, 0, cmd::kNavBack, cmd::kNavForward, cmd::kNavUp})
    {
        // tooltip also supplies the accessible button name
        buttons.push_back({command, command ? CommandTooltipText(command) : std::wstring()});
    }
    toolbar_ = win32ui::CreateToolbar(hwnd_, kToolbarId, util::Tr(L"Toolbar"), &toolbar_hooks_, buttons);

    browse::CreateRequest browse_request;
    browse_request.parent = hwnd_;
    browse_request.instance = instance_;
    browse_request.address_id = kAddressEditId;
    browse_request.go_id = kAddressGoId;
    browse_request.filter_id = kFilterEditId;
    browse_request.tree_id = kTreeId;
    browse_request.values_id = kValueListId;
    browse_request.address_proc = AddressEditProc;
    browse_request.address_subclass_id = kAddressSubclassId;
    browse_request.filter_proc = FilterEditProc;
    browse_request.filter_subclass_id = kFilterSubclassId;
    browse_request.tree_proc = TreeViewProc;
    browse_request.tree_subclass_id = kTreeViewSubclassId;
    browse_request.callback_context = reinterpret_cast<DWORD_PTR>(this);
    if (!browse_.Create(browse_request))
    {
        return false;
    }
    // one line each, so a paste with line breaks isnt refused
    win32ui::KeepSingleLine(browse_.address());
    win32ui::KeepSingleLine(browse_.filter());
    win32ui::SelectAllOnFocus(browse_.address());
    if (!AttachMainList(browse_.values().hwnd()))
    {
        return false;
    }
    // hidden RegEdit tree supports tools navigating through tree messages
    regedit_compat_tree_.Create(hwnd_, instance_, kRegEditCompatTreeId, false);
    if (!regedit_compat_tree_.hwnd())
    {
        return false;
    }
    regedit_compat_tree_.EnableRegEditLayout();
    regedit_compat_tree_.PopulateRoots(RegistryStore::DefaultRoots(false));
    if (!SetWindowSubclass(regedit_compat_tree_.hwnd(), TreeViewProc, kTreeViewSubclassId, reinterpret_cast<DWORD_PTR>(this)))
    {
        return false;
    }
    TreeView_SelectItem(regedit_compat_tree_.hwnd(), TreeView_GetRoot(regedit_compat_tree_.hwnd()));
    SetWindowPos(regedit_compat_tree_.hwnd(), HWND_TOP, -32000, -32000, 1, 1, SWP_NOACTIVATE);
    ShowWindow(regedit_compat_tree_.hwnd(), SW_HIDE);

    value_tooltip_ = win32ui::AddTooltip(hwnd_, browse_.go_button(), util::Tr(L"Go"));
    // owner drawn buttons show only their glyph, the text names them for screen readers
    SetWindowTextW(browse_.go_button(), util::Tr(L"Go"));
    win32ui::ApplyThemeToWindow(value_tooltip_);

    tab_hooks_.frame = appearance::DialogThemeHooks();
    tab_hooks_.closable = [](void* context, int index) { return static_cast<MainWindow::Impl*>(context)->CanCloseTab(index); };
    tab_hooks_.close = [](void* context, int index) { static_cast<MainWindow::Impl*>(context)->CloseTab(index); };
    tab_hooks_.context = this;
    tab_ = win32ui::CreateTabStrip(hwnd_, kTabId, util::Tr(L"Tabs"), &tab_hooks_);
    ApplyFont(tab_, ui_font_);

    tree_header_ = CreateWindowExW(0, L"STATIC", util::Tr(L"Key Tree"), WS_CHILD | WS_VISIBLE | WS_CLIPSIBLINGS | SS_LEFT | SS_OWNERDRAW, 0, 0, 0, 0, hwnd_, reinterpret_cast<HMENU>(static_cast<INT_PTR>(kTreeHeaderId)), instance_, nullptr);
    tree_close_btn_ = CreateWindowExW(0, L"BUTTON", util::Tr(L"Close"), WS_CHILD | WS_VISIBLE | WS_CLIPSIBLINGS | BS_OWNERDRAW, 0, 0, 0, 0, hwnd_, reinterpret_cast<HMENU>(static_cast<INT_PTR>(kTreeHeaderCloseId)), instance_, nullptr);
    filter_clear_btn_ =
        CreateWindowExW(0, L"BUTTON", util::Tr(L"Clear Filter"), WS_CHILD | WS_CLIPSIBLINGS | BS_OWNERDRAW, 0, 0, 0, 0, hwnd_, reinterpret_cast<HMENU>(static_cast<INT_PTR>(kFilterClearId)), instance_, nullptr);
    SetWindowPos(tree_close_btn_, HWND_TOP, 0, 0, 0, 0, SWP_NOMOVE | SWP_NOSIZE | SWP_NOACTIVATE);

    ConfigureTree(browse_.tree());
    search_results_list_ = CreateWindowExW(
        0,
        WC_LISTVIEWW,
        L"",
        WS_CHILD | WS_CLIPSIBLINGS | LVS_REPORT | LVS_SHOWSELALWAYS | LVS_OWNERDATA | LVS_EDITLABELS | LVS_SHAREIMAGELISTS,
        0,
        0,
        0,
        0,
        hwnd_,
        reinterpret_cast<HMENU>(static_cast<INT_PTR>(kSearchResultsListId)),
        instance_,
        nullptr
    );
    LoadTabs();

    history_label_ = CreateWindowExW(
        0,
        L"STATIC",
        util::Tr(L"History"),
        WS_CHILD | WS_VISIBLE | WS_CLIPSIBLINGS | SS_LEFT | SS_OWNERDRAW,
        0,
        0,
        0,
        0,
        hwnd_,
        reinterpret_cast<HMENU>(static_cast<INT_PTR>(kHistoryLabelId)),
        instance_,
        nullptr
    );
    history_close_btn_ =
        CreateWindowExW(0, L"BUTTON", util::Tr(L"Close"), WS_CHILD | WS_VISIBLE | WS_CLIPSIBLINGS | BS_OWNERDRAW, 0, 0, 0, 0, hwnd_, reinterpret_cast<HMENU>(static_cast<INT_PTR>(kHistoryHeaderCloseId)), instance_, nullptr);
    SetWindowPos(history_close_btn_, HWND_TOP, 0, 0, 0, 0, SWP_NOMOVE | SWP_NOSIZE | SWP_NOACTIVATE);
    for (HWND button : {tree_close_btn_, filter_clear_btn_, history_close_btn_})
    {
        SetWindowSubclass(button, CloseButtonProc, kCloseButtonSubclassId, reinterpret_cast<DWORD_PTR>(this));
    }
    splitter_hooks_.size = [](void* context, HWND splitter) {
        const auto* impl = static_cast<MainWindow::Impl*>(context);
        return splitter == impl->tree_splitter_ ? impl->tree_shown_width_ : impl->history_shown_height_;
    };
    splitter_hooks_.resize = [](void* context, HWND splitter, int size, bool done) { static_cast<MainWindow::Impl*>(context)->ResizePane(splitter, size, done); };
    splitter_hooks_.context = this;
    tree_splitter_ = win32ui::CreateSplitter(hwnd_, kTreeSplitterId, util::Tr(L"Key Tree Splitter"), &splitter_hooks_, true);
    history_splitter_ = win32ui::CreateSplitter(hwnd_, kHistorySplitterId, util::Tr(L"History Splitter"), &splitter_hooks_, false, true);
    status_hooks_.frame = appearance::DialogThemeHooks();
    status_hooks_.message_ended = [](void* context) { static_cast<MainWindow::Impl*>(context)->UpdateStatus(); };
    status_hooks_.context = this;
    status_bar_ = win32ui::CreateStatusBar(hwnd_, kStatusBarId, util::Tr(L"Status Bar"), &status_hooks_);
    history_list_ = CreateWindowExW(
        0,
        WC_LISTVIEWW,
        L"",
        WS_CHILD | WS_VISIBLE | WS_CLIPSIBLINGS | LVS_REPORT | LVS_SHOWSELALWAYS | LVS_OWNERDATA,
        0,
        0,
        0,
        0,
        hwnd_,
        reinterpret_cast<HMENU>(static_cast<INT_PTR>(kHistoryListId)),
        instance_,
        nullptr
    );

    if (!AttachMainList(history_list_))
    {
        return false;
    }
    if (!AttachMainList(search_results_list_))
    {
        return false;
    }
    // install after library subclass to run first, update external navigation before text search
    for (HWND list : {browse_.values().hwnd(), history_list_, search_results_list_})
    {
        SetWindowSubclass(list, ListViewProc, kListViewSubclassId, reinterpret_cast<DWORD_PTR>(this));
    }

    win32ui::AttachThemedBorder(tree_header_);
    win32ui::AttachThemedBorder(history_label_);
    win32ui::AttachThemedBorder(browse_.address());
    win32ui::AttachThemedBorder(browse_.go_button());
    UpdateGoButtonState();
    win32ui::AttachThemedBorder(browse_.filter());

    ApplyUIFontToControls();

    CreateValueColumns();
    CreateHistoryColumns();
    CreateSearchColumns();
    ApplyThemeToChildren();
    win32ui::SetAllListGridLines(settings_.show_value_grid);
    win32ui::SetListGridChanged([](void* context, bool shown) { static_cast<MainWindow::Impl*>(context)->SetValueGridEnabled(shown); }, this);
    UpdateToolbarStates();

    browse_.roots() = LocalRoots(0);
    browse_.tree().SetRootLabel(TreeRootLabel(), TreeRootIcon());
    browse_.tree().PopulateRoots(browse_.roots());

    int initial_tab = tab_ ? TabCtrl_GetCurSel(tab_) : -1;
    if (initial_tab >= 0 && win32ui::IsProcessPrivileged() && !IsLocalRegistryTabIndex(initial_tab))
    {
        const int local_tab = FindLocalRegistryTabIndex();
        if (local_tab < 0)
        {
            OpenLocalRegistryTab();
        }
        else
        {
            TabCtrl_SetCurSel(tab_, local_tab);
        }
        initial_tab = TabCtrl_GetCurSel(tab_);
    }
    if (initial_tab >= 0)
    {
        ApplyTabSelection(initial_tab);
    }
    else
    {
        SelectDefaultTreeItem();
    }
    StartValueListWorker();

    ApplyViewVisibility();
    ApplyAlwaysOnTop();
    UpdateStatus();
    return true;
}

void MainWindow::Impl::ConfigureTree(RegistryTree& tree)
{
    tree.SetIconResolver([this](const RegistryNode& node) { return KeyIconIndex(node); });
    tree.SetVirtualChildProvider(
        [this](const RegistryNode& node, const std::unordered_set<std::wstring>& existing_lower, std::vector<std::wstring>* out) { AppendTraceChildren(node, existing_lower, out); }
    );
    tree.SetExpandAllCommand(hwnd_, cmd::kTreeExpandAll);
    win32ui::AttachThemedBorder(tree.hwnd());
    win32ui::ApplyThemeToWindow(tree.hwnd());
    if (tree_images_)
    {
        tree.SetImageList(tree_images_.get());
    }
    if (ui_font_)
    {
        ApplyFont(tree.hwnd(), ui_font_);
    }
}

void MainWindow::Impl::RunDeferredStartup(int show_cmd)
{
    deferred_startup_complete_ = true;
    const bool has_external_jump = !queued_external_jump_target_.empty();
    // external jumps and saved tabs override global tree state
    startup_tree_restore_pending_ = !has_external_jump && settings_.save_tree_state;

    appearance::SetKeySuggest([this](const std::wstring& text) { return BuildAddressSuggestions(text); });
    win32ui::AttachAutoComplete(browse_.address(), appearance::SuggestKeys);
    ReloadThemeIcons();
    FlushTreeRedraw();
    // avoid flashing white panes on first paint
    BOOL cloak = TRUE;
    DwmSetWindowAttribute(hwnd_, DWMWA_CLOAK, &cloak, sizeof(cloak));
    ShowWindow(hwnd_, show_cmd);
    RedrawWindow(hwnd_, nullptr, nullptr, RDW_UPDATENOW | RDW_ALLCHILDREN);
    cloak = FALSE;
    DwmSetWindowAttribute(hwnd_, DWMWA_CLOAK, &cloak, sizeof(cloak));
    PostFileErrors();

    UpdateSearchResultsView();
    StartStartupCacheLoad(startup_tree_restore_pending_);
    ApplyQueuedExternalJump();
    StartTreeStateWorker();
    MarkTreeStateDirty();

    BuildMenus();
    UpdateStatus();
    if (settings_.auto_check_updates)
    {
        updates_.Check(true);
    }
}

void MainWindow::Impl::StartStartupCacheLoad(bool include_tree_state)
{
    int history_max_rows = history_max_rows_;
    int history_sort_column = history_sort_column_;
    bool history_sort_ascending = history_sort_ascending_;
    const HWND hwnd = hwnd_;
    startup_cache_session_.StartOrRun(L"StartupCacheThread", [this, include_tree_state, history_max_rows, history_sort_column, history_sort_ascending, hwnd](uint64_t generation, const std::atomic_bool& cancel) {
        auto payload = std::make_unique<StartupCachePayload>();
        payload->generation = generation;

        std::wstring reason;
        const std::wstring defaults_path =
            win32ui::JoinPath(win32ui::ModuleDirectory(), L"assets\\comments\\default-comments.jsonc");
        if (!changes::LoadComments(defaults_path, &payload->default_comments, &reason))
        {
            payload->file_errors.emplace_back(defaults_path, std::move(reason));
        }
        else if (!changes::ValidateCatalog(payload->default_comments))
        {
            payload->default_comments.clear();
        }
        const std::wstring comments_path = CommentsPath();
        if (!comments_path.empty() && !changes::LoadComments(comments_path, &payload->user_comments, &payload->comments_error))
        {
            payload->comments_unreadable = true;
        }
        if (cancel.load())
        {
            return;
        }

        std::wstring history_path = HistoryCachePath();
        std::wstring history_content;
        std::wstring history_error;
        if (!history_path.empty() && util::ReadStateFile(history_path, &history_content, &history_error, util::kMaxHistoryFileBytes))
        {
            auto entries = changes::ParseHistory(history_content, &history_error);
            changes::ChangeHistory history;
            history.Replace(std::move(entries), static_cast<size_t>(history_max_rows));
            history.Sort(history_sort_column, history_sort_ascending);
            payload->history_entries = std::move(history.entries());
        }
        if (!history_error.empty())
        {
            payload->history_unreadable = true;
            payload->file_errors.emplace_back(history_path, std::move(history_error));
        }
        if (cancel.load())
        {
            return;
        }

        if (include_tree_state)
        {
            std::wstring tree_error;
            if (!workspace::LoadTreeState(TreeStatePath(), &payload->tree_state, &tree_error) && !tree_error.empty())
            {
                payload->file_errors.emplace_back(TreeStatePath(), std::move(tree_error));
            }
        }

        if (cancel.load())
        {
            return;
        }
        while (!win32ui::PostPayload(hwnd, frame::message_id::kStartupCacheReady, static_cast<WPARAM>(generation), payload) && !cancel.load())
        {
            // the inline fallback cannot wait for space in its own queue
            if (GetWindowThreadProcessId(hwnd, nullptr) == GetCurrentThreadId())
            {
                ApplyStartupCachePayload(std::move(payload));
                return;
            }
            Sleep(50);
        }
    });
}

void MainWindow::Impl::ApplyStartupCachePayload(std::unique_ptr<StartupCachePayload> owned)
{
    if (!owned || !startup_cache_session_.IsCurrent(owned->generation))
    {
        return;
    }
    startup_cache_session_.Join();

    default_comments_.Merge(owned->default_comments);
    if (!comments_loaded_)
    {
        changes::ValueComments loaded;
        loaded.Merge(owned->user_comments);
        loaded.Merge(value_comments_.rules());
        value_comments_ = std::move(loaded);
        if (owned->comments_unreadable)
        {
            ReportFileError(CommentsPath(), owned->comments_error, util::Tr(L"The comments file couldn't be read, so comment changes won't be saved until it is fixed or removed."));
        }
    }
    RefreshValueListComments();
    UpdateSearchResultsView();

    for (const auto& [path, reason] : owned->file_errors)
    {
        if (!history_loaded_ || path != HistoryCachePath())
        {
            ReportFileError(path, reason);
        }
    }
    if (!history_loaded_)
    {
        history_unreadable_ = owned->history_unreadable;
        auto& pending = change_history_.entries();
        owned->history_entries.insert(owned->history_entries.end(), pending.begin(), pending.end());
        auto session_entries = std::move(pending);
        change_history_.Replace(std::move(owned->history_entries), static_cast<size_t>(history_max_rows_));
        change_history_.Sort(history_sort_column_, history_sort_ascending_, history_sort_earlier_);
        history_loaded_ = true;
        AppendHistoryCache(session_entries);
        RebuildHistoryList();
    }

    if (std::exchange(startup_tree_restore_pending_, false))
    {
        RestoreTreeState(std::move(owned->tree_state));
    }
}

void MainWindow::Impl::RequestClose(CloseAction action, std::optional<CacheKind> cache)
{
    if (close_.phase >= ClosePhase::kClosing || action < close_.action)
    {
        return;
    }
    if (close_.phase != ClosePhase::kDeferred && close_.action == CloseAction::kNone && !PostMessageW(hwnd_, WM_CLOSE, 0, 0))
    {
        return;
    }
    close_.action = action;
    if (cache || action == CloseAction::kReset)
    {
        close_.cache = cache;
    }
}

void MainWindow::Impl::OnClose(const RestartTarget* target)
{
    if (close_.phase >= ClosePhase::kDeferred)
    {
        return;
    }
    if (target)
    {
        close_.target = target;
        if (close_.action != CloseAction::kNone)
        {
            return;
        }
    }
    if (close_.phase == ClosePhase::kOpening)
    {
        close_.phase = ClosePhase::kDeferred;
        return;
    }
    close_.phase = ClosePhase::kClosing;
    if (close_.target && close_.target->title && win32ui::IsProcessElevated() && !ui::ConfirmPrivilegedRestart(hwnd_, util::Tr(close_.target->title)))
    {
        close_.target = nullptr;
        if (close_.action == CloseAction::kNone && !updates_.SetupPending())
        {
            close_.phase = ClosePhase::kIdle;
            return;
        }
    }
    if (!ConfirmCloseAllTabs())
    {
        close_ = {};
        updates_.DropSetup();
        return;
    }

    const bool restart = close_.target || close_.action >= CloseAction::kRestart;
    if (!restart)
    {
        for (size_t i = 0; i < tabs_.size() && !updates_.SetupPending(); ++i)
        {
            if (const auto session = tabs_[i].session)
            {
                OfferRemoteServiceRestore(*session, false);
            }
        }
        while (!pending_remote_services_.empty() && !updates_.SetupPending())
        {
            RegistrySession session;
            session.mode = RegistryMode::kRemote;
            session.remote_machine = std::move(pending_remote_services_.back().first);
            session.remote_service_start_type = pending_remote_services_.back().second;
            pending_remote_services_.pop_back();
            OfferRemoteServiceRestore(session, false);
        }
    }
    if (close_.action != CloseAction::kReset)
    {
        SaveSettings();
    }

    // a modal save can accept files whose posted opens have not run yet
    close_.phase = ClosePhase::kSealed;
    MSG message;
    constexpr UINT handoff = frame::message_id::kExternalHandoff;
    while (PeekMessageW(&message, hwnd_, handoff, handoff, PM_REMOVE))
    {
        if (message.message == WM_QUIT)
        {
            PostQuitMessage(static_cast<int>(message.wParam));
            break;
        }
        DispatchMessageW(&message);
    }
    if (!restart && !updates_.SetupPending())
    {
        DestroyWindow(hwnd_);
        return;
    }

    if (replace_result_pending_)
    {
        StopReplace();
    }
    if (!PublishRestartSession())
    {
        updates_.DropSetup();
        close_ = {};
        return;
    }

    bool ready = true;
    if (close_.action == CloseAction::kReset)
    {
        const std::wstring path = SettingsPath();
        const auto defaults = workspace::DefaultOptions(CurrentSettings());
        ready = false;
        if (path.empty())
        {
            ui::ShowError(hwnd_, util::Tr(L"Failed to find the settings file."));
        }
        else if (const DWORD error = workspace::SaveSettings(path, defaults); error != ERROR_SUCCESS)
        {
            ui::ShowError(hwnd_, util::TrError(L"The settings file couldn't be reset.", error));
        }
        else
        {
            saved_settings_ = defaults;
            close_.action = CloseAction::kResetSaved;
            ready = true;
        }
        if (!ready)
        {
            close_.action = CloseAction::kRestart;
            if (updates_.SetupPending())
            {
                SaveSettings();
            }
        }
    }
    else if (close_.cache && !ClearCache(*close_.cache))
    {
        ui::ShowError(hwnd_, util::Tr(L"One or more cache files couldn't be removed."));
        ready = false;
    }
    if (ready && !updates_.SetupPending() && LaunchRestart())
    {
        close_.action = std::max(close_.action, CloseAction::kRestart);
        DestroyWindow(hwnd_);
        return;
    }
    FinishHandover();
}

void MainWindow::Impl::FinishHandover()
{
    constexpr UINT_PTR kSetupTimerId = 41;
    if (std::exchange(close_.phase, ClosePhase::kSealed) == ClosePhase::kSetup && !IsWindowEnabled(hwnd_))
    {
        KillTimer(hwnd_, kSetupTimerId);
        EnableWindow(hwnd_, TRUE);
    }
    for (;;)
    {
        if (updates_.SetupPending() && PublishRestartSession())
        {
            const bool watched = updates_.StartSetup();
            if (updates_.SetupRunning())
            {
                EnableWindow(hwnd_, FALSE);
                close_.phase = ClosePhase::kSetup;
                if (!watched)
                {
                    SetTimer(hwnd_, kSetupTimerId, 250, nullptr);
                }
                return;
            }
        }
        updates_.DropSetup();
        if (close_.action != CloseAction::kResetSaved)
        {
            break;
        }
        // rollback can pump another update completion
        close_.action = CloseAction::kRestart;
        SaveSettings();
    }
    if (!close_.manifest.empty())
    {
        DeleteFileW(close_.manifest.c_str());
    }
    if (close_.cache == CacheKind::kAll || close_.cache == CacheKind::kTreeState)
    {
        StartTreeStateWorker();
    }
    close_ = {};
}

void MainWindow::Impl::OnDestroy()
{
    if (IsWindow(key_handles_window_))
    {
        DestroyWindow(key_handles_window_);
    }
    key_handles_window_ = nullptr;
    win32ui::SetListGridChanged(nullptr, nullptr);
    EndJumpUiBatch();
    for (auto& tab : search_tabs_)
    {
        tab.run.reset();
    }
    startup_cache_session_.CancelAndJoin();
    StopReplace();
    compare_session_.CancelAndJoin();
    sources_.StopParsing();
    StopSessions(reg_file_parse_sessions_);
    sources_.StopLoading();
    value_loader_.Stop();
    value_preview_loader_.Stop();
    search_preview_loader_.Stop();
    search_sort_loader_.Stop();
    search_tab_loader_.Stop();
    const bool clearing_tree_state = close_.cache == CacheKind::kAll || close_.cache == CacheKind::kTreeState;
    tree_state_saver_.Stop();
    workspace::TreeState state;
    if (!clearing_tree_state && workspace_owner_ && CaptureLocalTreeState(&state, false))
    {
        workspace::SaveTreeState(TreeStatePath(), state);
    }
    updates_.Cancel();
    DiscardWorkerMessages();
    bool cache_error = false;
    const bool exiting = deferred_startup_complete_ && close_.action < CloseAction::kRestart;
    if (close_.cache == CacheKind::kTabs || close_.cache == CacheKind::kAll || (exiting && settings_.clear_tabs_on_exit && workspace_owner_))
    {
        for (auto& tab : search_tabs_)
        {
            tab.cache_reader.reset();
        }
        cache_error = !ClearTabsCache();
    }
    else if (exiting && settings_.save_tab_kinds != 0 && !SaveTabs() && !GetSystemMetrics(SM_SHUTTINGDOWN))
    {
        ui::ShowError(hwnd_, util::Tr(L"The open tabs couldn't be saved for the next session."));
    }
    // tab capture still needs the hidden reg file trees
    for (auto& entry : tabs_)
    {
        if (entry.kind == TabEntry::Kind::kRegFile)
        {
            ReleaseRegFileRoots(&entry);
        }
    }
    if (deferred_startup_complete_ && settings_.clear_history_on_exit)
    {
        if (!ClearCache(CacheKind::kHistory))
        {
            cache_error = true;
        }
    }
    else
    {
        if (!history_loaded_)
        {
            AppendHistoryCache(change_history_.entries());
        }
        else if (!pending_history_.empty())
        {
            AppendHistoryCache({});
        }
        ClearHistoryItems(false);
    }
    if (cache_error && !GetSystemMetrics(SM_SHUTTINGDOWN))
    {
        ui::ShowError(hwnd_, util::Tr(L"One or more cache files couldn't be removed."));
    }
    for (TabEntry& tab : tabs_)
    {
        tab.session.reset();
    }
    session_ = local_session_;
}

void MainWindow::Impl::DiscardWorkerMessages()
{
    MSG message = {};
    for (const UINT id : {frame::message_id::kLoadTraces, frame::message_id::kLoadDefaults})
    {
        while (PeekMessageW(&message, hwnd_, id, id, PM_REMOVE))
        {
        }
    }
    for (const UINT id : frame::message_id::kPayloadMessages)
    {
        while (PeekMessageW(&message, hwnd_, id, id, PM_REMOVE))
        {
            win32ui::TakePayload<win32ui::PostedPayload>(message.lParam).reset();
        }
    }
}

} // namespace regkit
