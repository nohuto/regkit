// Copyright (C) 2026 nohuto
// SPDX-License-Identifier: AGPL-3.0-or-later

#pragma once

#include "browse/browse_pane.h"
#include "changes/change_history.h"
#include "changes/key_snapshot.h"
#include "changes/undo_stack.h"
#include "changes/value_comments.h"
#include "defaults/default_data.h"
#include "dialogs/query_dialog.h"
#include "dialogs/replace_dialog.h"
#include "dialogs/trace_dialog.h"
#include "frame/main_window.h"
#include "frame/tools/update_checker.h"
#include "registry/registry_path.h"
#include "registry/registry_store.h"
#include "registry/virtual_registry.h"
#include "search/compare.h"
#include "search/search.h"
#include "trace/trace_data.h"
#include "ui/presets.h"
#include "ui/theme.h"
#include "win32/file_dialog.h"
#include "win32/process_rights.h"
#include "win32/translation.h"
#include "work/key_watcher.h"
#include "workspace/dialog_state.h"
#include "workspace/favorites.h"
#include "workspace/settings.h"
#include "workspace/tree_state.h"

#include <win32ui/handle_owner.h>
#include <win32ui/list_view/list_view.h>
#include <win32ui/list_view/sort.h>
#include <win32ui/menu/menu_bar.h>
#include <win32ui/menu/popup_menu.h>
#include <win32ui/menu/shortcuts.h>
#include <win32ui/splitter/splitter.h>
#include <win32ui/status_bar/status_bar.h>
#include <win32ui/system/recent_list.h>
#include <win32ui/system/worker.h>
#include <win32ui/tab_strip/tab_strip.h>
#include <win32ui/toolbar/toolbar.h>

#include <windows.h>

#include <commctrl.h>
#include <uxtheme.h>

#include <atomic>
#include <condition_variable>
#include <deque>
#include <memory>
#include <mutex>
#include <optional>
#include <shared_mutex>
#include <string>
#include <unordered_map>
#include <unordered_set>
#include <vector>

namespace regkit
{

class MainWindow::Impl
{
  public:
    ~Impl();
    bool Create(HINSTANCE instance);
    void Show(int cmd_show);
    bool OpenRegFileTab(const std::wstring& path, bool force_new_tab = false);
    bool OpenFile(const std::wstring& path);
    void OpenSavedFile(const std::wstring& path, win32::OpenAfter open_after);
    void StartRegFileParse(const std::wstring& path, const std::wstring& session_key);
    bool TranslateAccelerator(const MSG& msg);
    void QueueExternalJump(const std::wstring& target);

  private:
    friend class RegistryAddressEnum;
    enum class RegistryMode
    {
        kLocal,
        kRemote,
        kOffline,
    };

    // local tabs share one session, remote/offline tabs own theirs
    struct RegistrySession
    {
        RegistrySession() = default;
        RegistrySession(const RegistrySession&) = delete;
        RegistrySession& operator=(const RegistrySession&) = delete;
        ~RegistrySession();

        RegistryMode mode = RegistryMode::kLocal;
        REGSAM view = 0;
        std::wstring remote_machine;
        HKEY remote_hklm = nullptr;
        HKEY remote_hku = nullptr;
        bool remote_service_started = false;
        DWORD remote_service_start_type = 0;
        HKEY offline_root = nullptr;
        std::vector<HKEY> offline_roots;
        std::wstring offline_mount;
        std::vector<std::wstring> offline_root_labels;
        std::vector<std::wstring> offline_root_paths;
        std::wstring offline_root_name;
        bool offline_dirty = false;
        std::vector<RegistryRootEntry> roots;
        changes::UndoStack undo;
    };
    // keeps the sessions and .reg roots of a background reader alive until it ends
    struct SourceHold
    {
        SourceHold() = default;
        SourceHold(const SourceHold&) = delete;
        SourceHold& operator=(const SourceHold&) = delete;
        ~SourceHold();
        // root to read with, its own registration for a .reg root
        HKEY Hold(HKEY root);

        std::vector<std::shared_ptr<RegistrySession>> sessions;
        std::vector<HKEY> virtual_roots;
    };
    enum class CacheKind
    {
        kAll,
        kTabs,
        kHistory,
        kSearchHistory,
        kDialogState,
        kTreeState,
        kTemporary,
    };
    struct TabEntry;
    struct SearchTab;
    struct SearchTabLoadPayload;
    struct TraceParseSession;
    struct DefaultParseSession;
    struct StartupCachePayload : win32ui::PostedPayload
    {
        uint64_t generation = 0;
        std::vector<HistoryEntry> history_entries;
        std::vector<changes::CommentRule> user_comments;
        std::vector<changes::CommentRule> default_comments;
        bool comments_unreadable = false;
        std::wstring comments_error;
        std::vector<std::pair<std::wstring, std::wstring>> file_errors;
        bool history_unreadable = false;
        workspace::TreeState tree_state;
        bool history_loaded = false;
        bool comments_loaded = false;
        bool tree_state_loaded = false;
    };
    struct ReplacePayload : win32ui::PostedPayload
    {
        struct Change
        {
            changes::UndoOperation undo;
            HistoryEntry history;
        };

        uint64_t generation = 0;
        // replace undo belongs to its original session even after tab switches
        std::weak_ptr<RegistrySession> session;
        std::optional<search::Source> source;
        std::vector<Change> changes;
        int failures = 0;
        int partial_renames = 0;
        int rejected = 0;
        bool cancelled = false;
    };
    struct ComparePayload : win32ui::PostedPayload
    {
        uint64_t generation = 0;
        std::wstring error;
        std::vector<search::compare::Row> rows;
        search::compare::RowFilter filter = search::compare::RowFilter::kDifferences;
        std::vector<search::Source> sources;
        std::wstring unreadable;
    };

    static LRESULT CALLBACK WndProc(HWND hwnd, UINT message, WPARAM wparam, LPARAM lparam);
    static LRESULT CALLBACK AddressEditProc(HWND hwnd, UINT message, WPARAM wparam, LPARAM lparam, UINT_PTR subclass_id, DWORD_PTR ref_data);
    static LRESULT CALLBACK FilterEditProc(HWND hwnd, UINT message, WPARAM wparam, LPARAM lparam, UINT_PTR subclass_id, DWORD_PTR ref_data);
    static LRESULT CALLBACK ListViewProc(HWND hwnd, UINT message, WPARAM wparam, LPARAM lparam, UINT_PTR subclass_id, DWORD_PTR ref_data);
    static LRESULT CALLBACK TreeViewProc(HWND hwnd, UINT message, WPARAM wparam, LPARAM lparam, UINT_PTR subclass_id, DWORD_PTR ref_data);
    static LRESULT CALLBACK CloseButtonProc(HWND hwnd, UINT message, WPARAM wparam, LPARAM lparam, UINT_PTR subclass_id, DWORD_PTR ref_data);

    LRESULT HandleMessage(UINT message, WPARAM wparam, LPARAM lparam);
    std::optional<LRESULT> HandleLifecycleMessage(UINT message, WPARAM wparam, LPARAM lparam);
    std::optional<LRESULT> HandleLayoutInputMessage(UINT message, WPARAM wparam, LPARAM lparam);
    std::optional<LRESULT> HandleWorkerMessage(UINT message, WPARAM wparam, LPARAM lparam);
    std::optional<LRESULT> HandleSearchWorkerMessage(UINT message, WPARAM wparam, LPARAM lparam);
    std::optional<LRESULT> HandleLoadWorkerMessage(UINT message, WPARAM wparam, LPARAM lparam);
    std::optional<LRESULT> HandleRegFileWorkerMessage(UINT message, WPARAM wparam, LPARAM lparam);
    std::optional<LRESULT> HandleTraceWorkerMessage(UINT message, WPARAM wparam, LPARAM lparam);
    std::optional<LRESULT> HandleDefaultWorkerMessage(UINT message, WPARAM wparam, LPARAM lparam);
    std::optional<LRESULT> HandleValueWorkerMessage(UINT message, WPARAM wparam, LPARAM lparam);
    std::optional<LRESULT> HandleExternalMessage(UINT message, WPARAM wparam, LPARAM lparam);
    std::optional<LRESULT> HandleAppearanceMessage(UINT message, WPARAM wparam, LPARAM lparam);
    std::optional<LRESULT> HandleBrowseMessage(UINT message, WPARAM wparam, LPARAM lparam);
    LRESULT HandleNotification(LPARAM lparam);
    LRESULT HandleTooltipNotification(NMHDR* header);
    std::wstring ListCellFieldText(HWND list, int item, int subitem);
    std::wstring SearchCellFieldText(const search::Result& result, int subitem) const;
    LRESULT HandleTabNotification(NMHDR* header, LPARAM lparam);
    LRESULT HandleTreeNotification(NMHDR* header, LPARAM lparam);
    LRESULT HandleValueNotification(NMHDR* header, LPARAM lparam);
    LRESULT HandleHistoryNotification(NMHDR* header, LPARAM lparam);
    LRESULT HandleSearchNotification(NMHDR* header, LPARAM lparam);
    LRESULT HandleSearchListCustomDraw(NMLVCUSTOMDRAW* draw);
    search::Result* SearchResultAt(int item);
    std::wstring SearchRowKeyPath(int tab_index, int item) const;
    size_t SearchRowCount(int tab_index) const;
    bool OnCreate();
    void RunDeferredStartup();
    void OnDestroy();
    // after the child controls are destroyed, they hold the font and image lists until then
    void ReleaseDrawingResources();
    void DiscardWorkerMessages();
    void OnSize(int width, int height);
    void ApplyThemeToChildren();
    void ApplySystemTheme();
    void LoadThemePresets();
    bool SaveThemePresets(const std::vector<ThemePreset>& presets);
    bool UpdateThemePresets(const std::vector<ThemePreset>& presets, const std::wstring& active_name);
    bool ApplyThemePresetByName(const std::wstring& name, bool persist);
    void ShowThemePresetsDialog();
    void ApplyAlwaysOnTop();
    void UpdateUIFont();
    void ApplyUIFontToControls();
    void LayoutControls(int width, int height);
    void LayoutContent(bool dragging);
    int TextRowHeight(int nominal, int padding = 6) const;
    void ResizePane(HWND splitter, int size, bool done);
    void BuildImageLists();
    void ReloadThemeIcons();
    std::wstring ResolveIconDir(bool use_light) const;
    std::wstring ResolveIconPath(const wchar_t* filename) const;
    void ApplyGridToolbarIcons();
    void SetValueGridEnabled(bool enabled, bool persist);
    HICON ToolbarIconFor(int command, UINT dpi) const;
    void CreateValueColumns();
    void CreateHistoryColumns();
    void CreateSearchColumns();
    void ApplyValueColumns();
    void ApplyHistoryColumns();
    void ApplySearchColumns(bool compare);
    void RefreshCompareColumnTitles();
    bool IsCompareResultColumnAvailable() const;
    void UpdateValueListForNode(RegistryNode* node);
    void AttachMainList(HWND list);
    void ResetValueFilter();
    void FocusFirstValue();
    void EnsureValueRowData(ListRow* row);
    void StartValuePreviewWorker();
    void QueueValuePreviews(int first, int last);
    void QueueSearchPreviews(int first, int last);
    void QueueSearchSort(SearchTab* tab, const util::SortKeys& earlier);
    void ApplySortedSearchRows(SearchTab* tab, std::vector<search::Result> rows, bool shown);
    void StartSearchSortWorker();
    void StartSearchTabLoadWorker();
    void ApplySearchTabLoad(std::unique_ptr<SearchTabLoadPayload> owned);
    void FinishSearch(SearchTab* tab);
    SearchTab* SearchTabByGeneration(uint64_t generation);
    SearchTab* SearchTabByLoadGeneration(uint64_t generation);
    SearchTab* ShownSearchTab();
    void StartSearchPreviewWorker();
    void StartValueListWorker();
    void StopValueListWorker();
    void StartTraceLoadWorker();
    void StopTraceLoadWorker();
    void StartTraceParseThread(TraceParseSession* session);
    void MergeTraceEntries(TraceParseSession* session, const std::vector<KeyValueDialogEntry>& entries, std::unordered_set<std::wstring>* affected_keys);
    void StopTraceParseSessions();
    void StartDefaultLoadWorker();
    void StopDefaultLoadWorker();
    void StartDefaultParseThread(DefaultParseSession* session);
    void MergeDefaultEntries(DefaultParseSession* session, const std::vector<KeyValueDialogEntry>& entries, std::unordered_set<std::wstring>* affected_keys);
    void StopDefaultParseSessions();
    void StopRegFileParseSessions();
    static void StartTraceDialogLoad(HWND hwnd, void* context);
    static void StartDefaultDialogLoad(HWND hwnd, void* context);
    void UpdateAddressBar(RegistryNode* node);
    void UpdateGoButtonState();
    void EnableAddressAutoComplete();
    std::vector<std::wstring> BuildAddressSuggestions(const std::wstring& input) const;
    void UpdateStatus();
    void SetStatusMessage(const std::wstring& text, UINT ms = 8000);
    void SortValueList(int column, bool toggle);
    void SortHistoryList(int column, bool toggle);
    void SortSearchResults(int column, bool toggle);
    void ClearHistoryItems(bool delete_cache);
    void RemoveSelectedHistoryItems();
    void RebuildHistoryList();
    void RefreshHistory();
    void ScheduleValueListRename(LPARAM kind, const std::wstring& name);
    void RetryRename(HWND control, const wchar_t* text);
    void StartPendingValueListRename();
    bool CollectSearchStartNodes(const SearchDialogResult& options, const std::wstring& registry_scope_path, std::vector<search::StartNode>* out_nodes, std::vector<search::Source>* out_sources, bool* out_remote);
    void StartSearch(const SearchDialogResult& options);
    void StartReplace(const ReplaceDialogResult& options);
    void ApplyReplacePayload(std::unique_ptr<ReplacePayload> owned);
    void CommitReplacePayload(std::unique_ptr<ReplacePayload> payload, bool show_failures);
    void StopReplace();
    void CancelSearch(SearchTab* tab);
    bool IsSearchTabSelected() const;
    void UpdateSearchResultsView();
    void SortSearchTabResults(SearchTab* tab, bool keep_order = false);
    void CloseSearchTab(int tab_index);
    void SelectTabAfterClose(int closed_index, int previous_index);
    bool SwitchToLocalRegistry();
    bool SwitchToRemoteRegistry();
    bool ConnectRemoteRegistry(const std::wstring& machine, bool open_new_tab = false);
    bool OfferRemoteServiceStart(const std::wstring& machine, RegistrySession* session);
    void OfferRemoteServiceRestore(RegistrySession& session, bool hand_over = true);
    bool SwitchToOfflineRegistry();
    bool SaveOfflineRegistry(RegistrySession& session, bool choose_path = false);
    bool LoadOfflineRegistryFromPath(const std::wstring& path, bool open_new_tab);
    void ApplyRegistryRoots(const std::vector<RegistryRootEntry>& roots);
    void ReapplyRoots();
    std::vector<std::wstring> BuildVisibleTreePathParts(const std::wstring& path) const;
    std::wstring TreeRootLabel() const;
    int TreeRootIcon() const;
    void SelectDefaultTreeItem();
    void CaptureRegistryTabState(int index, bool tree_state);
    void ResetRegistryTreeState();
    void SuspendTreeRedraw();
    void FlushTreeRedraw();
    void RestoreRegistryTabState(int index);
    std::wstring LocalRegistryTabLabel(int index) const;
    void RefreshRegistryTabLabels();
    void ResetNavigationState();
    void UpdateTabText(const std::wstring& text);
    void UpdateTabWidth();
    void CloseTab(int tab_index);
    bool CanCloseTab(int tab_index) const;
    void ActivateTabIndex(int index);
    bool HandleTabCommand(int command_id);
    bool ConfirmCloseTab(int tab_index);
    bool ConfirmCloseAllTabs();
    bool ConfirmOfflineChanges(RegistrySession& session, const wchar_t* message);
    void MarkOfflineDirty();
    void MarkSessionDirty(RegistrySession& session);
    int AddRegistryTab(RegistryMode mode, const wchar_t* label);
    bool ActivateTabTree(int index);
    void ResumeTabTree(int index);
    void RestoreValueSelection(const TabEntry& entry);
    void ConfigureTree(RegistryTree& tree);
    void OpenLocalRegistryTab(REGSAM view = 0);
    void GoToOtherView();
    std::wstring VirtualStoreTarget() const;
    std::wstring GlobalKeyTarget() const;
    int CurrentRegistryTabIndex() const;
    void UpdateRegistryTabEntry(RegistryMode mode, const std::wstring& offline_path, const std::wstring& remote_machine);
    bool IsSearchTabIndex(int index) const;
    bool IsRegFileTabIndex(int index) const;
    bool IsRegFileTabSelected() const;
    int SearchIndexFromTab(int index) const;
    int FindFirstRegistryTabIndex() const;
    int FindLocalRegistryTabIndex() const;
    bool IsLocalRegistryTabIndex(int index) const;
    bool ActivateLocalRegistryTab();
    bool SearchResultOpensInNewTab() const;
    bool OpenSearchResultRow(int item, bool new_tab);
    bool OpenSelectedSearchResult(bool new_tab);
    RegistrySession* CurrentTabSession();
    void ShowSession(const std::shared_ptr<RegistrySession>& session);
    void UpdateToolbarStates();
    void NavigateToAddress();
    void PromptMissingPath(const std::wstring& path);
    void PromptMissingValue(const std::wstring& value_name);
    bool SelectTreePath(const std::wstring& path);
    std::wstring TreeNeighbourPath(HTREEITEM item);
    bool SelectChildKey(const RegistryNode& parent, const std::wstring& name);
    bool SelectValueByName(const std::wstring& name);
    void SelectValueAfterRefresh(const std::wstring& name);
    void RestoreValueSelection();
    void SelectValueWhenReady(const std::wstring& name);
    void SelectListRowAtIndex(HWND list, int index);
    void FocusAddressBarForExternalJump(bool defer_if_needed);
    void BeginJumpUiBatch();
    void EndJumpUiBatch();
    void ApplyTreeSelectionEffects(RegistryNode* node);
    void ApplyQueuedExternalJump();
    bool NavigateToResolvedExternalJump(const std::wstring& key_path, const std::wstring& value_name);
    bool NavigateToExternalJump(const std::wstring& target);
    void QueueCompatJump(const RegistryNode& node);
    void FlushExternalNavigation();
    bool ResolveJumpTarget(const std::wstring& target, std::wstring* key_path, std::wstring* value_name, bool* value_missing) const;
    bool LoadTraceFromFile(const std::wstring& label, const std::wstring& path, const trace::Selection* selection_override = nullptr);
    bool LoadBundledTrace(const std::wstring& label, const trace::Selection* selection_override = nullptr);
    std::wstring ResolveBundledTracePath(const std::wstring& label) const;
    bool LoadTraceFromPrompt();
    void ClearTrace();
    bool LoadDefaultFromFile(const std::wstring& label, const std::wstring& path);
    std::wstring ResolveBundledDefaultPath(const std::wstring& label) const;
    bool LoadDefaultFromPrompt();
    void ClearDefaults();
    void RefreshFavoritesCache();
    void FillMenuLists(HMENU menu);
    void RefreshBundledDefaultsCache();
    void BuildMenus();
    void UpdateMenuState(HMENU menu);
    struct CommandState;
    bool CommandEnabled(int command, CommandState* state);
    bool CommandChecked(int command) const;
    void FillBitfieldMenu(HMENU menu);
    std::wstring CommandTooltipText(int command_id) const;
    bool HandleMenuCommand(int command_id);
    bool HandleDynamicCommand(int command_id);
    bool HandleFileCommand(int command_id);
    bool HandleViewCommand(int command_id);
    bool HandleTraceDefaultCommand(int command_id);
    bool HandleWorkspaceAppearanceCommand(int command_id);
    bool HandleWindowAppearanceCommand(int command_id);
    bool HandleLaunchHelpCommand(int command_id);
    bool HandleFavoritesCommand(int command_id);
    bool HandleNavigateClipboardCommand(int command_id);
    bool HandleClipboardCommand(int command_id);
    void CaptureKeyForPaste(const RegistryNode& node);
    bool HandleEditToolsCommand(int command_id);
    bool HandleChangeHistoryCommand(int command_id);
    bool HandleRegistryNavigationCommand(int command_id);
    bool HandleMutationCommand(int command_id);
    bool HandleToolsCommand(int command_id);
    bool HandleCreateCommand(int command_id);
    bool HandleModifyCommand(int command_id);
    bool HandleRenameCommand(int command_id);
    bool HandleDeleteCommand(int command_id);
    bool EnsureWritable();
    bool ShowsRegFile() const;
    void ApplySimpleMode(HMENU menu) const;
    ui::ColumnSet* ColumnSetFor(HWND list);
    void OnListColumnsChanged(HWND list);
    void AppendHistoryEntry(const std::wstring& action, const std::wstring& old_data, const std::wstring& new_data);
    void AppendHistoryEntry(HistoryEntry entry);
    void AppendHistoryEntries(std::vector<HistoryEntry> entries);
    void AppendHistoryEntries(std::vector<HistoryEntry> entries, const std::optional<search::Source>& source);
    std::optional<search::Source> HistorySource() const;
    static HistoryEntry ValueHistoryEntry(const std::wstring& action, const std::wstring& old_data, const std::wstring& new_data, const RegistryNode& node, const std::wstring& value_name, HistoryEntry::RevertKind revert_kind, const RegistryValue* revert_value = nullptr);
    void AppendValueHistoryEntry(const std::wstring& action, const std::wstring& old_data, const std::wstring& new_data, const RegistryNode& node, const std::wstring& value_name, HistoryEntry::RevertKind revert_kind, const RegistryValue* revert_value = nullptr);
    bool PrepareHistoryRevert(const HistoryEntry& entry, HistoryEntry* prepared) const;
    bool OpenHistoryTarget(const HistoryEntry& entry);
    bool RevertHistoryEntry(const HistoryEntry& entry);
    void ShowTreeContextMenu(HTREEITEM item, POINT screen_pt);
    bool CanOpenHiveFile(const RegistryNode& node);
    void ShowValueContextMenu(int index, POINT screen_pt);
    void ShowHistoryContextMenu(int index, POINT screen_pt);
    void ShowSearchResultContextMenu(int index, POINT screen_pt);
    void DrawPanelButton(const DRAWITEMSTRUCT* info);
    void ClearValueFilter(bool focus_values);
    void ShowPermissionsDialog(const RegistryNode& node);
    void ShowKeyInfoDialog(const RegistryNode& node);
    bool ShowResourceList(const RegistryValue& value);
    RegistryNode SelectedKeyNode() const;
    void CopyKeyPathAs(int command_id, const RegistryNode& node, const std::wstring& path);
    void WatchCurrentKey();
    void ApplyAutoRefresh();
    void RestoreHiveFile(const std::wstring& path);
    void ReplaceRegEdit(bool enable);
    void SetEditContextMenu(bool enable);
    void OpenHiveFileDir();
    std::wstring ResolveSelectedHiveFilePath();
    void RecordNavigation(const std::wstring& path);
    void NavigateBack();
    void NavigateForward();
    void NavigateUp();
    void ApplyViewVisibility();
    void SelectTabIndex(int index);
    void ApplyTabSelection(int index);
    search::Source CurrentTabSource() const;
    search::Source TabSource(int index) const;
    void SyncRegFileTabSelection();
    void ResetHiveListCache();
    void EnsureHiveListLoaded();
    std::wstring LookupHivePath(const RegistryNode& node, bool* is_root);
    std::wstring LookupNativeHivePath(const std::wstring& nt_path, bool* is_root);
    int KeyIconIndex(const RegistryNode& node, bool* is_link, bool* is_hive_root);
    void AppendRealRegistryRoot(std::vector<RegistryRootEntry>* roots);
    std::vector<RegistryRootEntry> LocalRoots(REGSAM view);
    void ReloadLocalRoots();
    std::shared_ptr<RegistrySession> LocalViewSession(REGSAM view) const;
    std::wstring NormalizeRegistryPath(const std::wstring& path) const;
    // lets workers normalize without UI state
    std::vector<std::wstring> RegistryPathContexts() const;
    static std::wstring NormalizeRegistryPath(const std::wstring& path, const std::wstring& sid, const std::vector<std::wstring>& contexts);
    std::wstring FormatRegistryPath(const std::wstring& path, registry_path::Style style) const;
    bool FindNearestExistingPath(const std::wstring& path, std::wstring* nearest_path) const;
    bool CreateRegistryPath(const std::wstring& path);
    bool SelectAllInFocusedList();
    void CyclePaneFocus(bool forward);
    void FocusPane(HWND pane);
    bool InvertSelectionInFocusedList();
    bool IsCompareTabSelected() const;
    void StartCompareRegistries();
    void ApplyComparePayload(std::unique_ptr<ComparePayload> payload);
    static std::wstring OfflineSourcePath(const RegistrySession& session, std::wstring path, std::wstring_view hive_path);
    bool OpenSourceEntry(const search::Source& source, const std::wstring& path, const std::wstring& value_name, bool new_tab);
    int FindSourceTab(const search::Source& source) const;
    bool AppendHistoryCache(const std::vector<HistoryEntry>& entries);
    bool HistoryStaysInMemory() const;
    std::wstring HistoryCachePath() const;
    std::wstring TabsCachePath() const;
    std::wstring SearchTabCachePath(const std::wstring& file) const;
    void LoadTabs();
    bool SaveTabs();
    bool SaveSessionTabs();
    bool SaveTabState(const std::wstring& path, int kinds);
    int TabSaveKind(const TabEntry& entry) const;
    std::wstring SessionCachePath() const;
    bool ClearTabsCache();
    bool ClearCache(CacheKind kind);
    bool EnsureSearchTabResultsLoaded(int search_index);
    void StartStartupCacheLoad(bool include_tree_state);
    void StopStartupCacheLoad();
    void ApplyStartupCachePayload(std::unique_ptr<StartupCachePayload> owned);
    bool SaveComments() const;
    bool ImportCommentsFromFile(const std::wstring& path, size_t* imported, std::wstring* error);
    void ShowFavoritesImported(size_t imported);
    bool ExportCommentsToFile(const std::wstring& path) const;
    void RefreshValueListComments();
    bool ApplyValueComments(std::vector<ListRow>* rows) const;
    std::wstring CommentsPath() const;
    std::wstring CommentKeyPath(const RegistryNode& node) const;
    bool EditComments(const std::vector<changes::CommentTarget>& targets);
    std::vector<changes::CommentTarget> CommentTargets();
    bool RestartAsAdmin();
    bool RestartAsUser();
    bool RestartCurrentInstance();
    bool RestartAfterCacheClear(CacheKind kind);
    bool RestartAfterSettingsReset();
    bool PrepareSessionHandover();
    bool SaveSessionForRestart();
    bool LaunchRestart(bool restore_session);
    bool RestartAsSystem();
    bool RestartAsTrustedInstaller();
    void LoadSettings();
    void ReportFileError(const std::wstring& path, const std::wstring& reason, const wchar_t* headline = nullptr);
    void ShowFileErrors();
    workspace::DialogState LoadDialogState();
    workspace::Settings CurrentSettings() const;
    void SaveSettings() const;
    std::wstring SettingsPath() const;
    std::wstring ActiveTracesPath() const;
    void SaveActiveTraces() const;
    std::wstring ActiveDefaultsPath() const;
    void SaveActiveDefaults() const;
    std::wstring TraceSettingsPath() const;
    void LoadTraceSettings();
    void SaveTraceSettings() const;
    bool AddTraceFromFile(const std::wstring& label, const std::wstring& path, const trace::Selection* selection_override, bool prompt_for_selection = true, bool update_ui = true);
    bool RemoveTraceByPath(const std::wstring& path);
    bool RemoveTraceByLabel(const std::wstring& label);
    bool HasActiveTraces() const;
    bool AddDefaultFromFile(const std::wstring& label, const std::wstring& path, bool show_error = true, bool prompt_for_selection = false, bool update_ui = true);
    bool SaveRegFileTab(int tab_index);
    bool ExportRegFileTab(int tab_index, std::wstring* path, win32::OpenAfter* open_after);
    bool BuildRegFileContent(const TabEntry& entry, std::wstring* out) const;
    void ReleaseRegFileRoots(TabEntry* entry);
    bool RemoveDefaultByPath(const std::wstring& path);
    struct DefaultValueChoice
    {
        std::wstring label;
        bool present = false;
        DWORD type = REG_NONE;
        std::vector<BYTE> data;
    };
    std::vector<DefaultValueChoice> CollectDefaultChoices(const std::wstring& value_name) const;
    bool HandleResetDefaultCommand(int command_id);
    std::vector<DefaultValueChoice> SelectedValueDefaultChoices() const;
    HMENU BuildResetDefaultMenu(const std::vector<DefaultValueChoice>& choices) const;
    void RefreshResetDefaultMenu(HMENU menu, CommandState* state);
    std::wstring TreeStatePath() const;
    void StartTreeStateWorker();
    void StopTreeStateWorker();
    void MarkTreeStateDirty();
    void CaptureTreeStateNow();
    bool CaptureLocalTreeState(workspace::TreeState* state, bool shown_only) const;
    void CaptureTreeState(const RegistryTree& tree, std::wstring* selected_path, std::vector<std::wstring>* expanded_paths) const;
    void RestoreTreeState(workspace::TreeState state);
    void ExpandTreePaths(const std::vector<std::wstring>& paths);
    HTREEITEM FindTreeItem(const std::wstring& path);
    void RefreshTreeItem(HTREEITEM item);
    void RefreshTreePath(const std::wstring& path);
    void RefreshTreeSelection();
    void RefreshWholeTree();
    void RefreshMatchingTreeNodes(HTREEITEM selected = nullptr);
    void UpdateSimulatedChain(HTREEITEM item);
    void ApplySavedWindowPlacement();
    void AddRecentTracePath(const std::wstring& path);
    void AddRecentDefaultPath(const std::wstring& path);
    void AppendTraceChildren(const RegistryNode& node, const std::unordered_set<std::wstring>& existing_lower, std::vector<std::wstring>* out) const;
    static std::wstring TracePathLowerForNode(const RegistryNode& node);
    static std::wstring SourceLookupPath(const RegistryNode& node);
    bool AllowTraceSimulation(const RegistryNode& node) const;

    struct ClipboardItem
    {
        enum class Kind
        {
            kNone,
            kValue,
            kKey,
        };

        Kind kind = Kind::kNone;
        RegistryNode source_parent;
        std::wstring name;
        RegistryValue value;
        std::shared_ptr<changes::KeySnapshot> key_snapshot;
    };

    void PushUndo(changes::UndoOperation operation);
    void PushUndo(std::vector<changes::UndoOperation> steps);
    void RecoverFailedDelete(const RegistryNode& key, const changes::KeySnapshot& snapshot);
    enum class ReplayResult
    {
        kSuccess,
        kUnchanged,
        kPartial,
    };
    ReplayResult ApplyUndoOperation(changes::UndoOperation& operation, bool redo, size_t* replayed, bool* left_both_names);
    bool SameNode(const RegistryNode& left, const RegistryNode& right) const;
    bool EnsureSameTarget(const RegistrySession* session, const RegistryTree* tree, const RegistryNode* node);
    std::optional<std::wstring> MakeUniqueValueName(const RegistryNode& node, std::wstring_view base) const;
    std::optional<std::wstring> MakeUniqueKeyName(const RegistryNode& node, std::wstring_view base) const;
    bool ResolvePathToNode(std::wstring_view path, RegistryNode* node) const;
    static bool ResolvePathInRoots(const std::vector<RegistryRootEntry>& roots, std::wstring_view path, RegistryNode* node);
    std::vector<std::vector<RegistryRootEntry>> SearchSourceRoots(const SearchTab& tab, SourceHold* hold);
    bool KeyPathExists(const std::wstring& path, RegistryNode* node) const;

    HINSTANCE instance_ = nullptr;
    HWND hwnd_ = nullptr;
    HFONT ui_font_ = nullptr;
    bool ui_font_owned_ = false;
    LOGFONTW custom_font_ = {};
    workspace::Settings settings_;
    win32ui::ShortcutTable shortcuts_;
    win32ui::MenuBar menu_bar_;
    // library retains a pointer to these hooks
    win32ui::ToolbarHooks toolbar_hooks_;
    HWND toolbar_ = nullptr;
    win32ui::TabStripHooks tab_hooks_;
    HWND tab_ = nullptr;
    HWND tree_header_ = nullptr;
    HWND tree_close_btn_ = nullptr;
    HWND filter_clear_btn_ = nullptr;
    HWND history_label_ = nullptr;
    HWND history_close_btn_ = nullptr;
    HWND hot_close_button_ = nullptr;
    HWND history_list_ = nullptr;
    HWND key_handles_window_ = nullptr;
    win32ui::StatusBarHooks status_hooks_;
    HWND status_bar_ = nullptr;
    browse::Pane browse_;
    RegistryTree regedit_compat_tree_;
    HIMAGELIST tree_images_ = nullptr;
    HIMAGELIST list_images_ = nullptr;
    // shared by three main lists, library retains a pointer
    win32ui::ListViewHooks main_list_hooks_;
    ui::ColumnSet history_columns_;
    ui::ColumnSet search_columns_;
    ui::ColumnSet compare_columns_;
    std::vector<std::wstring> compare_column_titles_;
    bool compare_columns_active_ = false;
    bool compare_result_column_active_ = false;
    int history_sort_column_ = 0;
    bool history_sort_ascending_ = false;
    util::SortKeys history_sort_earlier_;
    int history_max_rows_ = 500;
    changes::ChangeHistory change_history_;
    std::shared_ptr<RegistrySession> local_session_ = std::make_shared<RegistrySession>();
    std::shared_ptr<RegistrySession> session_ = local_session_;
    int current_key_count_ = 0;
    int current_value_count_ = 0;
    LONG value_list_error_ = ERROR_SUCCESS;
    int tab_height_ = 22;
    bool suppress_tab_change_ = false;
    RECT content_rect_ = {};
    win32ui::SplitterHooks splitter_hooks_;
    HWND tree_splitter_ = nullptr;
    HWND history_splitter_ = nullptr;
    int tree_shown_width_ = 0;
    int history_shown_height_ = 0;
    bool splitter_dragging_ = false;
    HICON address_go_icon_ = nullptr;
    HWND value_tooltip_ = nullptr;
    std::unique_ptr<util::PrivilegeScope> backup_privileges_;
    std::wstring status_account_sid_;
    std::wstring status_classes_sid_;
    std::wstring status_account_;
    work::KeyWatcher key_watcher_;
    win32ui::DebouncedTask<workspace::TreeState> tree_state_saver_;
    win32ui::ThemeMode theme_mode_ = win32ui::ThemeMode::kSystem;
    std::vector<util::LanguagePack> language_packs_;
    std::wstring icon_dir_;
    bool updating_value_list_ = false;
    bool value_list_loading_ = false;
    bool merge_value_list_ = false;
    uint64_t merge_value_list_generation_ = 0;
    ULONGLONG auto_refresh_tick_ = 0;
    std::atomic<uint64_t> value_list_generation_{0};
    bool applying_theme_ = false;
    bool restart_on_close_ = false;
    bool close_confirmed_ = false;
    bool reset_settings_on_close_ = false;
    std::optional<CacheKind> cache_clear_on_close_;
    bool history_loaded_ = false;
    bool history_cache_failed_ = false;
    bool history_unreadable_ = false;
    std::vector<std::wstring> file_errors_;
    bool file_errors_posted_ = false;
    bool is_replaying_ = false;
    bool hive_list_loaded_ = false;
    std::vector<ThemePreset> theme_presets_;
    LPARAM pending_value_list_kind_ = 0;
    std::wstring pending_value_list_name_;
    // a rejected rename reopens label editing with this text, a tree retry needs this key still selected
    std::wstring retry_rename_text_;
    RegistryNode retry_rename_key_;
    std::wstring appended_value_name_;
    HWND last_focus_ = nullptr;
    int pending_value_command_ = 0;
    std::wstring retained_value_name_;
    std::wstring pending_value_name_;
    std::vector<std::wstring> pending_value_selection_;
    std::wstring pending_value_selection_key_;
    int pending_value_top_index_ = 0;
    int retained_value_index_ = -1;
    std::wstring retained_value_key_path_;
    std::wstring queued_external_jump_target_;
    std::wstring pending_compat_jump_;
    bool flushing_external_navigation_ = false;
    bool jump_ui_batch_active_ = false;
    bool tree_redraw_pending_ = false;
    bool drop_tree_state_ = false;
    bool status_update_pending_ = false;
    bool tree_painted_ = false;
    int pending_show_cmd_ = SW_SHOWNORMAL;
    std::wstring pending_compare_key_path_;
    std::wstring pending_compare_value_name_;
    // value list load the pending value selection and command wait for, an empty name is the default value
    uint64_t pending_external_value_generation_ = 0;
    std::wstring pending_external_value_name_;
    std::unordered_map<std::wstring, std::wstring> hive_list_;
    std::shared_ptr<const std::unordered_set<std::wstring>> hive_roots_;
    bool deferred_startup_complete_ = false;
    win32ui::Session startup_cache_session_;
    bool startup_tree_restore_pending_ = false;
    bool applying_startup_tree_restore_ = false;
    bool window_placement_loaded_ = false;
    ClipboardItem clipboard_;
    win32ui::Session key_copy_session_;

    struct SearchRun
    {
        ~SearchRun()
        {
            Stop();
        }
        void Stop()
        {
            session.Cancel();
            {
                std::lock_guard<std::mutex> lock(mutex);
            }
            space.notify_all();
            session.Join();
        }
        win32ui::Session session;
        std::mutex mutex;
        std::condition_variable space;
        std::deque<std::vector<search::Result>> batches;
        size_t pending_rows = 0;
        bool producer_done = false;
        std::atomic_bool posted{false};
        std::atomic_bool progress_posted{false};
        std::atomic<uint64_t> searched{0};
        uint64_t start_tick = 0;
    };

    struct SearchTab
    {
        std::wstring label;
        std::vector<search::Result> results;
        std::vector<search::compare::Row> compare_rows;
        uint64_t next_row_id = 1;
        std::wstring compare_cache_file;
        bool load_pending = false;
        uint64_t load_generation = 0;
        std::wstring cache_file;
        bool results_loaded = true;
        uint64_t generation = 0;
        bool is_compare = false;
        search::compare::RowFilter compare_filter = search::compare::RowFilter::kDifferences;
        std::vector<search::Source> sources;
        size_t last_ui_count = 0;
        uint64_t max_results = 0;
        std::shared_ptr<SearchRun> run;
        uint64_t duration_ms = 0;
        bool stopped = false;
        int sort_column = -1;
        bool sort_ascending = true;
        util::SortKeys sort_earlier;
        uint64_t sort_revision = 0;
        bool sort_dirty = false;
        bool open_in_new_tab = false;
    };

    struct TabEntry
    {
        enum class Kind
        {
            kRegistry,
            kSearch,
            kRegFile,
        };

        Kind kind = Kind::kRegistry;
        int search_index = -1;
        RegistryMode registry_mode = RegistryMode::kLocal;
        REGSAM registry_view = 0;
        std::wstring offline_path;
        std::wstring remote_machine;
        std::wstring selected_path;
        std::vector<std::wstring> selected_values;
        int value_top_index = 0;
        std::vector<std::wstring> expanded_paths;
        std::shared_ptr<RegistrySession> session;
        RegistryTree* tree = nullptr;
        std::wstring reg_file_path;
        std::wstring reg_file_label;
        std::wstring reg_file_session_key;
        struct RegFileRoot
        {
            HKEY root = nullptr;
            std::wstring name;
            std::shared_ptr<VirtualRegistryData> data;
        };
        std::vector<RegFileRoot> reg_file_roots;
        bool reg_file_dirty = false;
        bool reg_file_loading = false;
    };

    struct TraceLoadPayload;
    struct DefaultLoadPayload;

    HWND search_results_list_ = nullptr;
    std::vector<TabEntry> tabs_;
    std::vector<SearchTab> search_tabs_;
    bool search_preview_request_posted_ = false;
    bool value_preview_request_posted_ = false;
    uint64_t search_last_refresh_tick_ = 0;
    uint64_t search_generation_ = 0;
    win32ui::Session replace_session_;
    bool replace_result_pending_ = false;
    std::weak_ptr<RegistrySession> replace_target_;
    win32ui::Session compare_session_;
    int active_search_tab_index_ = -1;
    int search_results_view_tab_index_ = -1;
    bool value_activate_from_key_ = false;
    bool address_autocomplete_ = false;
    struct ActiveTrace
    {
        std::wstring label;
        std::wstring source_path;
        std::shared_ptr<const trace::Data> data;
        std::shared_ptr<const trace::Selection> selection;
    };
    struct ActiveDefault
    {
        std::wstring label;
        std::wstring source_path;
        std::shared_ptr<const defaults::Data> data;
        std::shared_ptr<const trace::Selection> selection;
    };
    static std::function<std::wstring(const std::wstring&, const std::wstring&)> DefaultDataLookup(std::vector<ActiveDefault> defaults);
    static void CollectTraceChildren(const std::vector<ActiveTrace>& traces, const std::wstring& key_lower, const std::unordered_set<std::wstring>& existing_lower, std::vector<std::wstring>* out);

    struct TraceLoadPayload : win32ui::PostedPayload
    {
        uint64_t generation = 0;
        std::vector<ActiveTrace> traces;
        std::unordered_map<std::wstring, trace::Selection> selection_cache;
    };

    struct DefaultLoadPayload : win32ui::PostedPayload
    {
        uint64_t generation = 0;
        std::vector<ActiveDefault> defaults;
    };
    struct TraceParseSession
    {
        std::wstring label;
        std::wstring source_path;
        std::wstring source_lower;
        std::shared_ptr<trace::Data> data;
        trace::Selection selection;
        win32ui::Session work;
        HWND dialog = nullptr;
        bool added_to_active = false;
        bool parsing_done = false;
    };
    struct DefaultParseSession
    {
        std::wstring label;
        std::wstring source_path;
        std::wstring source_lower;
        std::shared_ptr<defaults::Data> data;
        trace::Selection selection;
        win32ui::Session work;
        HWND dialog = nullptr;
        bool added_to_active = false;
        bool parsing_done = false;
        bool show_errors = true;
    };
    struct RegFileParseSession
    {
        std::wstring source_path;
        std::wstring source_lower;
        win32ui::Session work;
    };
    struct TraceDialogStartContext
    {
        MainWindow::Impl* window = nullptr;
        TraceParseSession* session = nullptr;
    };
    struct DefaultDialogStartContext
    {
        MainWindow::Impl* window = nullptr;
        DefaultParseSession* session = nullptr;
    };
    struct ValueListTask
    {
        uint64_t generation = 0;
        RegistryNode snapshot;
        std::wstring trace_path_lower;
        std::wstring default_path_lower;
        bool include_dates = false;
        int sort_column = 0;
        bool sort_ascending = true;
        util::SortKeys sort_earlier;
        bool show_keys_in_list = false;
        bool include_details = false;
        bool show_simulated_keys = false;
        bool include_all_value_data = false;
        HWND hwnd = nullptr;
        std::vector<ActiveTrace> trace_data_list;
        std::vector<ActiveDefault> default_data_list;
        std::shared_ptr<const std::unordered_set<std::wstring>> hive_roots;
        SourceHold hold;
    };
    struct ValuePreviewTask
    {
        uint64_t generation = 0;
        RegistryNode snapshot;
        SourceHold hold;
        std::vector<int> indices;
        std::vector<std::wstring> names;
        HWND hwnd = nullptr;
    };
    struct ValuePreviewItem
    {
        int index = 0;
        std::wstring name;
        DWORD type = 0;
        DWORD size = 0;
        std::wstring preview;
    };
    struct ValuePreviewPayload : win32ui::PostedPayload
    {
        uint64_t generation = 0;
        std::vector<ValuePreviewItem> items;
    };
    win32ui::LatestTask<ValuePreviewTask> value_preview_loader_;
    struct SearchPreviewRequest
    {
        int index = 0;
        uint64_t row_id = 0;
        RegistryNode node;
        std::wstring value_name;
    };
    struct SearchPreviewTask
    {
        uint64_t generation = 0;
        int tab_index = -1;
        std::vector<SearchPreviewRequest> requests;
        std::shared_ptr<SourceHold> hold;
        HWND hwnd = nullptr;
    };
    struct SearchPreviewItem
    {
        int index = 0;
        uint64_t row_id = 0;
        DWORD type = 0;
        DWORD data_size = 0;
        std::wstring preview;
    };
    struct SearchPreviewPayload : win32ui::PostedPayload
    {
        uint64_t generation = 0;
        int tab_index = -1;
        std::vector<SearchPreviewItem> items;
    };
    win32ui::LatestTask<SearchPreviewTask> search_preview_loader_;
    struct SearchSortTask
    {
        uint64_t generation = 0;
        int tab_index = -1;
        int column = 0;
        bool ascending = true;
        util::SortKeys earlier;
        uint64_t sort_revision = 0;
        std::vector<search::Source> sources;
        std::vector<search::Result> rows;
        std::vector<RegistryNode> nodes;
        std::shared_ptr<SourceHold> hold;
        HWND hwnd = nullptr;
    };
    struct SearchSortPayload : win32ui::PostedPayload
    {
        uint64_t generation = 0;
        int tab_index = -1;
        uint64_t sort_revision = 0;
        std::vector<search::Result> rows;
    };
    win32ui::LatestTask<SearchSortTask> search_sort_loader_;
    struct SearchTabLoadTask
    {
        std::unique_ptr<SearchTabLoadPayload> payload;
        int sort_column = -1;
        bool sort_ascending = true;
        util::SortKeys sort_earlier;
        std::vector<search::Source> sources;
        HWND hwnd = nullptr;
    };
    struct SearchTabLoadPayload : win32ui::PostedPayload
    {
        uint64_t generation = 0;
        uint64_t sort_revision = 0;
        std::vector<search::Result> rows;
        std::wstring path;
        std::wstring error;
        DWORD error_code = ERROR_SUCCESS;
    };
    win32ui::LatestTask<SearchTabLoadTask> search_tab_loader_;
    uint64_t search_tab_load_generation_ = 0;
    std::vector<ActiveTrace> active_traces_;
    std::unordered_map<std::wstring, trace::Selection> trace_selection_cache_;
    win32ui::RecentList recent_trace_paths_{10};
    std::vector<ActiveDefault> active_defaults_;
    win32ui::RecentList recent_default_paths_{10};
    win32ui::LatestTask<ValueListTask> value_loader_;
    frame::UpdateChecker updates_;
    win32ui::Session trace_load_session_;
    std::unordered_map<std::wstring, std::unique_ptr<TraceParseSession>> trace_parse_sessions_;
    win32ui::Session default_load_session_;
    std::unordered_map<std::wstring, std::unique_ptr<DefaultParseSession>> default_parse_sessions_;
    std::unordered_map<std::wstring, std::unique_ptr<RegFileParseSession>> reg_file_parse_sessions_;
    uint64_t reg_file_session_serial_ = 0;
    uint64_t last_trace_refresh_tick_ = 0;
    uint64_t last_default_refresh_tick_ = 0;
    changes::ValueComments value_comments_;
    changes::ValueComments default_comments_;
    bool comments_unreadable_ = false;
    bool comments_loaded_ = false;
    win32ui::UniqueHKey registry_root_;
    std::vector<std::wstring> favorites_cache_;
    std::vector<workspace::NamedFavorite> regedit_favorites_;
    HMENU favorites_menu_ = nullptr;
    HMENU trace_menu_ = nullptr;
    HMENU default_menu_ = nullptr;
    bool favorites_loaded_ = false;

    struct BundledDefault
    {
        std::wstring group;
        std::wstring label;
        std::wstring path;
    };

    bool bundled_defaults_loaded_ = false;
    std::vector<BundledDefault> bundled_defaults_;
};

}
