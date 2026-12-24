// Copyright (C) 2026 nohuto
// SPDX-License-Identifier: AGPL-3.0-or-later

#pragma once

#include "browse/browse_pane.h"
#include "changes/change_history.h"
#include "changes/undo_stack.h"
#include "changes/value_comments.h"
#include "frame/main_window.h"
#include "frame/sources/source_lists.h"
#include "frame/tools/update_checker.h"
#include "registry/registry_store.h"
#include "registry/registry_value.h"
#include "search/compare.h"
#include "search/search.h"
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
#include <win32ui/system/process_token.h>
#include <win32ui/system/recent_list.h>
#include <win32ui/system/worker.h>
#include <win32ui/tab_strip/tab_strip.h>
#include <win32ui/text/language_pack.h>
#include <win32ui/theme/palette.h>
#include <win32ui/theme/theme_presets.h>
#include <win32ui/toolbar/toolbar.h>

#include <windows.h>
#include <commctrl.h>

#include <atomic>
#include <condition_variable>
#include <deque>
#include <memory>
#include <mutex>
#include <optional>
#include <span>
#include <string>
#include <unordered_map>
#include <unordered_set>
#include <utility>
#include <vector>

namespace regkit
{

struct RestartTarget;
struct SearchDialogResult;
struct VirtualRegistryData;

namespace changes
{
struct KeySnapshot;
}

namespace search
{
struct ReplaceOptions;
}

namespace win32
{
enum class OpenAfter;
}

namespace window_detail
{
struct ValueListPayload;
}

class MainWindow::Impl
{
  public:
    ~Impl();
    bool Create(HINSTANCE instance);
    void Show(int cmd_show);
    bool OpenRegFileTab(const std::wstring& path, bool force_new_tab = false, std::wstring* opened_key = nullptr);
    bool OpenFile(const std::wstring& path);
    void OpenSavedFile(const std::wstring& path, win32::OpenAfter open_after);
    void StartRegFileParse(const std::wstring& path, const std::wstring& session_key);
    bool TranslateAccelerator(const MSG& msg);
    void QueueExternalJump(const std::wstring& target);

  private:
    enum class RegistryMode
    {
        kLocal,
        kRemote,
        kOffline,
    };

    struct RegistrySession
    {
        RegistrySession() = default;
        RegistrySession(const RegistrySession&) = delete;
        RegistrySession& operator=(const RegistrySession&) = delete;
        ~RegistrySession();

        RegistryMode mode = RegistryMode::kLocal;
        REGSAM view = 0;
        std::wstring remote_machine;
        win32ui::UniqueHKey remote_hklm;
        win32ui::UniqueHKey remote_hku;
        std::optional<DWORD> remote_service_start_type;
        std::vector<std::wstring> offline_root_paths;
        std::wstring offline_root_name;
        bool offline_dirty = false;
        std::vector<RegistryRootEntry> roots;
        std::vector<std::shared_ptr<VirtualRegistryData>> reg_file_data;
        changes::UndoStack undo;
    };

    // background readers can outlive their tabs
    struct SourceHold
    {
        SourceHold() = default;
        SourceHold(const SourceHold&) = delete;
        SourceHold& operator=(const SourceHold&) = delete;
        ~SourceHold();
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
    enum class CloseAction
    {
        kNone,
        kExit,
        kRestart,
        kReset,
        kResetSaved,
    };
    enum class ClosePhase
    {
        kIdle,
        kOpening,
        kDeferred,
        kClosing,
        kSealed,
        kSetup,
    };
    struct TabEntry;
    struct ValueTarget;
    struct SearchTab;
    struct SearchTabLoadPayload;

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
    };

    struct ReplacePayload : win32ui::PostedPayload
    {
        struct Change
        {
            changes::UndoOperation undo;
            HistoryEntry history;
            size_t revision = 0;
        };

        uint64_t generation = 0;
        // replace undo belongs to its original session even after tab switches
        std::weak_ptr<RegistrySession> session;
        std::optional<search::Source> source;
        std::vector<Change> changes;
        LONG write_error = ERROR_SUCCESS;
        int failures = 0;
        int partial_renames = 0;
        std::wstring temporary_key;
        int rejected = 0;
        search::regex::Status regex_status = search::regex::Status::kNoMatch;
        bool cancelled = false;
    };

    static LRESULT CALLBACK WndProc(HWND hwnd, UINT message, WPARAM wparam, LPARAM lparam);
    static LRESULT CALLBACK AddressEditProc(HWND hwnd, UINT message, WPARAM wparam, LPARAM lparam, UINT_PTR subclass_id, DWORD_PTR ref_data);
    static LRESULT CALLBACK FilterEditProc(HWND hwnd, UINT message, WPARAM wparam, LPARAM lparam, UINT_PTR subclass_id, DWORD_PTR ref_data);
    static LRESULT CALLBACK ListViewProc(HWND hwnd, UINT message, WPARAM wparam, LPARAM lparam, UINT_PTR subclass_id, DWORD_PTR ref_data);
    static LRESULT CALLBACK TreeViewProc(HWND hwnd, UINT message, WPARAM wparam, LPARAM lparam, UINT_PTR subclass_id, DWORD_PTR ref_data);
    static LRESULT CALLBACK CloseButtonProc(HWND hwnd, UINT message, WPARAM wparam, LPARAM lparam, UINT_PTR subclass_id, DWORD_PTR ref_data);

    LRESULT HandleMessage(UINT message, WPARAM wparam, LPARAM lparam);
    std::optional<LRESULT> HandleLifecycleMessage(UINT message, WPARAM wparam, LPARAM lparam);
    std::optional<LRESULT> HandleSearchWorkerMessage(UINT message, WPARAM wparam, LPARAM lparam);
    std::optional<LRESULT> HandleLoadWorkerMessage(UINT message, WPARAM wparam, LPARAM lparam);
    std::optional<LRESULT> HandleRegFileWorkerMessage(UINT message, WPARAM wparam, LPARAM lparam);
    std::optional<LRESULT> HandleSourceWorkerMessage(UINT message, WPARAM wparam, LPARAM lparam);
    std::optional<LRESULT> HandleValueWorkerMessage(UINT message, WPARAM wparam, LPARAM lparam);
    std::optional<LRESULT> HandleExternalMessage(UINT message, WPARAM wparam, LPARAM lparam);
    std::optional<LRESULT> HandleAppearanceMessage(UINT message, WPARAM wparam, LPARAM lparam);
    std::optional<LRESULT> HandleBrowseMessage(UINT message, WPARAM wparam, LPARAM lparam);
    LRESULT HandleNotification(LPARAM lparam);
    LRESULT HandleTooltipNotification(NMHDR* header);
    std::wstring ListCellFieldText(HWND list, int item, int subitem);
    LRESULT HandleTabNotification(NMHDR* header);
    LRESULT HandleTreeNotification(NMHDR* header, LPARAM lparam);
    LRESULT HandleValueNotification(NMHDR* header, LPARAM lparam);
    LRESULT HandleHistoryNotification(NMHDR* header, LPARAM lparam);
    LRESULT HandleSearchNotification(NMHDR* header, LPARAM lparam);
    LRESULT HandleSearchListCustomDraw(NMLVCUSTOMDRAW* draw);
    search::Result* SearchResultAt(int item);
    std::wstring SearchRowKeyPath(int tab_index, int item) const;
    size_t SearchRowCount(int tab_index) const;
    bool OnCreate();
    void RunDeferredStartup(int show_cmd);
    void RequestClose(CloseAction action, std::optional<CacheKind> cache = {});
    void OnClose(const RestartTarget* target = nullptr);
    bool HasUnsavedChanges() const;
    void OnDestroy();
    void DiscardWorkerMessages();
    void ApplyThemeToChildren();
    void ApplySystemTheme();
    void LoadThemePresets();
    bool SaveThemePresets(const std::vector<win32ui::ThemePreset>& presets);
    bool UpdateThemePresets(const std::vector<win32ui::ThemePreset>& presets, const std::wstring& active_name);
    bool ApplyThemePresetByName(const std::wstring& name, bool persist);
    void ShowThemePresetsDialog();
    void ApplyAlwaysOnTop();
    void UpdateUIFont();
    void ApplyUIFontToControls();
    void LayoutControls(int width, int height);
    void LayoutContent(bool dragging);
    int TextRowHeight(int nominal) const;
    int MinimumHistoryHeight(UINT dpi) const;
    void ResizePane(HWND splitter, int size, bool done);
    void ReloadThemeIcons();
    void SetValueGridEnabled(bool enabled);
    HICON ToolbarIconFor(int command, UINT dpi) const;
    void CreateValueColumns();
    void CreateHistoryColumns();
    void CreateSearchColumns();
    void ApplyValueColumns();
    void ApplyHistoryColumns();
    void ApplySearchColumns(const SearchTab* compare_tab, bool show_result);
    void UpdateValueListForNode(RegistryNode* node);
    void FinishValueListLoad(bool success);
    bool AttachMainList(HWND list);
    void FocusFirstValue();
    void StartValuePreviewWorker();
    void QueueValuePreviews(int first, int last);
    void QueueSearchPreviews(int first, int last);
    void QueueSearchSort(SearchTab* tab, const win32ui::SortKeys& earlier);
    void ApplySortedSearchRows(SearchTab* tab, std::vector<search::Result> rows, bool shown);
    void StartSearchSortWorker();
    void ApplySearchSortPayload(LPARAM lparam);
    void StartSearchTabLoadWorker();
    void ApplySearchTabLoad(std::unique_ptr<SearchTabLoadPayload> owned);
    void FinishSearch(SearchTab* tab);
    SearchTab* SearchTabByGeneration(uint64_t generation);
    SearchTab* SearchTabByLoadGeneration(uint64_t generation);
    SearchTab* ShownSearchTab();
    void StartSearchPreviewWorker();
    void ApplySearchPreviewPayload(LPARAM lparam);
    void StartValueListWorker();
    void StartTraceLoadWorker(const std::wstring* edit = nullptr);
    void StartDefaultLoadWorker(const std::wstring* edit = nullptr);
    bool FinishSourceChange(frame::SourceLists::Refresh refresh);
    void UpdateAddressBar(RegistryNode* node);
    void UpdateGoButtonState();
    std::vector<std::wstring> BuildAddressSuggestions(std::wstring_view text) const;
    void UpdateStatus();
    void SetStatusMessage(const std::wstring& text, UINT ms = 8000);
    void SortValueList(int column);
    void SortHistoryList(int column);
    void SortSearchResults(int column);
    void ClearHistoryItems(bool delete_cache);
    void RemoveSelectedHistoryItems();
    void RebuildHistoryList();
    void RefreshHistory();
    void ScheduleValueListRename(LPARAM kind, std::wstring_view name);
    void RetryRename(HWND control, const wchar_t* text);
    void StartPendingValueListRename(const ValueTarget* target = nullptr);
    bool CollectSearchStartNodes(const SearchDialogResult& options, const std::wstring& registry_scope_path, std::vector<search::StartNode>* out_nodes, SearchTab* search_tab, bool* out_remote, bool* out_loading);
    void StartSearch(const SearchDialogResult& options);
    void StartReplace(const search::ReplaceOptions& options, const std::optional<search::Source>& source);
    bool Replacing(const std::shared_ptr<RegistrySession>& session) const;
    void ApplyReplacePayload(WPARAM wparam, LPARAM lparam);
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
    bool ConnectRemoteRegistry(const std::wstring& name, bool open_new_tab = false);
    bool OfferRemoteServiceStart(const std::wstring& machine, RegistrySession* session);
    void OfferRemoteServiceRestore(RegistrySession& session, bool hand_over = true, RegistrySession* replacement = nullptr);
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
    bool ActivateTabIndex(int index);
    bool HandleTabCommand(int command_id);
    bool ConfirmCloseTab(int tab_index);
    bool ConfirmCloseAllTabs();
    bool ConfirmOfflineChanges(RegistrySession& session, const wchar_t* message);
    void MarkOfflineDirty();
    void MarkSessionDirty(RegistrySession& session);
    int AddRegistryTab(RegistryMode mode, const wchar_t* label, const RegistryTree** created = nullptr);
    bool ActivateTabTree(int index);
    void ResumeTabTree(int index);
    void RestoreValueSelection(const TabEntry& entry);
    void ConfigureTree(RegistryTree& tree);
    bool OpenLocalRegistryTab(REGSAM view = 0, const RegistryTree** created = nullptr);
    bool ActivateLocalView(REGSAM view, const RegistryTree** created = nullptr);
    void GoToOtherView();
    std::wstring VirtualStoreTarget() const;
    std::wstring GlobalKeyTarget() const;
    int CurrentRegistryTabIndex() const;
    bool IsSelectedRegistryTab(int index, const RegistryTree* tree) const;
    void UpdateRegistryTabEntry(RegistryMode mode, const std::wstring& offline_path, const std::wstring& remote_machine);
    bool IsRegFileTabSelected() const;
    int SearchIndexFromTab(int index) const;
    int FindFirstRegistryTabIndex() const;
    int FindLocalRegistryTabIndex() const;
    bool IsLocalRegistryTabIndex(int index) const;
    bool ActivateLocalRegistryTab();
    bool SearchResultOpensInNewTab();
    bool OpenSearchResultRow(int item, bool new_tab);
    bool OpenSelectedSearchResult();
    RegistrySession* CurrentTabSession();
    void ShowSession(const std::shared_ptr<RegistrySession>& session);
    void RetireLocalBindings();
    void UpdateToolbarStates();
    void NavigateToAddress();
    void PromptMissingPath(const std::wstring& path);
    void PromptMissingValue(const std::wstring& value_name);
    bool SelectTreePath(const std::wstring& path, const std::wstring* raw_subkey = nullptr);
    std::wstring TreeNeighbourPath(HTREEITEM item);
    bool SelectChildKey(const RegistryNode& parent, std::wstring_view name);
    void SelectValueAfterRefresh(std::wstring_view name);
    void RestoreValueSelection();
    void SelectValueWhenReady(std::wstring_view name);
    static void SelectListRowAtIndex(HWND list, int index);
    void FocusAddressBarForExternalJump(bool defer_if_needed);
    void BeginJumpUiBatch();
    void EndJumpUiBatch();
    void ApplyTreeSelectionEffects(RegistryNode* node, const wchar_t* filter = L"");
    void ApplyQueuedExternalJump();
    bool NavigateToResolvedExternalJump(const std::wstring& key_path, const std::wstring& value_name);
    bool NavigateToExternalJump(const std::wstring& target);
    void QueueCompatJump(const RegistryNode& node);
    void FlushExternalNavigation();
    bool ResolveJumpTarget(const std::wstring& target, std::wstring* key_path, std::wstring* value_name, bool* value_missing) const;
    bool LoadTraceFromPrompt();
    bool LoadDefaultFromPrompt();
    const RegistryNode* FavoriteNode(const RegistryNode* node) const;
    void AddFavorite(const RegistryNode& node);
    void GoToFavorite(workspace::Favorite favorite);
    std::vector<std::wstring> FavoriteMenuLabels() const;
    void FillMenuLists(HMENU menu);
    void BuildMenus();
    void UpdateMenuState(HMENU menu);
    struct CommandState;
    bool CommandEnabled(int command, CommandState* state);
    bool CommandChecked(int command) const;
    static std::wstring CommandTooltipText(int command_id);
    static bool IsValueCommand(int command);
    bool ValueCommandEnabled(int command, const ValueTarget* target);
    bool HandleMenuCommand(int command_id, const ValueTarget* target = nullptr);
    bool HandleDynamicCommand(int command_id);
    bool HandleFileCommand(int command_id, const ValueTarget* target);
    bool HandleViewCommand(int command_id);
    bool HandleTraceDefaultCommand(int command_id);
    bool HandleWorkspaceAppearanceCommand(int command_id);
    bool HandleWindowAppearanceCommand(int command_id);
    bool HandleLaunchHelpCommand(int command_id);
    bool HandleFavoritesCommand(int command_id);
    void CopyListSelection(HWND list);
    bool HandleClipboardCommand(int command_id, const ValueTarget* target);
    bool CaptureValueForPaste(const ValueTarget& target);
    void CaptureKeyForPaste(const RegistryNode& node);
    bool HandleEditToolsCommand(int command_id, const ValueTarget* target);
    bool HandleChangeHistoryCommand(int command_id, const ValueTarget* target);
    bool HandleRegistryNavigationCommand(int command_id);
    bool HandleMutationCommand(int command_id, const ValueTarget* target);
    bool HandleToolsCommand(int command_id, const ValueTarget* target);
    bool HandleCreateCommand(int command_id, const ValueTarget* destination);
    void CreateValue(const ValueTarget& target, RegistryValue value, bool paste);
    bool HandleModifyCommand(int command_id, const ValueTarget* target);
    void CommitValueEdit(const ValueTarget& target, RegistryValue draft, RegistryValue* previous, int command_id, bool trace);
    bool HandleRenameCommand(const ValueTarget* target);
    static std::wstring ValueEditName(std::wstring_view name);
    bool CommitKeyRename(const RegistryNode& node, const std::wstring& new_name);
    bool CommitValueRename(const ValueTarget& target, const wchar_t* text, int index);

    struct SearchValueChange
    {
        std::weak_ptr<RegistrySession> session;
        size_t revision = 0;
        RegistryNode node;
        std::wstring original;
        search::Result value;
        bool deleted = false;
        void SetValue(const RegistryValue& entry);
    };

    void UpdateSearchValue(const ValueTarget& target, const RegistryValue& value, bool append);
    void RefreshRenamedValue(const ValueTarget& target, const std::wstring& name, bool both);
    void ReconcileSearchOperations(const ValueTarget& target, std::span<const changes::UndoOperation> steps, bool redo, std::span<const ReplacePayload::Change> replacements = {});
    void ReconcileSearchValues(const ValueTarget& target, std::span<SearchValueChange> changes, bool append = false);
    bool HandleDeleteCommand(const ValueTarget* target);
    LONG DeleteValues(const ValueTarget& target, std::span<RegistryValue> entries, bool reset = false);
    void RefreshValueTarget(const ValueTarget& target);
    bool EnsureWritable(const ValueTarget* target = nullptr);
    bool ShowsRegFile() const;
    void ApplySimpleMode(HMENU menu) const;
    ui::ColumnSet* ColumnSetFor(HWND list);
    void OnListColumnsChanged(HWND list);
    void AppendHistoryEntry(const std::wstring& action, const std::wstring& old_data, const std::wstring& new_data);
    void AppendHistoryEntry(HistoryEntry entry, const search::Source* source = nullptr);
    void AppendHistoryEntries(std::vector<HistoryEntry> entries, const std::optional<search::Source>& source);
    std::optional<search::Source> HistorySource() const;
    static HistoryEntry ValueHistoryEntry(const std::wstring& action, const std::wstring& old_data, const std::wstring& new_data, const RegistryNode& node, const std::wstring& value_name, const RegistryValue* previous = nullptr, const RegistryValue* written = nullptr);
    std::optional<RegistryNode> PrepareHistoryRevert(const HistoryEntry& entry);
    void OpenHistoryEntry(HistoryEntry entry);
    bool OpenHistoryTarget(const HistoryEntry& entry);
    bool RevertHistoryEntry(const HistoryEntry& entry);
    void ShowTreeContextMenu(HTREEITEM item, POINT screen_pt);
    bool CanOpenHiveFile(const RegistryNode& node);
    void ShowValueContextMenu(int index, POINT screen_pt);
    int TrackValueMenu(HMENU menu, POINT screen_pt, const ValueTarget* target, bool simulated = false);
    void ShowHistoryContextMenu(int index, POINT screen_pt);
    void ShowSearchResultContextMenu(int index, POINT screen_pt);
    struct ResultRow;
    void ShowFindRowMenu(SearchTab& search_tab, size_t index, POINT screen_pt);
    void ShowCompareRowMenu(const SearchTab& search_tab, size_t index, POINT screen_pt);
    int TrackResultMenu(HMENU menu, POINT screen_pt, const ResultRow& row, const ValueTarget* target = nullptr);
    bool RunResultCopyCommand(int command, const ResultRow& row);
    void RunOnResultValue(int command, const std::wstring& value_name);
    void DrawPanelButton(const DRAWITEMSTRUCT* info);
    void ClearValueFilter(bool focus_values);
    void ShowPermissionsDialog(const RegistryNode& node, const ValueTarget* target);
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
    static search::Source TabSource(const TabEntry& entry);
    bool SyncRegFileTabSelection(bool opening = false);
    void ResetHiveListCache();
    void EnsureHiveListLoaded();
    std::wstring LookupHivePath(const RegistryNode& node, bool* is_root);
    std::wstring LookupNativeHivePath(const std::wstring& nt_path, bool* is_root);
    int KeyIconIndex(const RegistryNode& node);
    void AppendRealRegistryRoot(std::vector<RegistryRootEntry>* roots);
    std::vector<RegistryRootEntry> LocalRoots(REGSAM view);
    void ReloadLocalRoots();
    static std::shared_ptr<RegistrySession> LocalViewSession(REGSAM view);
    std::wstring NormalizeRegistryPath(std::wstring_view input) const;
    // workers need a snapshot of the path contexts
    std::vector<std::wstring> RegistryPathContexts() const;
    static std::wstring NormalizeRegistryPath(std::wstring_view input, std::wstring_view sid, const std::vector<std::wstring>& contexts);
    bool FindNearestExistingPath(const std::wstring& path, std::wstring* nearest_path) const;
    LONG CreateRegistryPath(const RegistryNode& node);
    bool SelectInFocusedList(bool invert);
    void FocusPane(HWND pane);
    bool IsCompareTabSelected();
    void StartCompareRegistries();
    void ApplyComparePayload(WPARAM wparam, LPARAM lparam);
    static std::wstring OfflineSourcePath(const RegistrySession& session, std::wstring path, std::wstring_view hive_path);
    static std::wstring OfflineTreePrefix(const RegistrySession& session);
    bool OpenSourceEntry(const search::Source& source, const std::wstring& path, const std::wstring& value_name, bool new_tab, bool value_row = false, bool accept_pending = false, const std::wstring* raw_subkey = nullptr, const TabEntry* owner = nullptr);
    int FindSourceTab(const search::Source& source, bool unique = false) const;
    const TabEntry* SearchSourceTab(const SearchTab& tab, size_t index) const;
    const TabEntry* SearchUndoOwner(const SearchTab& tab);
    void AppendHistoryCache(const std::vector<HistoryEntry>& entries);
    static bool HistoryStaysInMemory();
    static std::wstring HistoryCachePath();
    static std::wstring TabsCachePath();
    static std::wstring SearchTabCachePath(const std::wstring& file);
    void LoadTabs();
    bool SaveTabs();
    bool SaveTabState(const std::wstring& path, int kinds);
    int TabSaveKind(const TabEntry& entry) const;
    bool ClearTabsCache();
    bool ClearCache(CacheKind kind);
    bool EnsureSearchTabResultsLoaded(int search_index);
    void StartStartupCacheLoad(bool include_tree_state);
    void ApplyStartupCachePayload(std::unique_ptr<StartupCachePayload> owned);

    struct CommentMutation
    {
        changes::CommentTarget target;
        changes::UndoOperation* operation;
        const std::wstring* rename;
    };

    bool SaveComments(const changes::ValueComments& previous, std::span<CommentMutation> mutations = {});
    void UpdateComments(std::span<changes::UndoOperation> steps, search::Source source, bool redo);
    bool ImportCommentsFromFile(const std::wstring& path, size_t* imported, std::wstring* error);
    void RefreshValueListComments();
    bool ApplyValueComments(std::vector<ListRow>* rows) const;
    static std::wstring CommentsPath();
    static std::wstring CommentKeyPath(const RegistryNode& node);
    changes::CommentRoot CommentSource(const search::Source& source, HKEY root = nullptr) const;
    bool EditComments(const std::vector<changes::CommentTarget>& targets, const ValueTarget* selection);
    std::vector<changes::CommentTarget> CommentTargets(const ValueTarget* target = nullptr);
    bool PublishRestartSession();
    bool LaunchRestart();
    void FinishHandover();
    void LoadSettings();
    void ReportFileError(const std::wstring& path, const std::wstring& reason, const wchar_t* headline = nullptr);
    void PostFileErrors();
    void ShowFileErrors();
    workspace::DialogState LoadDialogState();
    workspace::Settings CurrentSettings() const;
    void SaveSettings(bool report_error = true);
    static std::wstring SettingsPath();
    const std::wstring& RegFileSessionKey(TabEntry& entry);
    bool SaveRegFileTab(int tab_index);
    bool ExportRegFileTab(int tab_index, std::wstring* path, win32::OpenAfter* open_after);
    static std::wstring BuildRegFileContent(const TabEntry& entry);
    void ReleaseRegFileRoots(TabEntry* entry);
    std::vector<frame::SourceLists::DefaultValueChoice> CollectDefaultChoices(const ValueTarget& target, bool for_menu = false) const;
    bool HandleResetDefaultCommand(int command_id, const ValueTarget& target);
    static HMENU BuildResetDefaultMenu(const std::vector<frame::SourceLists::DefaultValueChoice>& choices);
    bool RefreshResetDefaultMenu(HMENU menu, const ValueTarget* target);
    static std::wstring TreeStatePath();
    void StartTreeStateWorker();
    void MarkTreeStateDirty();
    void CaptureTreeStateNow();
    bool CaptureLocalTreeState(workspace::TreeState* state, bool shown_only) const;
    static void CaptureTreeState(const RegistryTree& tree, std::wstring* selected_path, std::vector<std::wstring>* expanded_paths);
    void RestoreTreeState(workspace::TreeState state);
    void ExpandTreePaths(const std::vector<std::wstring>& paths);
    HTREEITEM FindTreeItem(const std::wstring& path, bool refresh_missing = false, const std::wstring* raw_subkey = nullptr);
    void RefreshTreeItem(HTREEITEM item);
    void RefreshTreeSelection();
    void RefreshWholeTree();
    void RefreshMatchingTreeNodes(HTREEITEM selected = nullptr);
    void UpdateSimulatedChain(HTREEITEM item);
    void ApplySavedWindowPlacement();
    void AppendTraceChildren(const RegistryNode& node, const std::unordered_set<std::wstring>& existing_lower, std::vector<std::wstring>* out) const;

    struct ClipboardItem
    {
        RegistryNode source_parent;
        std::wstring name;
        std::optional<RegistryValue> value;
        std::shared_ptr<changes::KeySnapshot> key_snapshot;
    };

    void PushUndo(changes::UndoOperation operation, const ValueTarget* target = nullptr);
    void PushUndo(std::vector<changes::UndoOperation> steps, const ValueTarget* target = nullptr);
    void RecoverFailedDelete(const RegistryNode& key, const changes::KeySnapshot& snapshot);
    enum class ReplayResult
    {
        kSuccess,
        kUnchanged,
        kPartial,
        kCancelled,
    };
    ReplayResult ApplyUndoOperation(changes::UndoOperation& operation, bool redo, const search::Source& source, size_t* replayed, bool* left_both_names, std::wstring* temporary, LONG* error);

    struct ValueTarget
    {
        struct Item
        {
            std::wstring name;
            DWORD type;
            DWORD data_size;
            uint64_t row_id = 0;
            bool missing = false;
            bool simulated = false;
            bool can_materialize = false;
        };

        std::weak_ptr<RegistrySession> session;
        uint64_t tab_id = 0;
        RegistryNode node;
        search::Source source;
        uint64_t generation = 0;
        std::vector<Item> values;

        REGSAM PreviewView() const;
        std::wstring ExportPath() const;
    };

    struct ResetMenu
    {
        ValueTarget target;
        std::vector<frame::SourceLists::DefaultValueChoice> choices;
    };

    ResetMenu reset_menu_;
    std::optional<ValueTarget> MainValueTarget(int command_id = 0) const;
    std::optional<ValueTarget> SearchValueTarget(SearchTab& tab, std::span<const int> rows, bool validate = true);
    static bool SameNode(const RegistryNode& left, const RegistryNode& right);
    bool EnsureSameTarget(const ValueTarget& target);
    bool EnsureSameTarget(const RegistrySession* session, const RegistryTree* tree, const RegistryNode* node);
    static LONG MakeUniqueValueName(const RegistryNode& node, std::wstring* name);
    static LONG MakeUniqueValueName(const std::unordered_set<std::wstring>& names, std::wstring* name);
    std::optional<std::wstring> MakeUniqueKeyName(const RegistryNode& node, std::wstring_view base) const;
    bool ResolvePathToNode(std::wstring_view path, RegistryNode* node) const;
    static bool ResolvePathInRoots(const std::vector<RegistryRootEntry>& roots, std::wstring_view path, RegistryNode* node);
    static bool SearchUserMatches(const search::Source& source, std::wstring_view path);
    static bool ResolveSearchNode(const search::Source& source, const search::Result& row, const std::vector<RegistryRootEntry>& roots, RegistryNode* node);
    std::vector<std::vector<RegistryRootEntry>> SearchSourceRoots(const SearchTab& tab, SourceHold* hold);
    bool BindPreviewSources(SearchTab& tab, const std::vector<std::shared_ptr<RegistrySession>>& sessions);
    bool KeyPathExists(const std::wstring& path, RegistryNode* node) const;

    HINSTANCE instance_ = nullptr;
    HWND hwnd_ = nullptr;
    HFONT ui_font_ = nullptr;
    win32ui::UniqueFont owned_font_;
    LOGFONTW custom_font_ = {};
    workspace::Settings settings_;
    win32ui::UniqueHandle workspace_owner_;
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
    win32ui::UniqueImageList tree_images_;
    bool tree_images_complete_ = false;
    win32ui::UniqueImageList list_images_;
    // list views retain a pointer to these hooks
    win32ui::ListViewHooks main_list_hooks_;
    ui::ColumnSet history_columns_;
    ui::ColumnSet search_columns_;
    ui::ColumnSet compare_columns_;
    bool compare_columns_active_ = false;
    bool compare_result_column_active_ = false;
    int history_sort_column_ = 0;
    bool history_sort_ascending_ = false;
    win32ui::SortKeys history_sort_earlier_;
    int history_max_rows_ = 500;
    changes::ChangeHistory change_history_;
    std::shared_ptr<RegistrySession> local_session_ = std::make_shared<RegistrySession>();
    std::shared_ptr<RegistrySession> session_ = local_session_;
    int current_key_count_ = 0;
    int current_value_count_ = 0;
    LONG value_list_error_ = ERROR_SUCCESS;
    int tab_height_ = 22;
    RECT content_rect_ = {};
    win32ui::SplitterHooks splitter_hooks_;
    HWND tree_splitter_ = nullptr;
    HWND history_splitter_ = nullptr;
    int tree_shown_width_ = 0;
    int history_shown_height_ = 0;
    HWND dragged_splitter_ = nullptr;
    int splitter_preview_ = 0;
    win32ui::UniqueIcon address_go_icon_;
    HWND value_tooltip_ = nullptr;
    std::unique_ptr<win32ui::PrivilegeScope> backup_privileges_;
    std::wstring status_account_sid_;
    std::wstring status_classes_sid_;
    std::wstring status_account_;
    work::KeyWatcher key_watcher_;
    win32ui::DebouncedTask<workspace::TreeState> tree_state_saver_;
    win32ui::ThemeMode theme_mode_ = win32ui::ThemeMode::kSystem;
    std::vector<win32ui::LanguagePack> language_packs_;
    std::wstring icon_dir_;
    bool updating_value_list_ = false;
    bool value_list_loading_ = false;
    bool merge_value_list_ = false;
    uint64_t merge_value_list_generation_ = 0;
    ULONGLONG auto_refresh_tick_ = 0;
    UINT_PTR auto_refresh_timer_ = 0;
    bool auto_refresh_pending_ = false;
    std::atomic<uint64_t> value_list_generation_{0};
    bool applying_theme_ = false;

    struct CloseState
    {
        ClosePhase phase = ClosePhase::kIdle;
        CloseAction action = CloseAction::kNone;
        std::optional<CacheKind> cache;
        const RestartTarget* target = nullptr;
        std::wstring manifest;
    } close_;

    bool shutdown_blocked_ = false;
    bool history_loaded_ = false;
    std::vector<HistoryEntry> pending_history_;
    bool history_unreadable_ = false;
    std::vector<std::wstring> file_errors_;
    bool file_errors_posted_ = false;
    std::vector<win32ui::ThemePreset> theme_presets_;
    LPARAM pending_value_list_kind_ = 0;
    std::wstring pending_value_list_name_;
    // a rejected rename reopens label editing with this text, a tree retry needs this key still selected
    std::wstring retry_rename_text_;
    std::optional<ValueTarget> value_rename_;
    RegistryNode retry_rename_key_;
    std::wstring appended_value_name_;
    HWND last_focus_ = nullptr;

    struct PendingValue
    {
        std::wstring name;
        int command = 0;
    };

    std::optional<PendingValue> pending_value_;
    std::wstring retained_value_name_;
    bool retained_value_link_ = false;
    std::vector<std::wstring> pending_value_selection_;
    bool pending_link_selection_ = false;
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
    std::shared_ptr<const std::unordered_map<std::wstring, std::wstring>> hive_list_;
    bool deferred_startup_complete_ = false;
    win32ui::Session startup_cache_session_;
    bool startup_tree_restore_pending_ = false;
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
        bool incomplete = false;
        uint64_t unread_keys = 0;
        std::atomic_bool posted{false};
        std::atomic_bool progress_posted{false};
        std::atomic<uint64_t> searched{0};
        uint64_t start_tick = 0;
    };

    struct SearchTab
    {
        void AppendBatch(search::ResultBatch&& rows);
        bool ApplyChanges(search::ResultBatch& rows, std::span<const SearchValueChange> changes);

        std::wstring label;
        std::wstring start_key;
        std::vector<search::Result> results;
        std::vector<search::compare::Row> compare_rows;
        uint64_t next_row_id = 1;
        win32ui::UniqueFile cache_reader;
        std::wstring cache_file;
        bool load_pending = false;
        uint64_t load_generation = 0;
        uint64_t generation = 0;
        bool is_compare = false;
        search::compare::RowFilter compare_filter = search::compare::RowFilter::kDifferences;
        std::vector<search::Source> sources;
        std::vector<std::optional<std::weak_ptr<RegistrySession>>> source_sessions;
        std::vector<std::vector<RegistryRootEntry>> source_roots;
        std::weak_ptr<RegistrySession> undo_session;
        std::vector<SearchValueChange> pending_changes;
        uint64_t max_results = 0;
        std::shared_ptr<SearchRun> run;
        uint64_t duration_ms = 0;
        bool stopped = false;
        bool incomplete = false;
        uint64_t unread_keys = 0;
        int sort_column = -1;
        bool sort_ascending = true;
        win32ui::SortKeys sort_earlier;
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
        std::wstring value_filter;
        std::vector<std::wstring> selected_values;
        bool selected_link = false;
        bool pending_history_target = false;
        int value_top_index = 0;
        std::vector<std::wstring> expanded_paths;
        std::shared_ptr<RegistrySession> session;
        RegistryTree* tree = nullptr;
        uint64_t id = 0;
        std::wstring reg_file_path;
        std::wstring reg_file_label;
        std::wstring reg_file_session_key;
        bool reg_file_dirty = false;
        bool reg_file_loading = false;
        bool reg_file_loaded = false;
    };

    bool IsTabKind(int index, TabEntry::Kind kind) const;

    HWND search_results_list_ = nullptr;
    std::vector<TabEntry> tabs_;
    uint64_t next_tab_id_ = 0;
    std::vector<std::pair<std::wstring, DWORD>> pending_remote_services_;
    RegistryStore::SearchRevision search_revision_;
    std::vector<SearchTab> search_tabs_;
    bool search_preview_request_posted_ = false;
    bool value_preview_request_posted_ = false;
    uint64_t search_last_refresh_tick_ = 0;
    uint64_t search_generation_ = 0;
    std::unique_ptr<ReplacePayload> replace_result_;
    win32ui::Session replace_session_;
    bool replace_result_pending_ = false;
    std::weak_ptr<RegistrySession> replace_target_;
    win32ui::Session compare_session_;
    int active_search_tab_index_ = -1;
    int search_results_view_tab_index_ = -1;
    bool value_activate_from_key_ = false;

    struct RegFileParseSession
    {
        std::wstring selected_path;
        std::vector<std::wstring> selected_values;
        win32ui::Session work;
    };

    struct ValueListTask
    {
        std::unique_ptr<window_detail::ValueListPayload> payload;
        uint64_t generation = 0;
        RegistryNode snapshot;
        std::wstring trace_path_lower;
        std::wstring default_path_lower;
        bool include_dates = false;
        int sort_column = 0;
        bool sort_ascending = true;
        win32ui::SortKeys sort_earlier;
        bool show_keys_in_list = false;
        bool include_details = false;
        bool show_simulated_keys = false;
        bool include_all_value_data = false;
        HWND hwnd = nullptr;
        std::vector<frame::SourceLists::ActiveTrace> trace_data_list;
        std::vector<frame::SourceLists::ActiveDefault> default_data_list;
        std::shared_ptr<const std::unordered_map<std::wstring, std::wstring>> hive_list;
        SourceHold hold;
    };

    struct ValuePreviewTask
    {
        uint64_t generation = 0;
        RegistryNode snapshot;
        SourceHold hold;
        std::vector<std::pair<int, std::wstring>> rows;
        HWND hwnd = nullptr;
    };

    win32ui::LatestTask<ValuePreviewTask> value_preview_loader_;
    struct SearchPreviewPayload;
    struct SearchSortPayload;

    struct SearchPreviewRequest
    {
        int index = 0;
        size_t source = 0;
        uint64_t row_id = 0;
        RegistryNode node;
        std::wstring value_name;
    };

    struct SearchPreviewTask
    {
        uint64_t generation = 0;
        uint64_t sort_revision = 0;
        std::vector<SearchPreviewRequest> requests;
        SourceHold hold;
        HWND hwnd = nullptr;
    };

    win32ui::LatestTask<SearchPreviewTask> search_preview_loader_;

    struct SearchSortTask
    {
        uint64_t generation = 0;
        int column = 0;
        bool ascending = true;
        win32ui::SortKeys earlier;
        uint64_t sort_revision = 0;
        std::vector<search::Source> sources;
        std::vector<search::Result> rows;
        std::vector<RegistryNode> nodes;
        SourceHold hold;
        HWND hwnd = nullptr;
    };

    win32ui::LatestTask<SearchSortTask> search_sort_loader_;
    uint64_t search_sort_generation_ = 0;
    uint64_t search_sort_revision_ = 0;

    struct SearchTabLoadTask
    {
        std::unique_ptr<SearchTabLoadPayload> payload;
        int sort_column = -1;
        bool sort_ascending = true;
        win32ui::SortKeys sort_earlier;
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
    win32ui::RecentList recent_trace_paths_{10};
    win32ui::RecentList recent_default_paths_{10};
    win32ui::LatestTask<ValueListTask> value_loader_;
    frame::UpdateChecker updates_;
    frame::SourceLists sources_;
    std::unordered_map<std::wstring, std::unique_ptr<RegFileParseSession>> reg_file_parse_sessions_;
    uint64_t reg_file_session_serial_ = 0;
    changes::ValueComments value_comments_;

    struct PendingComments
    {
        changes::ValueComments base;
        std::vector<changes::CommentTarget> replaced;
    };

    std::optional<PendingComments> pending_comments_;
    changes::ValueComments default_comments_;
    bool comments_loaded_ = false;
    win32ui::UniqueHKey registry_root_;
    std::vector<workspace::Favorite> favorite_menu_rows_;
    bool favorite_listed_ = false;
    HMENU favorites_menu_ = nullptr;
    HMENU trace_menu_ = nullptr;
    HMENU default_menu_ = nullptr;
};

} // namespace regkit
