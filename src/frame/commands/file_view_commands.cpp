// Copyright (C) 2026 nohuto
// SPDX-License-Identifier: AGPL-3.0-or-later

#include "frame/window_impl.h"

#include "changes/key_snapshot.h"
#include "dialogs/transfer_dialogs.h"
#include "frame/commands/command_detail.h"
#include "regfile/registry_transfer.h"
#include "regfile/script_convert.h"
#include "registry/hive_files.h"
#include "registry/registry_path.h"
#include "ui/feedback.h"
#include "win32/file_dialog.h"
#include "win32/process_rights.h"
#include "win32/translation.h"

#include <win32ui/dialog/font_picker.h>
#include <win32ui/dialog/text_prompt.h>
#include <win32ui/gdi/fonts.h>
#include <win32ui/system/paths.h>
#include <win32ui/system/shell_open.h>
#include <win32ui/system/strings.h>

#include <algorithm>
#include <iterator>
#include <unordered_set>
#include <utility>

namespace regkit
{
using namespace command_detail;

std::wstring MainWindow::Impl::ValueTarget::ExportPath() const
{
    constexpr std::wstring_view kInvalid(L"\0\r\n", 3);
    const std::wstring_view root = source.kind == search::Source::Kind::kRemote ? registry_path::LeafView(node.root_name) : std::wstring_view(node.root_name);
    std::wstring path;
    if (!regfile::NormalizeKeyPath(registry_path::JoinSubkey(root, node.subkey), &path) || path.find_first_of(kInvalid) != std::wstring::npos ||
        std::ranges::any_of(values, [&](const Item& item) { return item.name.find_first_of(kInvalid) != std::wstring::npos; }))
    {
        return {};
    }
    return path;
}

void MainWindow::Impl::RestoreHiveFile(const std::wstring& path)
{
    if (!browse_.current_node())
    {
        return;
    }
    const RegistryNode selected = *browse_.current_node();
    const RegistrySession* session = session_.get();
    const RegistryTree* tree = &browse_.tree();
    const RegistryNode node = SelectedKeyNode();
    if (session_->mode != RegistryMode::kLocal || node.root == HKEY_CLASSES_ROOT || RegistryStore::IsVirtualRoot(node.root))
    {
        ui::ShowError(hwnd_, util::Tr(L"Hive files can only be restored into the local registry, outside HKEY_CLASSES_ROOT."));
        return;
    }
    if (RegistryStore::InspectKey(node, false).link)
    {
        ui::ShowError(hwnd_, util::TrDetail(L"Hive files can't be restored into a symbolic link. Select the key it points to instead.", registry_path::Build(node)));
        return;
    }
    const auto confirm = [&](const wchar_t* message) {
        return ui::PromptKeyChoice(hwnd_, message, registry_path::Build(node) + L"\r\n" + path, util::Tr(L"Restore Key"), util::Tr(L"Restore"), L"", util::Tr(L"Cancel")) == IDYES &&
               EnsureSameTarget(session, tree, &selected);
    };
    if (!confirm(util::Tr(L"Replace all contents of this key with the hive file?")))
    {
        return;
    }
    auto before = std::make_shared<win32ui::UniqueFile>();
    std::vector<std::pair<RegistryNode, changes::KeySnapshot>> volatile_keys;
    const bool can_undo = SaveKeyCopy(node.root, node.subkey, ViewOf(node), before.get()) == ERROR_SUCCESS && changes::CaptureVolatileKeys(node, &volatile_keys);
    if (!can_undo && !confirm(util::Tr(L"Replace all contents of this key with the hive file? The restore can't be undone.")))
    {
        return;
    }
    // refuse links added after confirmation so the restore stays on the selected key
    const win32ui::UniqueFile file(CreateFileW(path.c_str(), GENERIC_READ, FILE_SHARE_READ, nullptr, OPEN_EXISTING, 0, nullptr));
    std::wstring native_name;
    const LONG status = file ? RestoreKeyCopy(node.root, node.subkey, ViewOf(node), file.get(), &native_name) : static_cast<LONG>(GetLastError());
    if (status != ERROR_SUCCESS)
    {
        ui::ShowError(hwnd_, HiveTransferError(status, path));
        return;
    }
    AppendHistoryEntry(L"Restore key from hive file " + win32ui::FileName(path), L"", path);
    bool redo_lost = false;
    if (can_undo)
    {
        changes::UndoOperation op;
        op.type = changes::UndoOperation::Type::kReplaceKey;
        op.node = node;
        op.hive_before = std::move(before);
        op.native_name = std::move(native_name);
        auto after = std::make_shared<win32ui::UniqueFile>();
        redo_lost = SaveKeyCopy(node.root, node.subkey, ViewOf(node), after.get()) != ERROR_SUCCESS;
        if (!redo_lost)
        {
            op.hive_after = std::move(after);
        }
        op.volatile_keys = std::move(volatile_keys);
        PushUndo(std::move(op));
    }
    else
    {
        // older entries would replay over the restored content
        session_->undo = changes::UndoStack();
        UpdateToolbarStates();
    }
    RefreshTreeSelection();
    UpdateValueListForNode(browse_.current_node());
    if (redo_lost)
    {
        ui::ShowWarning(hwnd_, util::Tr(L"The key was restored, but its new contents couldn't be saved, so this restore can't be redone after Undo."));
    }
}

bool MainWindow::Impl::HandleDynamicCommand(int command_id)
{
    if (command_id == cmd::kFavoritesMore)
    {
        return HandleFavoritesCommand(cmd::kFavoritesEdit);
    }
    if (command_id >= cmd::kFavoritesItemBase && command_id <= cmd::kFavoritesItemMax)
    {
        const size_t index = static_cast<size_t>(command_id - cmd::kFavoritesItemBase);
        if (index >= favorite_menu_rows_.size())
        {
            ui::ShowError(hwnd_, util::Tr(L"The selection changed. Reopen the menu and choose again."));
            return true;
        }
        GoToFavorite(favorite_menu_rows_[index]);
        return true;
    }
    if (command_id >= cmd::kDefaultBundledBase && command_id <= cmd::kDefaultBundledMax)
    {
        size_t index = static_cast<size_t>(command_id - cmd::kDefaultBundledBase);
        if (index < sources_.bundled_defaults().size())
        {
            const auto& entry = sources_.bundled_defaults()[index];
            if (FinishSourceChange(sources_.RemoveDefaultByPath(hwnd_, entry.path)))
            {
                return true;
            }
            FinishSourceChange(sources_.AddDefaultFromFile(hwnd_, entry.label, entry.path));
            return true;
        }
    }
    const bool recent_default = command_id >= cmd::kDefaultRecentBase && command_id <= cmd::kDefaultRecentMax;
    if (recent_default || (command_id >= cmd::kTraceRecentBase && command_id <= cmd::kTraceRecentMax))
    {
        const auto& items = recent_default ? recent_default_paths_.items() : recent_trace_paths_.items();
        const size_t index = static_cast<size_t>(command_id - (recent_default ? cmd::kDefaultRecentBase : cmd::kTraceRecentBase));
        if (index < items.size())
        {
            const std::wstring path = items[index];
            std::wstring label = win32ui::FileBaseName(path);
            if (label.empty())
            {
                label = recent_default ? L"Default" : L"Trace";
            }
            if (FinishSourceChange(recent_default ? sources_.RemoveDefaultByPath(hwnd_, path) : sources_.RemoveTraceByPath(hwnd_, path)))
            {
                return true;
            }
            if (recent_default && FinishSourceChange(sources_.AddDefaultFromFile(hwnd_, label, path)))
            {
                recent_default_paths_.Add(win32ui::TrimWhitespace(path));
                SaveSettings();
            }
            else if (!recent_default && FinishSourceChange(sources_.AddTraceFromFile(hwnd_, label, path)))
            {
                recent_trace_paths_.Add(win32ui::TrimWhitespace(path));
                SaveSettings();
                sources_.SaveActiveTraces(hwnd_);
            }
            return true;
        }
    }

    return false;
}

bool MainWindow::Impl::HandleFileCommand(int command_id, const ValueTarget* target)
{
    static constexpr std::pair<int, CacheKind> kClearCache[] = {
        {cmd::kFileClearCacheAll, CacheKind::kAll},
        {cmd::kFileClearCacheTabs, CacheKind::kTabs},
        {cmd::kFileClearCacheHistory, CacheKind::kHistory},
        {cmd::kFileClearCacheSearchHistory, CacheKind::kSearchHistory},
        {cmd::kFileClearCacheDialogState, CacheKind::kDialogState},
        {cmd::kFileClearCacheTreeState, CacheKind::kTreeState},
        {cmd::kFileClearCacheTemporary, CacheKind::kTemporary},
    };
    for (const auto& [id, kind] : kClearCache)
    {
        if (command_id == id)
        {
            RequestClose(CloseAction::kRestart, kind);
            return true;
        }
    }
    switch (command_id)
    {
    case cmd::kFileExit:
        RequestClose(CloseAction::kExit);
        return true;
    case cmd::kFileImport:
        {
            if (session_->mode != RegistryMode::kLocal || ShowsRegFile() || !EnsureWritable())
            {
                return true;
            }
            const RegistrySession* session = session_.get();
            const RegistryTree* tree = &browse_.tree();
            std::wstring path;
            if (!ui::PromptOpenFile(hwnd_, ui::kImportFileFilter, &path) || !EnsureSameTarget(session, tree, nullptr))
            {
                return true;
            }
            if (IsHiveFile(path))
            {
                RestoreHiveFile(path);
                return true;
            }
            if (!ui::ConfirmRegFileMerge(hwnd_, path) || !EnsureSameTarget(session, tree, nullptr))
            {
                return true;
            }
            std::wstring error;
            const bool imported = ImportRegFileFromPath(path, &error, session_->view, util::CurrentUserFollowsShell() ? util::GetCurrentUserSidString() : std::wstring());
            // even a failed merge can replace keys referenced by undo and redo
            session_->undo = {};
            RegistryStore::NoteKeyChange();
            RefreshWholeTree();
            UpdateValueListForNode(browse_.current_node());
            if (!imported)
            {
                ui::ShowRegFileMergeFailed(hwnd_, path, error);
                return true;
            }
            AppendHistoryEntry(L"Import .reg file " + win32ui::FileName(path), L"", path);
            ui::ShowRegFileMergeSucceeded(hwnd_, path);
            return true;
        }
    case cmd::kFileOpenRegFile:
        {
            std::wstring path;
            if (!ui::PromptOpenFile(hwnd_, ui::kRegFileFilter, &path))
            {
                return true;
            }
            OpenRegFileTab(path);
            return true;
        }
    case cmd::kFileSave:
        {
            if (!EnsureWritable())
            {
                return true;
            }
            if (IsRegFileTabSelected())
            {
                int tab_index = TabCtrl_GetCurSel(tab_);
                if (tab_index >= 0 && static_cast<size_t>(tab_index) < tabs_.size())
                {
                    if (tabs_[static_cast<size_t>(tab_index)].reg_file_dirty)
                    {
                        SaveRegFileTab(tab_index);
                    }
                }
                return true;
            }
            if (session_->offline_dirty)
            {
                SaveOfflineRegistry(*session_);
            }
            return true;
        }
    case cmd::kFileExport:
        {
            const bool find = target && !target->tab_id;
            if (!find && IsRegFileTabSelected())
            {
                const int tab_index = TabCtrl_GetCurSel(tab_);
                const auto& tab = tabs_[static_cast<size_t>(tab_index)];
                if (tab.reg_file_loading || !tab.reg_file_loaded)
                {
                    ui::ShowError(hwnd_, tab.reg_file_loading ? util::Tr(L"Wait for the registry file to finish loading before exporting.") : util::Tr(L"Failed to read registry file."));
                    return true;
                }
                const auto source = TabSource(tab);
                HistoryEntry entry;
                if (browse_.current_node())
                {
                    entry.key_path = registry_path::Build(*browse_.current_node());
                }
                std::wstring path;
                win32::OpenAfter open_after = win32::OpenAfter::kNone;
                if (!ui::ReportUnlessCancelled(hwnd_, win32::ChooseFileToSave(hwnd_, regfile::kConvertFilter, {}, &path, &open_after, {.offer_regkit = true, .overwrite_prompt = false})))
                {
                    return true;
                }
                if (ExportRegFileTab(tab_index, &path, &open_after))
                {
                    entry.action = L"Export .reg tab " + win32ui::FileName(path);
                    entry.new_data = path;
                    AppendHistoryEntry(std::move(entry), &source);
                    OpenSavedFile(path, open_after);
                }
                return true;
            }
            if (!target && !browse_.current_node())
            {
                return true;
            }
            const RegistryNode node = target ? target->node : *browse_.current_node();
            const std::wstring path = registry_path::Build(node);
            std::wstring error;
            std::wstring saved_path;
            win32::OpenAfter open_after = win32::OpenAfter::kNone;
            HistoryEntry entry;
            const auto finish_export = [&] {
                if (!entry.action.empty())
                {
                    entry.key_path = path;
                    AppendHistoryEntry(std::move(entry), target ? &target->source : nullptr);
                    OpenSavedFile(saved_path, open_after);
                }
                else if (!error.empty())
                {
                    ui::ShowError(hwnd_, error);
                }
                return true;
            };
            if (find || (browse_.values().hwnd() && GetFocus() == browse_.values().hwnd()))
            {
                std::vector<std::wstring> selected_values;
                std::vector<std::wstring> selected_keys;
                if (target)
                {
                    for (const auto& value : target->values)
                    {
                        selected_values.push_back(value.name);
                    }
                }
                else
                {
                    for (const ListRow* row : SelectedListRows(browse_.values()))
                    {
                        if (row->kind == rowkind::kValue)
                        {
                            selected_values.push_back(row->extra);
                        }
                        else if (row->kind == rowkind::kKey)
                        {
                            selected_keys.push_back(row->extra);
                        }
                    }
                }
                if (!selected_values.empty() || !selected_keys.empty())
                {
                    const auto dedupe = [](std::vector<std::wstring>& items) {
                        std::unordered_set<std::wstring> seen;
                        std::erase_if(items, [&seen](const std::wstring& item) { return !seen.insert(win32ui::ToLower(item)).second; });
                    };
                    dedupe(selected_values);
                    dedupe(selected_keys);
                    size_t key_count = 0;
                    size_t value_count = 0;
                    std::function<bool()> validate;
                    if (find)
                    {
                        validate = [this, target] { return EnsureSameTarget(*target); };
                    }
                    if (ExportRegFileSelection(hwnd_, node, selected_values, selected_keys, &key_count, &value_count, &error, &saved_path, &open_after, find ? target->ExportPath() : std::wstring(), std::move(validate)))
                    {
                        entry.action = L"Export registry selection";
                        entry.old_data = std::to_wstring(key_count) + L" keys, " + std::to_wstring(value_count) + L" values";
                    }
                    return finish_export();
                }
            }
            const bool allow_hive = session_->mode == RegistryMode::kLocal && node.root != HKEY_CLASSES_ROOT;
            if (ExportRegFile(hwnd_, node, allow_hive, &error, &saved_path, &open_after))
            {
                entry.action = L"Export registry key";
                entry.new_data = path;
            }
            return finish_export();
        }
    case cmd::kFileImportComments:
        {
            std::wstring path;
            static constexpr COMDLG_FILTERSPEC kCommentFilter[] = {{util::TrNoop(L"RegKit Comment Files (*.jsonc)"), L"*.jsonc;*.json"}, {util::TrNoop(L"All Files (*.*)"), L"*.*"}};
            if (!ui::PromptOpenFile(hwnd_, kCommentFilter, &path))
            {
                return true;
            }
            size_t imported = 0;
            std::wstring error;
            if (ImportCommentsFromFile(path, &imported, &error))
            {
                AppendHistoryEntry(L"Import comments " + win32ui::FileName(path), L"", path);
                ui::ShowInfo(hwnd_, util::TrLabel(L"Comments imported", std::to_wstring(imported)));
            }
            else
            {
                ui::ShowError(hwnd_, error.empty() ? std::wstring(util::Tr(L"Failed to import comments.")) : util::TrDetail(L"Failed to import comments.", error));
            }
            return true;
        }
    case cmd::kFileExportComments:
        {
            std::wstring path;
            win32::OpenAfter open_after = win32::OpenAfter::kNone;
            static constexpr COMDLG_FILTERSPEC kCommentFilter[] = {{util::TrNoop(L"RegKit Comment Files (*.jsonc)"), L"*.jsonc"}, {util::TrNoop(L"All Files (*.*)"), L"*.*"}};
            if (!ui::PromptSaveFile(hwnd_, kCommentFilter, &path, &open_after))
            {
                return true;
            }
            if (value_comments_.Save(path))
            {
                AppendHistoryEntry(L"Export comments " + win32ui::FileName(path), L"", path);
                OpenSavedFile(path, open_after);
            }
            else
            {
                ui::ShowError(hwnd_, util::Tr(L"Failed to export comments."));
            }
            return true;
        }
    case cmd::kFileLoadHive:
        {
            if (!EnsureWritable())
            {
                return true;
            }
            if (session_->mode == RegistryMode::kRemote)
            {
                ui::ShowError(hwnd_, util::Tr(L"Loading hives isn't supported for remote registries."));
                return true;
            }
            HKEY root = HKEY_LOCAL_MACHINE;
            if (LoadHive(hwnd_, &root))
            {
                ResetHiveListCache();
                const std::wstring root_name = registry_path::RootName(root);
                AppendHistoryEntry(L"Load hive", L"", root_name);
                SelectTreePath(root_name);
                RefreshTreeSelection();
                UpdateValueListForNode(browse_.current_node());
            }
            return true;
        }
    case cmd::kFileUnloadHive:
        {
            if (!EnsureWritable())
            {
                return true;
            }
            if (session_->mode == RegistryMode::kRemote)
            {
                ui::ShowError(hwnd_, util::Tr(L"Unloading hives isn't supported for remote registries."));
                return true;
            }
            HKEY root = HKEY_LOCAL_MACHINE;
            std::wstring subkey;
            if (browse_.current_node() &&
                (browse_.current_node()->root == HKEY_LOCAL_MACHINE || browse_.current_node()->root == HKEY_USERS))
            {
                root = browse_.current_node()->root;
                subkey = browse_.current_node()->subkey;
            }
            if (subkey.empty() || subkey.find_first_of(L"\\\0", 0, 2) != std::wstring::npos)
            {
                ui::ShowError(hwnd_, util::Tr(L"Select a hive you loaded under HKEY_LOCAL_MACHINE or HKEY_USERS first."));
                return true;
            }
            const RegistrySession* session = session_.get();
            const RegistryTree* tree = &browse_.tree();
            const RegistryNode selected = *browse_.current_node();
            if (ui::PromptKeyChoice(hwnd_, util::Tr(L"Unload this key and all of its subkeys?"), subkey, util::Tr(L"Unload Hive"), util::Tr(L"Unload"), L"", util::Tr(L"Cancel")) != IDYES ||
                !EnsureSameTarget(session, tree, &selected))
            {
                return true;
            }
            std::wstring error;
            key_watcher_.Close();
            if (!UnloadHive(root, subkey, &error))
            {
                WatchCurrentKey();
                if (!error.empty())
                {
                    ui::ShowError(hwnd_, error);
                }
                return true;
            }
            ResetHiveListCache();
            // undo and redo would write into a hive loaded at the same mount later
            session_->undo = {};
            AppendHistoryEntry(L"Unload hive", subkey, L"");
            SelectTreePath(registry_path::RootName(root));
            RefreshTreeSelection();
            UpdateValueListForNode(browse_.current_node());
            return true;
        }
    case cmd::kFileSaveOfflineHive:
        if (!Replacing(session_))
        {
            SaveOfflineRegistry(*session_, true);
        }
        return true;
    case cmd::kFileClearHistoryOnExit:
        settings_.clear_history_on_exit = !settings_.clear_history_on_exit;
        SaveSettings();
        return true;
    case cmd::kFileClearTabsOnExit:
        settings_.clear_tabs_on_exit = !settings_.clear_tabs_on_exit;
        SaveSettings();
        return true;
    case cmd::kFileRestart:
        RequestClose(CloseAction::kRestart);
        return true;
    default:
        return false;
    }
}

bool MainWindow::Impl::HandleViewCommand(int command_id)
{
    const auto toggle = std::ranges::find(kPaneToggles, command_id, &PaneToggle::command);
    if (toggle != std::end(kPaneToggles))
    {
        bool& shown = settings_.*toggle->shown;
        shown = !shown;
        SaveSettings();
        ApplyViewVisibility();
        return true;
    }
    switch (command_id)
    {
    case cmd::kViewRefresh:
        RegistryStore::NoteKeyChange();
        RefreshWholeTree();
        UpdateValueListForNode(browse_.current_node());
        return true;
    case cmd::kViewFocusFilter:
        if (!settings_.show_filter_bar)
        {
            settings_.show_filter_bar = true;
            SaveSettings();
            ApplyViewVisibility();
        }
        if (browse_.filter())
        {
            SetFocus(browse_.filter());
            SendMessageW(browse_.filter(), EM_SETSEL, 0, -1);
        }
        return true;
    case cmd::kTreeToggleExpand:
        {
            if (!browse_.tree().hwnd())
            {
                return true;
            }
            HTREEITEM item = TreeView_GetSelection(browse_.tree().hwnd());
            if (!item)
            {
                return true;
            }
            TVITEMW tvi = {};
            tvi.hItem = item;
            tvi.mask = TVIF_STATE | TVIF_CHILDREN;
            tvi.stateMask = TVIS_EXPANDED;
            if (!TreeView_GetItem(browse_.tree().hwnd(), &tvi))
            {
                return true;
            }
            bool expanded = (tvi.state & TVIS_EXPANDED) != 0;
            bool has_child = TreeView_GetChild(browse_.tree().hwnd(), item) != nullptr || tvi.cChildren != 0;
            if (!expanded && !has_child)
            {
                return true;
            }
            TreeView_Expand(browse_.tree().hwnd(), item, expanded ? TVE_COLLAPSE : TVE_EXPAND);
            return true;
        }
    case cmd::kTreeExpandAll:
        {
            HWND tree = browse_.tree().hwnd();
            HTREEITEM root = tree ? TreeView_GetSelection(tree) : nullptr;
            if (!root)
            {
                return true;
            }
            HCURSOR previous = SetCursor(LoadCursorW(nullptr, IDC_WAIT));
            browse_.tree().SuspendRedraw();
            constexpr int kExpandAllKeyLimit = 5000;
            std::vector<HTREEITEM> pending{root};
            int expanded_keys = 0;
            while (!pending.empty() && expanded_keys < kExpandAllKeyLimit)
            {
                HTREEITEM item = pending.back();
                pending.pop_back();
                TreeView_Expand(tree, item, TVE_EXPAND);
                ++expanded_keys;
                for (HTREEITEM child = TreeView_GetChild(tree, item); child; child = TreeView_GetNextSibling(tree, child))
                {
                    pending.push_back(child);
                }
            }
            const bool truncated = !pending.empty();
            browse_.tree().ResumeRedraw();
            TreeView_EnsureVisible(tree, root);
            SetCursor(previous);
            MarkTreeStateDirty();
            if (truncated)
            {
                ui::ShowWarning(hwnd_, util::TrDetail(L"This key has too many subkeys to expand at once.", util::TrLabel(L"Expanded keys", std::to_wstring(expanded_keys))));
            }
            return true;
        }
    case cmd::kViewSelectAll:
        if (!SelectInFocusedList(false))
        {
            HWND focus = GetFocus();
            if (focus)
            {
                SendMessageW(focus, EM_SETSEL, 0, -1);
            }
        }
        return true;
    case cmd::kEditInvertSelection:
        SelectInFocusedList(true);
        return true;
    case cmd::kViewGridLines:
        SetValueGridEnabled(!settings_.show_value_grid);
        return true;
    case cmd::kViewAutoRefresh:
        settings_.auto_refresh = !settings_.auto_refresh;
        SaveSettings();
        WatchCurrentKey();
        return true;
    case cmd::kViewKeysInList:
        settings_.show_keys_in_list = !settings_.show_keys_in_list;
        UpdateValueListForNode(browse_.current_node());
        SaveSettings();
        return true;
    case cmd::kViewSimulatedKeys:
        settings_.show_simulated_keys = !settings_.show_simulated_keys;
        RefreshTreeSelection();
        UpdateValueListForNode(browse_.current_node());
        SaveSettings();
        return true;
    case cmd::kViewSimpleMode:
        settings_.simple_mode = !settings_.simple_mode;
        SaveSettings();
        BuildMenus();
        ApplyValueColumns();
        ApplyViewVisibility();
        ReloadLocalRoots();
        return true;
    case cmd::kViewExtraHives:
        settings_.show_extra_hives = !settings_.show_extra_hives;
        SaveSettings();
        ReloadLocalRoots();
        return true;
    case cmd::kViewSaveTreeState:
        settings_.save_tree_state = !settings_.save_tree_state;
        if (settings_.save_tree_state)
        {
            StartTreeStateWorker();
            MarkTreeStateDirty();
        }
        else
        {
            tree_state_saver_.Stop();
        }
        SaveSettings();
        return true;
    case cmd::kOptionsSaveTabs:
    case cmd::kOptionsSaveTabsLocal:
    case cmd::kOptionsSaveTabsOffline:
    case cmd::kOptionsSaveTabsRemote:
    case cmd::kOptionsSaveTabsSearch:
    case cmd::kOptionsSaveTabsCompare:
    case cmd::kOptionsSaveTabsRegFile:
        {
            if (command_id == cmd::kOptionsSaveTabs)
            {
                settings_.save_tab_kinds =
                    (settings_.save_tab_kinds & workspace::kSaveTabsAll) == workspace::kSaveTabsAll ? 0 : workspace::kSaveTabsAll;
            }
            else
            {
                settings_.save_tab_kinds ^= 1 << (command_id - cmd::kOptionsSaveTabsLocal);
            }
            if (settings_.save_tab_kinds == 0)
            {
                ClearTabsCache();
            }
            else
            {
                SaveTabs();
            }
            SaveSettings();
            return true;
        }
    case cmd::kOptionsReadOnly:
        settings_.read_only = !settings_.read_only;
        SaveSettings();
        UpdateToolbarStates();
        return true;
    case cmd::kOptionsCompareRegistries:
        StartCompareRegistries();
        return true;
    case cmd::kViewFont:
        {
            const LOGFONTW default_font = win32ui::MessageFontLogFont(0);
            win32ui::FontChoice result;
            if (ui::ReportUnlessCancelled(hwnd_, win32ui::ChooseUiFont(hwnd_, settings_.use_custom_font ? custom_font_ : default_font, default_font, &result)))
            {
                settings_.use_custom_font = !result.use_default;
                custom_font_ = result.font;
                UpdateUIFont();
                SaveSettings();
            }
            return true;
        }
    default:
        return false;
    }
}

bool MainWindow::Impl::HandleTraceDefaultCommand(int command_id)
{
    switch (command_id)
    {
    case cmd::kTraceLoad23H2:
        if (FinishSourceChange(sources_.RemoveTraceByLabel(hwnd_, L"23H2")))
        {
            return true;
        }
        FinishSourceChange(sources_.LoadBundledTrace(hwnd_, L"23H2"));
        return true;
    case cmd::kTraceLoad24H2:
        if (FinishSourceChange(sources_.RemoveTraceByLabel(hwnd_, L"24H2")))
        {
            return true;
        }
        FinishSourceChange(sources_.LoadBundledTrace(hwnd_, L"24H2"));
        return true;
    case cmd::kTraceLoad25H2:
        if (FinishSourceChange(sources_.RemoveTraceByLabel(hwnd_, L"25H2")))
        {
            return true;
        }
        FinishSourceChange(sources_.LoadBundledTrace(hwnd_, L"25H2"));
        return true;
    case cmd::kTraceLoadCustom:
        LoadTraceFromPrompt();
        return true;
    case cmd::kTraceClear:
        FinishSourceChange(sources_.ClearTrace(hwnd_));
        return true;
    case cmd::kDefaultLoadCustom:
        LoadDefaultFromPrompt();
        return true;
    case cmd::kDefaultClear:
        FinishSourceChange(sources_.ClearDefaults(hwnd_));
        return true;
    case cmd::kTraceClearRecent:
    case cmd::kDefaultClearRecent:
        {
            auto& recent = command_id == cmd::kTraceClearRecent ? recent_trace_paths_ : recent_default_paths_;
            recent.Assign({});
            SaveSettings();
            return true;
        }
    case cmd::kDefaultResetEnable:
        settings_.default_reset_enabled = !settings_.default_reset_enabled;
        SaveSettings();
        return true;
    case cmd::kDefaultEditActive:
        {
            const auto saved = sources_.SavedDefaults();
            std::vector<std::wstring> active;
            active.reserve(saved.size());
            std::ranges::transform(saved, std::back_inserter(active), &frame::SourceLists::ActiveDefault::source_path);
            std::wstring content = win32ui::JoinLines(active);
            if (win32ui::PromptText(hwnd_, {.title = util::Tr(L"Edit Active Defaults"), .label = util::Tr(L"One default path per line."), .multiline = true}, &content) == 0)
            {
                if (!std::ranges::equal(active, sources_.SavedDefaults(), {}, {}, &frame::SourceLists::ActiveDefault::source_path))
                {
                    ui::ShowError(hwnd_, util::Tr(L"The active defaults changed. Reopen the list and try again."));
                    return true;
                }
                StartDefaultLoadWorker(&content);
            }
            return true;
        }
    case cmd::kTraceEditActive:
        {
            std::vector<std::wstring> active;
            active.reserve(sources_.traces().size());
            std::ranges::transform(sources_.traces(), std::back_inserter(active), &frame::SourceLists::ActiveTrace::source_path);
            std::wstring content = win32ui::JoinLines(active);
            if (win32ui::PromptText(hwnd_, {.title = util::Tr(L"Edit Active Traces"), .label = util::Tr(L"One trace path per line."), .multiline = true}, &content) == 0)
            {
                if (!std::ranges::equal(active, sources_.traces(), {}, {}, &frame::SourceLists::ActiveTrace::source_path))
                {
                    ui::ShowError(hwnd_, util::Tr(L"The active traces changed. Reopen the list and try again."));
                    return true;
                }
                StartTraceLoadWorker(&content);
            }
            return true;
        }
    case cmd::kTraceGuide:
        ui::ReportUnlessCancelled(hwnd_, win32ui::ShellOpen(hwnd_, L"https://noverse.dev/docs/regkit/guides/wpr-wpa/"));
        return true;
    case cmd::kDefaultEditRecent:
    case cmd::kTraceEditRecent:
        {
            const bool trace = command_id == cmd::kTraceEditRecent;
            auto& recent = trace ? recent_trace_paths_ : recent_default_paths_;
            std::wstring content = win32ui::JoinLines(recent.items());
            const auto title = trace ? util::Tr(L"Edit Recent Traces") : util::Tr(L"Edit Recent Defaults");
            const auto label = trace ? util::Tr(L"One trace path per line.") : util::Tr(L"One default path per line.");
            if (win32ui::PromptText(hwnd_, {.title = title, .label = label, .multiline = true}, &content) == 0)
            {
                recent.Assign(win32ui::SplitLines(content));
                SaveSettings();
            }
            return true;
        }
    default:
        return false;
    }
}

} // namespace regkit
