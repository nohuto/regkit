// Copyright (C) 2026 nohuto
// SPDX-License-Identifier: AGPL-3.0-or-later

#include "frame/window_impl.h"

#include "changes/key_snapshot.h"
#include "dialogs/query_dialog.h"
#include "dialogs/replace_dialog.h"
#include "frame/commands/command_detail.h"
#include "registry/registry_path.h"
#include "registry/value_format.h"
#include "search/replace.h"
#include "ui/feedback.h"
#include "win32/file_dialog.h"
#include "win32/process_rights.h"
#include "win32/registry_view.h"
#include "win32/translation.h"

#include <win32ui/dialog/text_prompt.h>
#include <win32ui/system/paths.h>
#include <win32ui/system/strings.h>

#include <algorithm>
#include <utility>

namespace regkit
{
using namespace command_detail;

void MainWindow::Impl::ShowFavoritesImported(size_t imported)
{
    ui::ShowInfo(hwnd_, imported ? util::TrLabel(L"New favorites imported", std::to_wstring(imported)) : std::wstring(util::Tr(L"There are no new favorites to import.")));
}

const RegistryNode* MainWindow::Impl::FavoriteNode() const
{
    const RegistryNode* node = browse_.current_node();
    return node && session_->mode == RegistryMode::kLocal && !node->simulated && !RegistryStore::IsVirtualRoot(node->root) ? node : nullptr;
}

bool MainWindow::Impl::HandleFavoritesCommand(int command_id)
{
    static constexpr COMDLG_FILTERSPEC kFavoritesFilter[] = {{util::TrNoop(L"Favorites Files (*.txt)"), L"*.txt"}, {util::TrNoop(L"All Files (*.*)"), L"*.*"}};
    std::wstring error;
    switch (command_id)
    {
    case cmd::kFavoritesAdd:
    case cmd::kFavoritesRemove:
        {
            const RegistryNode* node = FavoriteNode();
            if (!node)
            {
                return true;
            }
            const auto update = command_id == cmd::kFavoritesAdd ? FavoritesStore::Add : FavoritesStore::Remove;
            if (update({registry_path::JoinSubkey(node->root_name, node->subkey), {}, node->view}, &error))
            {
                RefreshFavoritesCache();
            }
            return true;
        }
    case cmd::kFavoritesEdit:
        {
            error = RefreshFavoritesCache();
            if (!favorites_loaded_)
            {
                ui::ShowError(hwnd_, util::TrDetail(L"RegKit couldn't read this file and didn't use it.", error));
                return true;
            }
            const auto original = favorites_cache_;
            std::vector<std::wstring> lines;
            for (const auto& favorite : original)
            {
                lines.push_back(favorite.Line());
            }
            std::wstring content = win32ui::JoinLines(lines);
            if (win32ui::PromptText(hwnd_, {.title = util::Tr(L"Edit Favorites"), .label = util::Tr(L"Each line should include one key."), .multiline = true}, &content) == 0)
            {
                if (!FavoritesStore::Save(original, content, &error))
                {
                    ui::ShowError(hwnd_, util::TrDetail(L"Failed to save favorites.", error));
                    return true;
                }
                RefreshFavoritesCache();
            }
            return true;
        }
    case cmd::kFavoritesImport:
        {
            std::wstring path;
            if (!ui::PromptOpenFile(hwnd_, kFavoritesFilter, &path))
            {
                return true;
            }
            workspace::FavoriteImport imported;
            if (!FavoritesStore::ImportFromFile(path, &imported, &error))
            {
                ui::ShowError(hwnd_, util::TrDetail(L"Failed to import favorites.", error));
                return true;
            }
            RefreshFavoritesCache();
            AppendHistoryEntry(L"Import favorites " + win32ui::FileName(path), L"", path);
            ShowFavoritesImported(imported.added);
            return true;
        }
    case cmd::kFavoritesImportRegEdit:
        {
            workspace::FavoriteImport imported;
            if (!FavoritesStore::ImportFromRegEdit(&imported, &error))
            {
                ui::ShowError(hwnd_, error.empty() ? util::Tr(L"Failed to import RegEdit favorites.") : error);
                return true;
            }
            if (imported.added > 0)
            {
                RefreshFavoritesCache();
            }
            AppendHistoryEntry(L"Import RegEdit favorites", L"", std::to_wstring(imported.added) + L" favorites");
            ShowFavoritesImported(imported.added);
            return true;
        }
    case cmd::kFavoritesExport:
        {
            std::wstring path;
            win32::OpenAfter open_after = win32::OpenAfter::kNone;
            if (!ui::PromptSaveFile(hwnd_, kFavoritesFilter, &path, &open_after))
            {
                return true;
            }
            if (!FavoritesStore::ExportToFile(path, &error))
            {
                ui::ShowError(hwnd_, util::TrDetail(L"Failed to export favorites.", error));
            }
            else
            {
                AppendHistoryEntry(L"Export favorites " + win32ui::FileName(path), L"", path);
                OpenSavedFile(path, open_after);
            }
            return true;
        }
    default:
        return false;
    }
}

RegistryNode MainWindow::Impl::SelectedKeyNode() const
{
    const ListRow* row = SelectedValueRow(browse_.values());
    return row && row->kind == rowkind::kKey && !row->extra.empty() ? ChildNode(*browse_.current_node(), row->extra) : *browse_.current_node();
}

void MainWindow::Impl::CaptureKeyForPaste(const RegistryNode& node)
{
    auto hold = std::make_shared<SourceHold>();
    hold->sessions.push_back(session_);
    RegistryNode source = node;
    source.root = hold->Hold(source.root);
    auto snapshot = std::make_shared<changes::KeySnapshot>(changes::KeySnapshot{.complete = false});
    key_copy_session_.StartOrRun(L"KeyCopyThread", [source, hold, snapshot](uint64_t, std::atomic_bool& cancel) {
        *snapshot = changes::CaptureKey(source, false, &cancel);
    });
    clipboard_.value.reset();
    clipboard_.key_snapshot = std::move(snapshot);
}

bool MainWindow::Impl::HandleClipboardCommand(int command_id)
{
    switch (command_id)
    {
    case cmd::kEditCopyKey:
        {
            std::wstring name;
            const ListRow* row = SelectedValueRow(browse_.values());
            if (row && row->kind == rowkind::kKey)
            {
                name = row->name;
            }
            else if (browse_.current_node())
            {
                name = registry_path::DisplayName(LeafName(*browse_.current_node()));
            }
            if (!name.empty())
            {
                ui::CopyText(hwnd_, name);
            }
            return true;
        }
    case cmd::kEditCopyValueName:
        {
            const std::vector<const ListRow*> selected_rows = SelectedListRows(browse_.values());
            if (selected_rows.size() != 1 || selected_rows.front()->kind != rowkind::kValue)
            {
                return true;
            }
            const ListRow* row = selected_rows.front();
            ui::CopyText(hwnd_, row->extra.empty() ? L"(Default)" : registry_path::DisplayName(row->extra));
            return true;
        }
    case cmd::kEditCopyValueData:
        {
            if (!browse_.current_node())
            {
                return true;
            }
            const ListRow* row = SelectedValueRow(browse_.values());
            if (!row || row->kind != rowkind::kValue)
            {
                return true;
            }
            if (row->simulated)
            {
                return true;
            }
            RegistryValue entry;
            if (!GetValueEntry(*browse_.current_node(), row->extra, &entry))
            {
                ui::ShowError(hwnd_, util::Tr(L"Failed to read value."));
                return true;
            }
            std::wstring data =
                value_format::DisplayData(entry.type, entry.data.data(), static_cast<DWORD>(entry.data.size()));
            ui::CopyText(hwnd_, data);
            return true;
        }
    case cmd::kEditCopyKeyPath:
    case cmd::kEditCopyKeyPathAbbrev:
    case cmd::kEditCopyKeyPathRegEdit:
    case cmd::kEditCopyKeyPathRegFile:
    case cmd::kEditCopyKeyPathPowerShell:
    case cmd::kEditCopyKeyPathPowerShellProvider:
    case cmd::kEditCopyKeyPathEscaped:
    case cmd::kEditCopyKeyPathNative:
    case cmd::kEditCopyKeyPathNativeResolved:
        {
            if (!browse_.current_node())
            {
                return true;
            }
            std::wstring path = registry_path::Build(*browse_.current_node());
            const ListRow* row = SelectedValueRow(browse_.values());
            if (row && row->kind == rowkind::kKey && !row->extra.empty())
            {
                path += L"\\" + row->name;
            }
            CopyKeyPathAs(command_id, SelectedKeyNode(), path);
            return true;
        }
    case cmd::kEditCopy:
        {
            const auto clear_clipboard = [this] {
                key_copy_session_.Cancel();
                clipboard_ = {};
            };
            const auto capture_row = [this, &clear_clipboard](const ListRow* row) {
                const RegistryNode& node = *browse_.current_node();
                clear_clipboard();
                if (row && row->kind == rowkind::kValue)
                {
                    RegistryValue value;
                    if (!GetValueEntry(node, row->extra, &value))
                    {
                        return false;
                    }
                    clipboard_.value = std::move(value);
                }
                else if (row && row->kind == rowkind::kKey)
                {
                    CaptureKeyForPaste(ChildNode(node, row->extra));
                    clipboard_.name = row->extra;
                }
                clipboard_.source_parent = node;
                return true;
            };
            HWND focus = GetFocus();
            if (focus == browse_.tree().hwnd() && browse_.current_node())
            {
                const RegistryNode& node = *browse_.current_node();
                if (node.subkey.empty())
                {
                    clear_clipboard();
                }
                else
                {
                    RegistryNode parent = node;
                    parent.subkey = registry_path::Parent(node.subkey);
                    CaptureKeyForPaste(node);
                    clipboard_.source_parent = parent;
                    clipboard_.name = LeafName(node);
                }
                ui::CopyText(hwnd_, registry_path::Build(node));
                return true;
            }
            if (focus == browse_.values().hwnd() || focus == search_results_list_ || focus == history_list_)
            {
                HWND list = focus;
                int selected = ListView_GetSelectedCount(list);
                if (selected > 0)
                {
                    std::wstring text = win32ui::SelectedRowsText(list);
                    if (!text.empty())
                    {
                        ui::CopyText(hwnd_, text);
                    }
                    if (list == browse_.values().hwnd())
                    {
                        clear_clipboard();
                        if (selected == 1 && browse_.current_node())
                        {
                            capture_row(SelectedValueRow(browse_.values()));
                        }
                    }
                    return true;
                }
            }
            if (!browse_.current_node())
            {
                return true;
            }
            const ListRow* row = SelectedValueRow(browse_.values());
            if (!capture_row(row))
            {
                ui::ShowError(hwnd_, util::Tr(L"Failed to read value."));
                return true;
            }
            const bool key_row = row && row->kind == rowkind::kKey;
            ui::CopyText(hwnd_, row && row->kind == rowkind::kValue ? row->name : registry_path::Build(key_row ? ChildNode(*browse_.current_node(), row->extra) : *browse_.current_node()));
            return true;
        }
    default:
        return false;
    }
}

bool MainWindow::Impl::HandleEditToolsCommand(int command_id)
{
    switch (command_id)
    {
    case cmd::kEditGoTo:
        if (browse_.address())
        {
            SetFocus(browse_.address());
            SendMessageW(browse_.address(), EM_SETSEL, 0, -1);
        }
        return true;
    case cmd::kEditPermissions:
    case cmd::kEditKeyInfo:
    case cmd::kEditOpenSourceHive:
        if (command_id == cmd::kEditPermissions && !EnsureWritable())
        {
            return true;
        }
        if (browse_.current_node())
        {
            const RegistryNode node = SelectedKeyNode();
            if (command_id == cmd::kEditPermissions)
            {
                ShowPermissionsDialog(node);
            }
            else if (command_id == cmd::kEditKeyInfo)
            {
                ShowKeyInfoDialog(node);
            }
            else
            {
                KeyDetails details;
                const std::wstring source = RegistryStore::QueryKeyDetails(node, &details) ? registry_path::ClassesSourcePath(details.native.native_name, util::GetCurrentUserSidString()) : std::wstring();
                if (source.empty() || !SelectTreePath(source))
                {
                    ui::ShowError(hwnd_, util::TrDetail(L"The source key couldn't be opened.", registry_path::Build(node)));
                }
            }
        }
        return true;
    case cmd::kEditFind:
        {
            SearchDialogResult options;
            options.criteria.search_keys = false;
            workspace::DialogState state = LoadDialogState();
            workspace::DialogFields last(&state, false);
            SearchDialogFields(last, &options);
            SearchSources sources;
            sources.traces = !settings_.simple_mode && !sources_.traces().empty();
            sources.defaults = !settings_.simple_mode && !sources_.defaults().empty();
            sources.registry_root = !settings_.simple_mode && registry_root_.get() != nullptr;
            sources.anomalies = !settings_.simple_mode;
            sources.offline = session_->mode == RegistryMode::kOffline && !session_->roots.empty();
            sources.reg_files = std::any_of(tabs_.begin(), tabs_.end(), [](const TabEntry& tab) {
                return tab.kind == TabEntry::Kind::kRegFile && !tab.reg_file_roots.empty();
            });
            sources.remote = static_cast<bool>(session_->remote_hklm);
            sources.extra_hives = settings_.show_extra_hives;
            if (ShowSearchDialog(hwnd_, &options, sources))
            {
                const auto before = state;
                workspace::DialogFields store(&state, true);
                SearchDialogFields(store, &options);
                ui::ReportSaveFailure(hwnd_, workspace::DialogStatePath(), workspace::SaveDialogState(state, before));
                StartSearch(options);
            }
            return true;
        }
    default:
        return false;
    }
}

bool MainWindow::Impl::HandleChangeHistoryCommand(int command_id)
{
    switch (command_id)
    {
    case cmd::kEditPaste:
        {
            if (!EnsureWritable())
            {
                return true;
            }
            if (!browse_.current_node())
            {
                return true;
            }
            if (clipboard_.value)
            {
                bool same_parent = SameNode(*browse_.current_node(), clipboard_.source_parent);
                RegistryValue new_value = *clipboard_.value;
                std::wstring& base_name = new_value.name;
                if (same_parent)
                {
                    if (base_name.empty())
                    {
                        base_name = L"Default - Copy";
                    }
                    else
                    {
                        base_name += L" - Copy";
                    }
                }
                LONG status = MakeUniqueValueName(*browse_.current_node(), &new_value.name);
                if (status == ERROR_SUCCESS)
                {
                    status = RegistryStore::SetValue(*browse_.current_node(), new_value.name, new_value.type, new_value.data);
                }
                if (status != ERROR_SUCCESS)
                {
                    ui::ShowError(hwnd_, util::TrError(L"Failed to paste value.", status));
                }
                else
                {
                    std::wstring data_text = value_format::Data(new_value.type, new_value.data.data(), static_cast<DWORD>(new_value.data.size()));
                    AppendValueHistoryEntry(L"Create value " + new_value.name, L"", data_text, *browse_.current_node(), new_value.name, HistoryEntry::RevertKind::kDeleteValue);
                    MarkOfflineDirty();
                    changes::UndoOperation op;
                    op.type = changes::UndoOperation::Type::kCreateValue;
                    op.node = *browse_.current_node();
                    op.new_value = std::move(new_value);
                    PushUndo(std::move(op));
                    UpdateValueListForNode(browse_.current_node());
                }
                return true;
            }
            if (clipboard_.key_snapshot)
            {
                key_copy_session_.Join();
                if (!clipboard_.key_snapshot->complete)
                {
                    ui::ShowError(hwnd_, util::TrDetail(L"The key information couldn't be read.", registry_path::Build(ChildNode(clipboard_.source_parent, clipboard_.name))));
                    return true;
                }
                bool same_parent = SameNode(*browse_.current_node(), clipboard_.source_parent);
                std::wstring base_name = clipboard_.name;
                if (same_parent && !base_name.empty())
                {
                    base_name += L" - Copy";
                }
                const std::optional<std::wstring> unique = MakeUniqueKeyName(*browse_.current_node(), base_name);
                if (!unique)
                {
                    ui::ShowError(hwnd_, util::Tr(L"Failed to paste key."));
                    return true;
                }
                changes::KeySnapshot snapshot = *clipboard_.key_snapshot;
                snapshot.name = *unique;
                bool changed = false;
                const LONG status = changes::RestoreKey(*browse_.current_node(), snapshot, &changed, nullptr, true);
                if (status == ERROR_SUCCESS)
                {
                    AppendHistoryEntry(L"Create key " + *unique, L"", L"");
                    MarkOfflineDirty();
                    changes::UndoOperation op;
                    op.type = changes::UndoOperation::Type::kCreateKey;
                    op.node = *browse_.current_node();
                    op.key_snapshot = std::move(snapshot);
                    PushUndo(std::move(op));
                }
                else if (changed)
                {
                    MarkOfflineDirty();
                }
                RefreshTreeSelection();
                UpdateValueListForNode(browse_.current_node());
                if (status != ERROR_SUCCESS)
                {
                    ui::ShowError(hwnd_, changed ? util::TrError(L"Failed to paste key. The partial key couldn't be removed.", status) : util::TrError(L"Failed to paste key.", status));
                }
                return true;
            }
            return true;
        }
    case cmd::kEditReplace:
        {
            if (!EnsureWritable())
            {
                return true;
            }
            search::ReplaceOptions options;
            workspace::DialogState state = LoadDialogState();
            workspace::DialogFields last(&state, false);
            ReplaceDialogFields(last, &options);
            const std::optional<RegistryNode> selected = browse_.current_node() ? std::optional<RegistryNode>(*browse_.current_node()) : std::nullopt;
            if (options.start_key.empty() && selected)
            {
                options.start_key = registry_path::Build(*selected);
            }
            const RegistrySession* session = session_.get();
            const RegistryTree* tree = &browse_.tree();
            if (!ShowReplaceDialog(hwnd_, &options))
            {
                return true;
            }
            const RegistryNode* scope = options.start_key.empty() && selected ? &*selected : nullptr;
            if (!EnsureSameTarget(session, tree, scope))
            {
                return true;
            }
            const auto before = state;
            workspace::DialogFields store(&state, true);
            ReplaceDialogFields(store, &options);
            ui::ReportSaveFailure(hwnd_, workspace::DialogStatePath(), workspace::SaveDialogState(state, before));
            if (EnsureSameTarget(session, tree, scope))
            {
                StartReplace(options);
            }
            return true;
        }
    case cmd::kEditUndo:
    case cmd::kEditRedo:
        {
            if (!EnsureWritable())
            {
                return true;
            }
            const bool redo = command_id == cmd::kEditRedo;
            // the stack transition comes before the error dialog, its modal loop can switch tabs or push newer operations
            const std::shared_ptr<RegistrySession> session = session_;
            auto operation = session->undo.Take(redo);
            if (!operation)
            {
                return true;
            }
            size_t replayed = 0;
            bool left_both_names = false;
            LONG error = ERROR_GEN_FAILURE;
            const ReplayResult result = ApplyUndoOperation(*operation, redo, &replayed, &left_both_names, &error);
            const auto type = operation->type;
            const bool moved = result == ReplayResult::kSuccess || (result == ReplayResult::kPartial && type == changes::UndoOperation::Type::kReplaceKey);
            if (type == changes::UndoOperation::Type::kGroup && (result == ReplayResult::kPartial || (result == ReplayResult::kCancelled && replayed)))
            {
                session->undo.CompletePartial(std::move(*operation), replayed, redo, left_both_names);
            }
            // without a redo image the volatile keys need another undo attempt
            else if (result == ReplayResult::kPartial && type == changes::UndoOperation::Type::kReplaceKey && !operation->hive_after)
            {
                session->undo.Push(std::move(*operation));
            }
            else if (!left_both_names && redo == moved)
            {
                session->undo.CompleteRedo(std::move(*operation));
            }
            else if (!left_both_names)
            {
                session->undo.CompleteUndo(std::move(*operation));
            }
            UpdateToolbarStates();
            if (left_both_names)
            {
                ui::ShowError(hwnd_, util::TrError(L"The value was copied to the new name but the old name couldn't be removed. Both names now exist.", error));
            }
            else if (result != ReplayResult::kSuccess && result != ReplayResult::kCancelled)
            {
                ui::ShowError(hwnd_, redo ? util::TrError(L"The change couldn't be redone.", error) : util::TrError(L"The change couldn't be undone.", error));
            }
            return true;
        }
    default:
        return false;
    }
}

bool MainWindow::Impl::HandleRegistryNavigationCommand(int command_id)
{
    switch (command_id)
    {
    case cmd::kRegistryLocal:
        OpenLocalRegistryTab();
        return true;
    case cmd::kRegistryLocal32:
        OpenLocalRegistryTab(win32::kAlternateRegistryView);
        return true;
    case cmd::kRegistryOtherView:
        GoToOtherView();
        return true;
    case cmd::kEditGoToVirtualStore:
    case cmd::kEditGoToGlobalKey:
        {
            const std::wstring target = command_id == cmd::kEditGoToVirtualStore ? VirtualStoreTarget() : GlobalKeyTarget();
            if (!target.empty())
            {
                NavigateToResolvedExternalJump(target, L"");
            }
            return true;
        }
    case cmd::kRegistryNetwork:
        SwitchToRemoteRegistry();
        return true;
    case cmd::kRegistryOffline:
        SwitchToOfflineRegistry();
        return true;
    case cmd::kNavBack:
        NavigateBack();
        return true;
    case cmd::kNavForward:
        NavigateForward();
        return true;
    case cmd::kNavUp:
        NavigateUp();
        return true;
    default:
        return false;
    }
}

void MainWindow::Impl::CopyKeyPathAs(int command_id, const RegistryNode& node, const std::wstring& path)
{
    std::wstring text;
    if (command_id == cmd::kEditCopyKeyPathNative || command_id == cmd::kEditCopyKeyPathNativeResolved)
    {
        // the merged classes root and the 32 bit view redirect paths, only the opened key knows its location
        const bool unresolved = command_id == cmd::kEditCopyKeyPathNative;
        text = unresolved && !node.view ? registry_path::BuildNative(node) : std::wstring();
        KeyDetails details;
        if (text.empty() && RegistryStore::QueryKeyDetails(node, &details, unresolved))
        {
            text = std::move(details.native.native_name);
        }
        if (text.empty())
        {
            text = registry_path::BuildNative(node);
        }
        text = registry_path::DisplayName(text);
    }
    else if (!path.empty())
    {
        registry_path::Style style = registry_path::Style::kFull;
        switch (command_id)
        {
        case cmd::kEditCopyKeyPathAbbrev:
            style = registry_path::Style::kAbbreviated;
            break;
        case cmd::kEditCopyKeyPathRegEdit:
            style = registry_path::Style::kRegEditAddress;
            break;
        case cmd::kEditCopyKeyPathRegFile:
            style = registry_path::Style::kRegFileHeader;
            break;
        case cmd::kEditCopyKeyPathPowerShell:
            style = registry_path::Style::kPowerShellDrive;
            break;
        case cmd::kEditCopyKeyPathPowerShellProvider:
            style = registry_path::Style::kPowerShellProvider;
            break;
        case cmd::kEditCopyKeyPathEscaped:
            style = registry_path::Style::kEscaped;
            break;
        default:
            break;
        }
        const std::wstring tree_root = session_->mode == RegistryMode::kLocal ? L"Computer" : TreeRootLabel();
        text = registry_path::Format(path, style, tree_root);
    }
    if (!text.empty())
    {
        ui::CopyText(hwnd_, text);
    }
}

}
