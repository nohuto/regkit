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
#include "win32/process_rights.h"
#include "win32/registry_view.h"
#include "win32/translation.h"

#include <win32ui/dialog/message_dialog.h>
#include <win32ui/list_view/list_view.h>

#include <algorithm>
#include <utility>

namespace regkit
{
using namespace command_detail;

RegistryNode MainWindow::Impl::SelectedKeyNode() const
{
    const ListRow* row = GetFocus() == browse_.tree().hwnd() ? nullptr : SelectedValueRow(browse_.values());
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

bool MainWindow::Impl::CaptureValueForPaste(const ValueTarget& target)
{
    if (target.values.front().simulated)
    {
        return false;
    }
    RegistryValue value;
    if (!RegistryStore::QueryValue(target.node, target.values.front().name, &value))
    {
        return false;
    }
    clipboard_.source_parent = target.node;
    clipboard_.value = std::move(value);
    return true;
}

void MainWindow::Impl::CopyListSelection(HWND list)
{
    const std::wstring text = win32ui::SelectedRowsText(list);
    if (!text.empty())
    {
        win32ui::CopyTextOrShowError(hwnd_, text);
    }
}

bool MainWindow::Impl::HandleClipboardCommand(int command_id, const ValueTarget* target)
{
    switch (command_id)
    {
    case cmd::kEditCopyKey:
        if (browse_.current_node())
        {
            win32ui::CopyTextOrShowError(hwnd_, registry_path::DisplayName(LeafName(SelectedKeyNode())));
        }
        return true;
    case cmd::kEditCopyValueName:
        {
            if (!target || target->values.size() != 1)
            {
                return true;
            }
            const auto& name = target->values.front().name;
            win32ui::CopyTextOrShowError(hwnd_, name.empty() ? L"(Default)" : registry_path::DisplayName(name));
            return true;
        }
    case cmd::kEditCopyValueData:
        {
            if (!target || target->values.size() != 1 || target->values.front().simulated)
            {
                return true;
            }
            RegistryValue entry;
            bool absent = false;
            if (!GetValueEntry(target->node, target->values.front().name, &entry, &absent) || (absent && !target->tab_id))
            {
                ui::ShowError(hwnd_, util::Tr(L"Failed to read value."));
                return true;
            }
            std::wstring data =
                value_format::DisplayData(entry.type, entry.data.data(), static_cast<DWORD>(entry.data.size()));
            win32ui::CopyTextOrShowError(hwnd_, data);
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
        if (browse_.current_node())
        {
            const RegistryNode node = SelectedKeyNode();
            CopyKeyPathAs(command_id, node, registry_path::Build(node));
        }
        return true;
    case cmd::kEditCopy:
        {
            const auto clear_clipboard = [this] {
                key_copy_session_.Cancel();
                clipboard_ = {};
            };
            const auto capture_row = [this, target, &clear_clipboard](const ListRow* row) {
                clear_clipboard();
                if (target && target->values.size() == 1)
                {
                    return CaptureValueForPaste(*target);
                }
                if (row && row->kind == rowkind::kKey && browse_.current_node())
                {
                    const RegistryNode& node = *browse_.current_node();
                    CaptureKeyForPaste(ChildNode(node, row->extra));
                    clipboard_.name = row->extra;
                    clipboard_.source_parent = node;
                }
                return true;
            };
            const bool find = target ? !target->tab_id : IsSearchTabSelected();
            HWND focus = find ? search_results_list_ : GetFocus();
            if (!find && focus == browse_.tree().hwnd() && browse_.current_node())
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
                win32ui::CopyTextOrShowError(hwnd_, registry_path::Build(node));
                return true;
            }
            if (focus == browse_.values().hwnd() || focus == search_results_list_ || focus == history_list_)
            {
                HWND list = focus;
                int selected = ListView_GetSelectedCount(list);
                if (selected > 0)
                {
                    CopyListSelection(list);
                    if (find || list == browse_.values().hwnd())
                    {
                        if (selected == 1 && (!find || target))
                        {
                            capture_row(target ? nullptr : SelectedValueRow(browse_.values()));
                        }
                        else
                        {
                            clear_clipboard();
                        }
                        if (find)
                        {
                            UpdateToolbarStates();
                        }
                    }
                    return true;
                }
            }
            if (find || focus == history_list_ || !browse_.current_node())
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
            win32ui::CopyTextOrShowError(hwnd_, row && row->kind == rowkind::kValue ? row->name : registry_path::Build(key_row ? ChildNode(*browse_.current_node(), row->extra) : *browse_.current_node()));
            return true;
        }
    default:
        return false;
    }
}

bool MainWindow::Impl::HandleEditToolsCommand(int command_id, const ValueTarget* target)
{
    switch (command_id)
    {
    case cmd::kEditGoTo:
        if (IsWindowEnabled(browse_.address()))
        {
            if (!settings_.show_address_bar)
            {
                HandleViewCommand(cmd::kViewAddressBar);
            }
            SetFocus(browse_.address());
            SendMessageW(browse_.address(), EM_SETSEL, 0, -1);
        }
        return true;
    case cmd::kEditPermissions:
    case cmd::kEditKeyInfo:
    case cmd::kEditOpenSourceHive:
        if (command_id == cmd::kEditPermissions && !EnsureWritable(target))
        {
            return true;
        }
        if (target || browse_.current_node())
        {
            const RegistryNode node = target ? target->node : SelectedKeyNode();
            if (command_id == cmd::kEditPermissions)
            {
                ShowPermissionsDialog(node, target);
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
            using Kind = search::Source::Kind;
            const auto owner = std::ranges::find(tabs_, &browse_.tree(), &TabEntry::tree);
            const Kind kind = owner == tabs_.end() ? Kind::kLocal : TabSource(*owner).kind;
            const bool reg_files = options.preferences.reg_files;
            options.preferences.offline_hives |= kind == Kind::kOffline;
            options.preferences.reg_files |= kind == Kind::kRegFile;
            options.preferences.remote_registry |= kind == Kind::kRemote;
            const auto session = session_;
            const RegistryTree* tree = &browse_.tree();
            const auto selected = browse_.current_node() ? std::optional(*browse_.current_node()) : std::nullopt;
            SearchSources sources;
            sources.roots = browse_.roots();
            sources.traces = !settings_.simple_mode && !sources_.traces().empty();
            sources.defaults = !settings_.simple_mode && !sources_.defaults().empty();
            sources.registry_root = !settings_.simple_mode && registry_root_.get() != nullptr;
            sources.anomalies = !settings_.simple_mode;
            sources.offline = session->mode == RegistryMode::kOffline && !session->roots.empty();
            sources.reg_files = std::any_of(tabs_.begin(), tabs_.end(), [](const TabEntry& tab) {
                return tab.kind == TabEntry::Kind::kRegFile && (tab.reg_file_loading || (tab.session ? !tab.session->roots.empty() : !tab.reg_file_path.empty()));
            });
            sources.remote = static_cast<bool>(session->remote_hklm);
            sources.extra_hives = settings_.show_extra_hives;
            if (ShowSearchDialog(hwnd_, &options, sources))
            {
                // ticked for this tab only, other tabs keep the last choice
                options.preferences.reg_files &= reg_files || kind != Kind::kRegFile;
                workspace::DialogFields store(&state, true);
                SearchDialogFields(store, &options);
                ui::ReportSaveFailure(hwnd_, workspace::DialogStatePath(), workspace::SaveDialogState(state));
                const RegistryNode* scope = selected && options.start_key.empty() ? &*selected : nullptr;
                if (options.scope != SearchScope::kCurrentKey || EnsureSameTarget(session.get(), tree, scope))
                {
                    StartSearch(options);
                }
            }
            return true;
        }
    default:
        return false;
    }
}

bool MainWindow::Impl::HandleChangeHistoryCommand(int command_id, const ValueTarget* target)
{
    switch (command_id)
    {
    case cmd::kEditPaste:
        {
            if (!EnsureWritable(target))
            {
                return true;
            }
            if (target && clipboard_.value)
            {
                RegistryValue new_value = *clipboard_.value;
                if (SameNode(target->node, clipboard_.source_parent))
                {
                    new_value.name = new_value.name.empty() ? L"Default - Copy" : new_value.name + L" - Copy";
                }
                CreateValue(*target, std::move(new_value), true);
                return true;
            }
            if (clipboard_.key_snapshot && browse_.current_node())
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
                    MarkOfflineDirty();
                    changes::UndoOperation op;
                    op.type = changes::UndoOperation::Type::kCreateKey;
                    op.node = *browse_.current_node();
                    op.key_snapshot = std::move(snapshot);
                    AppendHistoryEntry(StepHistoryEntry(op, true));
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
                    win32ui::ShowError(hwnd_, changed ? util::Tr(L"Failed to paste key. The partial key couldn't be removed.") : util::Tr(L"Failed to paste key."), status);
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
            if (selected && (options.start_key.empty() || (options.start_key == registry_path::Build(*selected) && options.start_node.subkey == selected->subkey)))
            {
                options.start_key = registry_path::Build(*selected);
                options.start_node = *selected;
            }
            const auto session = session_;
            const RegistryTree* tree = &browse_.tree();
            const auto roots = browse_.roots();
            const auto source = HistorySource();
            if (!ShowReplaceDialog(hwnd_, &options, roots))
            {
                return true;
            }
            const RegistryNode* scope = selected && (options.start_key.empty() || SameNode(options.start_node, *selected)) ? &*selected : nullptr;
            if (!EnsureSameTarget(session.get(), tree, scope))
            {
                return true;
            }
            workspace::DialogFields store(&state, true);
            ReplaceDialogFields(store, &options);
            ui::ReportSaveFailure(hwnd_, workspace::DialogStatePath(), workspace::SaveDialogState(state));
            if (EnsureSameTarget(session.get(), tree, scope))
            {
                StartReplace(options, source);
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
            search::Source source = CurrentTabSource();
            if (SearchTab* tab = ShownSearchTab())
            {
                const TabEntry* owner = SearchUndoOwner(*tab);
                if (!owner)
                {
                    return true;
                }
                source = TabSource(*owner);
            }
            // stack transition before the error dialog, its modal loop can switch tabs or push newer operations
            const std::shared_ptr<RegistrySession> session = session_;
            auto operation = session->undo.Take(redo);
            if (!operation)
            {
                return true;
            }
            size_t replayed = 0;
            bool left_both_names = false;
            std::wstring temporary;
            LONG error = ERROR_GEN_FAILURE;
            const ReplayResult result = ApplyUndoOperation(*operation, redo, source, &replayed, &left_both_names, &temporary, &error);
            const bool drop_rename = left_both_names || !temporary.empty();
            const auto type = operation->type;
            const bool moved = result == ReplayResult::kSuccess || (result == ReplayResult::kPartial && type == changes::UndoOperation::Type::kReplaceKey);
            if (type == changes::UndoOperation::Type::kGroup && (result == ReplayResult::kPartial || (result == ReplayResult::kCancelled && replayed)))
            {
                session->undo.CompletePartial(std::move(*operation), replayed, redo, drop_rename);
            }
            // without a redo image the volatile keys need another undo attempt
            else if (result == ReplayResult::kPartial && type == changes::UndoOperation::Type::kReplaceKey && !operation->hive_after)
            {
                session->undo.Push(std::move(*operation));
            }
            else if (!drop_rename && redo == moved)
            {
                session->undo.CompleteRedo(std::move(*operation));
            }
            else if (!drop_rename)
            {
                session->undo.CompleteUndo(std::move(*operation));
            }
            UpdateToolbarStates();
            if (left_both_names && temporary.empty())
            {
                win32ui::ShowError(hwnd_, util::Tr(L"The value was copied to the new name but the old name couldn't be removed. Both names now exist."), error);
            }
            else if (result != ReplayResult::kSuccess && result != ReplayResult::kCancelled)
            {
                std::wstring message = redo ? util::TrError(L"The change couldn't be redone.", error) : util::TrError(L"The change couldn't be undone.", error);
                if (!temporary.empty())
                {
                    message += L"\n" + util::TrLabel(L"Temporary name", registry_path::DisplayName(temporary));
                }
                ui::ShowError(hwnd_, message);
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
        // HKCR and the 32 bit view redirect paths, only the opened key knows its location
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
        win32ui::CopyTextOrShowError(hwnd_, text);
    }
}

} // namespace regkit
