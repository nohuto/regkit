// Copyright (C) 2026 nohuto
// SPDX-License-Identifier: AGPL-3.0-or-later

#include "frame/commands/command_detail.h"
#include "frame/window_impl.h"
#include "registry/resource_list.h"
#include "win32/text_transform.h"
#include "win32/translation.h"

#include <win32ui/system/error_text.h>

#include <algorithm>

namespace regkit
{
using namespace command_detail;

namespace
{

std::wstring NativeTargetPath(std::wstring_view path)
{
    const std::wstring normalized = registry_path::Normalize(path, util::GetCurrentUserSidString());
    const size_t split = normalized.find(L'\\');
    RegistryNode node;
    node.root = registry_path::RootFromName(std::wstring_view(normalized).substr(0, split));
    if (split != std::wstring::npos)
    {
        node.subkey = normalized.substr(split + 1);
    }
    return registry_path::BuildNative(node, true);
}

}

bool MainWindow::Impl::HandleMutationCommand(int command_id)
{
    if (command_id == cmd::kEditResetDefault ||
        (command_id >= cmd::kResetDefaultBase && command_id <= cmd::kResetDefaultMax))
    {
        return HandleResetDefaultCommand(command_id);
    }
    switch (command_id)
    {
    case cmd::kNewSymbolicLink:
        {
            if (!EnsureWritable() || !browse_.current_node())
            {
                return true;
            }
            if (session_->mode != RegistryMode::kLocal)
            {
                ui::ShowWarning(hwnd_, util::Tr(L"Symbolic links can only be created in the local registry."));
                return true;
            }
            const bool from_list = GetFocus() == browse_.values().hwnd();
            const RegistryNode node = *browse_.current_node();
            const RegistrySession* session = session_.get();
            const RegistryTree* tree = &browse_.tree();
            editors::SymbolicLinkResult link;
            if (!editors::PromptSymbolicLink(hwnd_, MakeUniqueKeyName(node, L"New Link").value_or(L"New Link"), &link))
            {
                return true;
            }
            const std::wstring native = NativeTargetPath(link.target);
            if (native.empty())
            {
                ui::ShowError(hwnd_, util::Tr(L"The target must be a full registry path under a standard root."));
                return true;
            }
            KeyDetails parent;
            // result unchecked, only the native name is used, its query needs an opened key but no access right
            RegistryStore::QueryKeyDetails(node, &parent);
            if (registry_path::LinkLeavesUserHives(parent.native.native_name, native) &&
                ui::PromptChoice(hwnd_, util::Tr(L"Windows doesn't follow a link from a user hive into another user's hive or HKEY_LOCAL_MACHINE, so this link may not open. Create it anyway?"), util::Tr(L"New Symbolic Link"), util::Tr(L"Create"), util::Tr(L"Cancel"), L"") != IDYES)
            {
                return true;
            }
            if (!EnsureSameTarget(session, tree, &node))
            {
                return true;
            }
            DWORD error = ERROR_SUCCESS;
            if (!registry_backend::live::CreateRegistryLink(node, link.name, native, &error))
            {
                ui::ShowError(hwnd_, util::TrDetail(L"Failed to create the symbolic link.", win32ui::FormatWin32Error(error)));
                return true;
            }
            AppendHistoryEntry(L"Create symbolic link " + link.name, L"", native);
            MarkOfflineDirty();
            changes::UndoOperation op;
            op.type = changes::UndoOperation::Type::kCreateKey;
            op.node = node;
            op.name = link.name;
            // a capture can be denied after creation succeeded, redo creates the link the same way, volatile retry included
            op.key_snapshot = {.name = link.name, .link_target = native};
            PushUndo(std::move(op));
            const std::wstring link_path = registry_path::Build(node) + L"\\" + link.name;
            RefreshTreeSelection();
            if (!from_list && SelectTreePath(link_path))
            {
                SetFocus(browse_.tree().hwnd());
            }
            else
            {
                UpdateValueListForNode(browse_.current_node());
            }
            return true;
        }
    case cmd::kCreateSimulatedKey:
    case cmd::kNewKey:
    case cmd::kNewVolatileKey:
    case cmd::kNewString:
    case cmd::kNewExpandString:
    case cmd::kNewBinary:
    case cmd::kNewDword:
    case cmd::kNewQword:
    case cmd::kNewMultiString:
        return HandleCreateCommand(command_id);
    case cmd::kEditModify:
    case cmd::kEditModifyBinary:
    case cmd::kEditChangeType:
    case cmd::kEditModifyComment:
    case cmd::kEditBits:
        return HandleModifyCommand(command_id);
    case cmd::kEditRename:
        return HandleRenameCommand();
    case cmd::kEditDelete:
        return HandleDeleteCommand();
    default:
        return false;
    }
}

bool MainWindow::Impl::HandleCreateCommand(int command_id)
{
    if (TreeView_GetEditControl(browse_.tree().hwnd()) || ListView_GetEditControl(browse_.values().hwnd()) ||
        !pending_value_list_name_.empty())
    {
        return true;
    }
    switch (command_id)
    {
    case cmd::kCreateSimulatedKey:
        {
            if (!EnsureWritable())
            {
                return true;
            }
            RegistryNode target;
            bool has_target = false;
            const ListRow* row = SelectedValueRow(browse_.values());
            if (row && row->kind == rowkind::kKey && row->simulated && browse_.current_node())
            {
                target = ChildNode(*browse_.current_node(), row->extra);
                has_target = true;
            }
            else if (browse_.current_node() && browse_.current_node()->simulated)
            {
                target = *browse_.current_node();
                has_target = true;
            }
            if (!has_target)
            {
                return true;
            }
            std::wstring path = registry_path::Build(target);
            if (!CreateRegistryPath(path))
            {
                ui::ShowError(hwnd_, util::Tr(L"Failed to create the key."));
                return true;
            }
            UpdateSimulatedChain(TreeView_GetSelection(browse_.tree().hwnd()));
            RefreshTreeSelection();
            UpdateValueListForNode(browse_.current_node());
            return true;
        }
    case cmd::kNewKey:
    case cmd::kNewVolatileKey:
        {
            if (!EnsureWritable())
            {
                return true;
            }
            if (!browse_.current_node() || (command_id == cmd::kNewVolatileKey && (session_->mode == RegistryMode::kOffline || ShowsRegFile())))
            {
                return true;
            }
            const std::optional<std::wstring> free_name = MakeUniqueKeyName(*browse_.current_node(), L"New Key");
            if (!free_name)
            {
                ui::ShowError(hwnd_, util::Tr(L"Failed to create the key."));
                return true;
            }
            const std::wstring& name = *free_name;
            bool made_volatile = false;
            if (!RegistryStore::CreateKey(*browse_.current_node(), name, {.is_volatile = command_id == cmd::kNewVolatileKey}, &made_volatile))
            {
                ui::ShowError(hwnd_, util::Tr(L"Failed to create the key."));
            }
            else
            {
                AppendHistoryEntry((made_volatile ? L"Create volatile key " : L"Create key ") + name, L"", L"");
                if (made_volatile && command_id == cmd::kNewKey)
                {
                    SetStatusMessage(util::Tr(L"Created a volatile key, because its parent key is volatile."));
                }
                MarkOfflineDirty();
                changes::UndoOperation op;
                op.type = changes::UndoOperation::Type::kCreateKey;
                op.node = *browse_.current_node();
                op.name = name;
                op.key_snapshot.name = name;
                op.key_snapshot.is_volatile = made_volatile;
                PushUndo(std::move(op));
                std::wstring path = registry_path::Build(*browse_.current_node());
                if (!path.empty())
                {
                    path.append(L"\\");
                    path.append(name);
                }
                HWND focus = GetFocus();
                bool edit_in_list = (focus == browse_.values().hwnd()) && settings_.show_keys_in_list && browse_.values().hwnd();
                if (edit_in_list)
                {
                    ScheduleValueListRename(rowkind::kKey, name);
                    UpdateValueListForNode(browse_.current_node());
                }
                else
                {
                    std::wstring parent_path = registry_path::Build(*browse_.current_node());
                    HTREEITEM parent_item = TreeView_GetSelection(browse_.tree().hwnd());
                    if (!parent_item && !parent_path.empty())
                    {
                        SelectTreePath(parent_path);
                        parent_item = TreeView_GetSelection(browse_.tree().hwnd());
                    }

                    if (parent_item)
                    {
                        TreeView_SelectItem(browse_.tree().hwnd(), parent_item);
                    }
                    HTREEITEM target = browse_.tree().InsertChild(parent_item, name);
                    if (!target)
                    {
                        RefreshTreeSelection();
                    }
                    else
                    {
                        RefreshMatchingTreeNodes();
                    }

                    if (!target && parent_item)
                    {
                        target = FindChildByText(browse_.tree().hwnd(), parent_item, name);
                    }
                    if (target)
                    {
                        TreeView_SelectItem(browse_.tree().hwnd(), target);
                        TreeView_EnsureVisible(browse_.tree().hwnd(), target);
                    }
                    if (!target && !path.empty())
                    {
                        if (SelectTreePath(path))
                        {
                            target = TreeView_GetSelection(browse_.tree().hwnd());
                        }
                    }
                    if (target)
                    {
                        SetFocus(browse_.tree().hwnd());
                        TreeView_EditLabel(browse_.tree().hwnd(), target);
                    }
                }
            }
            return true;
        }
    default:
        {
            struct NewValue
            {
                int command;
                DWORD type;
                std::wstring_view base_name;
                size_t bytes;
            };
            static constexpr NewValue kValues[] = {
                {cmd::kNewString, REG_SZ, L"New Value", sizeof(wchar_t)},
                {cmd::kNewExpandString, REG_EXPAND_SZ, L"New Expandable String Value", sizeof(wchar_t)},
                {cmd::kNewBinary, REG_BINARY, L"New Binary Value", 0},
                {cmd::kNewDword, REG_DWORD, L"New DWORD Value", sizeof(DWORD)},
                {cmd::kNewQword, REG_QWORD, L"New QWORD Value", sizeof(ULONGLONG)},
                {cmd::kNewMultiString, REG_MULTI_SZ, L"New Multi-String Value", 2 * sizeof(wchar_t)},
            };
            const auto value = std::ranges::find(kValues, command_id, &NewValue::command);
            if (value == std::end(kValues))
            {
                return false;
            }
            if (!EnsureWritable())
            {
                return true;
            }
            if (!browse_.current_node())
            {
                return true;
            }
            const auto free_name = MakeUniqueValueName(*browse_.current_node(), value->base_name);
            if (!free_name)
            {
                ui::ShowError(hwnd_, util::Tr(L"Failed to set value."));
                return true;
            }
            const std::wstring& value_name = *free_name;
            const DWORD type = value->type;
            const std::vector<BYTE> data(value->bytes);
            if (!RegistryStore::SetValue(*browse_.current_node(), value_name, type, data))
            {
                ui::ShowError(hwnd_, util::Tr(L"Failed to set value."));
            }
            else
            {
                std::wstring data_text = value_format::Data(type, data.data(), static_cast<DWORD>(data.size()));
                AppendValueHistoryEntry(L"Create value " + value_name, L"", data_text, *browse_.current_node(), value_name, HistoryEntry::RevertKind::kDeleteValue);
                MarkOfflineDirty();
                changes::UndoOperation op;
                op.type = changes::UndoOperation::Type::kCreateValue;
                op.node = *browse_.current_node();
                op.new_value.name = value_name;
                op.new_value.type = type;
                op.new_value.data = data;
                PushUndo(std::move(op));

                // a running load misses the new value and cancelling it hides the rest, a new load has both
                ScheduleValueListRename(rowkind::kValue, value_name);
                if (value_list_loading_)
                {
                    UpdateValueListForNode(browse_.current_node());
                    appended_value_name_ = value_name;
                }
                else
                {
                    value_list_generation_.fetch_add(1);
                    const DWORD data_size = static_cast<DWORD>(data.size());
                    ListRow row = MakeValueListRow(value_name, type, data.data(), data_size);
                    browse_.values().AppendRow(std::move(row));
                    ++current_value_count_;
                    UpdateStatus();
                    appended_value_name_ = value_name;
                    StartPendingValueListRename();
                }
            }
            return true;
        }
    }
}

bool MainWindow::Impl::HandleModifyCommand(int command_id)
{
    if (command_id == cmd::kEditModifyComment)
    {
        const auto targets = CommentTargets();
        if (!targets.empty())
        {
            EditComments(targets);
        }
        return true;
    }
    if (!browse_.current_node())
    {
        return true;
    }
    const auto rows = SelectedListRows(browse_.values());
    if (rows.size() != 1 || rows.front()->kind != rowkind::kValue || rows.front()->simulated)
    {
        return true;
    }
    RegistryNode node = *browse_.current_node();
    const RegistrySession* session = session_.get();
    const RegistryTree* tree = &browse_.tree();
    const bool change_type = command_id == cmd::kEditChangeType;
    RegistryValue entry;
    bool absent = false;
    const bool trace = !GetValueEntry(node, rows.front()->extra, &entry, &absent);
    if (trace)
    {
        if (!change_type && settings_.read_only)
        {
            return true;
        }
        const ListRow& row = *rows.front();
        if (change_type || !HasActiveTraces() || (!row.type.empty() && row.type != L"TRACE"))
        {
            ui::ShowError(hwnd_, util::Tr(L"Failed to read value."));
            return true;
        }
        absent = true;
        entry.name = row.extra;
        entry.type = command_id == cmd::kEditModifyBinary ? REG_BINARY : REG_SZ;
    }
    if (!trace && command_id == cmd::kEditModify && resource_list::IsResourceType(entry.type) && !ShowResourceList(entry))
    {
        return true;
    }
    const std::wstring path = registry_path::Build(node);
    const bool typed = command_id == cmd::kEditModify && value_format::HasTypedForm(entry.type, entry.data);
    RegistryValue draft = entry;
    RegistryValue current;
    bool missing = false;
    bool edit = true;
    for (;;)
    {
        if (edit)
        {
            if (change_type || trace)
            {
                editors::CustomValueResult result;
                if (!editors::EditCustomValue(hwnd_, {draft.name, path, draft.type, std::move(draft.data), settings_.read_only}, &result))
                {
                    return true;
                }
                draft.type = result.type;
                draft.data = std::move(result.data);
            }
            else if (command_id == cmd::kEditBits)
            {
                std::vector<BYTE> data;
                if (!editors::EditValueBits(hwnd_, {draft.name, path, draft.type, draft.data, settings_.read_only}, &data))
                {
                    return true;
                }
                draft.data = std::move(data);
            }
            else if (typed)
            {
                if (!editors::EditFlaggedValue(hwnd_, {draft.name, path, draft.type, draft.data, settings_.read_only}, &draft.data))
                {
                    return true;
                }
            }
            else
            {
                if (!editors::EditBinary(hwnd_, {draft.name, path, draft.data, settings_.read_only}, &draft.data))
                {
                    return true;
                }
            }
            if (settings_.read_only || !EnsureSameTarget(session, tree, &node))
            {
                return true;
            }
            if (!trace && draft.type == entry.type && draft.data == entry.data)
            {
                return true;
            }
            if (trace && node.simulated)
            {
                if (!CreateRegistryPath(path))
                {
                    ui::ShowError(hwnd_, util::Tr(L"Failed to create the key."));
                    return true;
                }
                UpdateSimulatedChain(TreeView_GetSelection(browse_.tree().hwnd()));
                node.simulated = false;
            }
        }

        RegistryValue latest;
        bool gone = false;
        if (!RegistryStore::QueryValue(node, draft.name, &latest, &gone) && !gone)
        {
            ui::ShowError(hwnd_, util::Tr(L"Failed to read value."));
            return true;
        }
        // consent covers only the version seen before the prompt
        const RegistryValue& expected = edit ? entry : current;
        const bool same = gone == (edit ? absent : missing) && (gone || (latest.type == expected.type && latest.data == expected.data));
        current = std::move(latest);
        missing = gone;
        if (same)
        {
            break;
        }
        const std::wstring name = draft.name.empty() ? util::Tr(L"(Default)") : registry_path::DisplayName(draft.name);
        edit = ui::PromptKeyChoice(hwnd_, util::Tr(L"This value changed while you were editing it. Replace it with your changes?"), name, util::Tr(L"Edit Value"), util::Tr(L"Replace"), L"", util::Tr(L"Keep Editing")) != IDYES;
        if (settings_.read_only || !EnsureSameTarget(session, tree, &node))
        {
            return true;
        }
    }
    if (!RegistryStore::SetValue(node, draft.name, draft.type, draft.data))
    {
        ui::ShowError(hwnd_, trace ? util::Tr(L"Failed to set value.") : util::Tr(L"Failed to update value."));
        return true;
    }
    const std::wstring old_text = missing ? L"" : value_format::Data(current.type, current.data.data(), static_cast<DWORD>(current.data.size()));
    const std::wstring new_text = value_format::Data(draft.type, draft.data.data(), static_cast<DWORD>(draft.data.size()));
    const std::wstring action = trace && missing ? L"Create value " + (draft.name.empty() ? L"(Default)" : draft.name)
                                                 : (change_type ? L"Change type " : L"Modify value ") + draft.name;
    AppendValueHistoryEntry(action, old_text, new_text, node, draft.name, missing ? HistoryEntry::RevertKind::kDeleteValue : HistoryEntry::RevertKind::kSetValue, missing ? nullptr : &current);
    MarkOfflineDirty();
    changes::UndoOperation op;
    op.type = missing ? changes::UndoOperation::Type::kCreateValue : changes::UndoOperation::Type::kModifyValue;
    op.node = node;
    op.old_value = std::move(current);
    op.new_value = std::move(draft);
    PushUndo(std::move(op));
    if (trace)
    {
        RefreshTreeSelection();
    }
    UpdateValueListForNode(browse_.current_node());
    return true;
}

std::vector<changes::CommentTarget> MainWindow::Impl::CommentTargets()
{
    std::vector<changes::CommentTarget> targets;
    if (!browse_.current_node())
    {
        return targets;
    }
    const std::vector<const ListRow*> selected_rows = SelectedListRows(browse_.values());
    const std::wstring path = CommentKeyPath(*browse_.current_node());
    if (GetFocus() == browse_.tree().hwnd() || selected_rows.empty())
    {
        targets.push_back({path, {}, 0, 0, true});
    }
    else if (selected_rows.size() == 1 && selected_rows.front()->kind == rowkind::kKey &&
             !selected_rows.front()->extra.empty())
    {
        targets.push_back({registry_path::JoinSubkey(path, selected_rows.front()->extra), {}, 0, 0, true});
    }
    else
    {
        for (const ListRow* row : selected_rows)
        {
            if (row->kind != rowkind::kValue)
            {
                return {};
            }
            targets.push_back({path, row->extra, row->value_type, row->value_data_size});
        }
    }
    return targets;
}

bool MainWindow::Impl::HandleRenameCommand()
{
    if (!EnsureWritable() || !browse_.current_node())
    {
        return true;
    }
    HWND focus = GetFocus();
    const auto selected_rows = SelectedListRows(browse_.values());
    if (focus == browse_.values().hwnd() && selected_rows.size() > 1)
    {
        return true;
    }
    if (focus == browse_.tree().hwnd() || selected_rows.empty())
    {
        if (browse_.current_node()->subkey.empty())
        {
            return true;
        }
    }
    else
    {
        const ListRow* row = selected_rows.front();
        if (row->extra.empty())
        {
            return true;
        }
        const bool value = row->kind == rowkind::kValue && !row->simulated;
        if (!value && row->kind != rowkind::kKey)
        {
            return true;
        }
        const int index = ListView_GetNextItem(browse_.values().hwnd(), -1, LVNI_SELECTED);
        if (index >= 0 && (value || focus == browse_.values().hwnd()))
        {
            SetFocus(browse_.values().hwnd());
            ListView_EditLabel(browse_.values().hwnd(), index);
            return true;
        }
        if (value || !SelectTreePath(registry_path::Build(*browse_.current_node()) + L"\\" + row->extra))
        {
            return true;
        }
    }
    if (HTREEITEM selected = TreeView_GetSelection(browse_.tree().hwnd()))
    {
        SetFocus(browse_.tree().hwnd());
        TreeView_EditLabel(browse_.tree().hwnd(), selected);
    }
    return true;
}

bool MainWindow::Impl::HandleResetDefaultCommand(int command_id)
{
    if (!settings_.default_reset_enabled || !EnsureWritable() || !browse_.current_node())
    {
        return true;
    }
    const std::vector<const ListRow*> rows = SelectedListRows(browse_.values());
    if (rows.size() != 1 || rows.front()->kind != rowkind::kValue)
    {
        return true;
    }
    const std::wstring name = rows.front()->extra;
    const std::vector<DefaultValueChoice> choices = CollectDefaultChoices(name);
    size_t index = 0;
    if (command_id != cmd::kEditResetDefault)
    {
        index = static_cast<size_t>(command_id - cmd::kResetDefaultBase);
    }
    if (index >= choices.size())
    {
        return true;
    }
    const DefaultValueChoice& choice = choices[index];
    const std::wstring display_name = name.empty() ? L"(Default)" : name;
    const RegistryNode node = *browse_.current_node();
    const RegistrySession* session = session_.get();
    const RegistryTree* tree = &browse_.tree();
    RegistryValue entry;
    bool absent = false;
    if (!GetValueEntry(node, name, &entry, &absent) && !absent)
    {
        ui::ShowError(hwnd_, util::Tr(L"Failed to read value."));
        return true;
    }
    const bool exists = !absent;

    if (!choice.present)
    {
        if (!exists)
        {
            return true;
        }
        if (!ui::ConfirmDelete(hwnd_, util::Tr(L"Delete Value"), registry_path::DisplayName(name)) || !EnsureSameTarget(session, tree, &node))
        {
            return true;
        }
        const auto selected = SelectedListRows(browse_.values());
        if (selected.size() != 1 || selected.front()->kind != rowkind::kValue || selected.front()->simulated || selected.front()->extra != name)
        {
            ui::ShowError(hwnd_, util::Tr(L"The selection changed. Reopen the menu and choose again."));
            return true;
        }
        const auto current = CollectDefaultChoices(name);
        if (current.empty())
        {
            return true;
        }
        if (index >= current.size() || current[index].present || current[index].source.lock() != choice.source.lock())
        {
            ui::ShowError(hwnd_, util::Tr(L"The defaults changed. Reopen the menu and choose again."));
            return true;
        }
        if (!RegistryStore::QueryValue(node, name, &entry, &absent))
        {
            if (!absent)
            {
                ui::ShowError(hwnd_, util::Tr(L"Failed to read value."));
            }
            return true;
        }
        if (!RegistryStore::DeleteValue(node, name))
        {
            ui::ShowError(hwnd_, util::Tr(L"Failed to delete value."));
            return true;
        }
        AppendValueHistoryEntry(L"Delete value " + display_name, display_name, L"", *browse_.current_node(), name, HistoryEntry::RevertKind::kSetValue, &entry);
        changes::UndoOperation op;
        op.type = changes::UndoOperation::Type::kDeleteValue;
        op.node = *browse_.current_node();
        op.old_value = std::move(entry);
        PushUndo(std::move(op));
        MarkOfflineDirty();
        UpdateValueListForNode(browse_.current_node());
        return true;
    }

    if (exists && entry.type == choice.type && entry.data == choice.data)
    {
        return true;
    }
    if (!RegistryStore::SetValue(*browse_.current_node(), name, choice.type, choice.data))
    {
        ui::ShowError(hwnd_, util::Tr(L"Failed to update value."));
        return true;
    }
    const std::wstring old_text =
        exists ? value_format::Data(entry.type, entry.data.data(), static_cast<DWORD>(entry.data.size()))
               : std::wstring();
    const std::wstring new_text =
        value_format::Data(choice.type, choice.data.data(), static_cast<DWORD>(choice.data.size()));
    AppendValueHistoryEntry(L"Reset value " + display_name, old_text, new_text, *browse_.current_node(), name, exists ? HistoryEntry::RevertKind::kSetValue : HistoryEntry::RevertKind::kDeleteValue, exists ? &entry : nullptr);
    changes::UndoOperation op;
    op.node = *browse_.current_node();
    if (exists)
    {
        op.type = changes::UndoOperation::Type::kModifyValue;
        op.old_value = entry;
        op.new_value = entry;
        op.new_value.type = choice.type;
        op.new_value.data = choice.data;
    }
    else
    {
        op.type = changes::UndoOperation::Type::kCreateValue;
        op.new_value.name = name;
        op.new_value.type = choice.type;
        op.new_value.data = choice.data;
    }
    PushUndo(std::move(op));
    MarkOfflineDirty();
    UpdateValueListForNode(browse_.current_node());
    return true;
}

// keys the failed walk removed and the rollback couldnt put back go to Undo, a partial snapshot holds none
void MainWindow::Impl::RecoverFailedDelete(const RegistryNode& key, const changes::KeySnapshot& snapshot)
{
    std::vector<std::pair<RegistryNode, changes::KeySnapshot>> lost;
    changes::RestoreMissingKeys(key, snapshot, &lost);
    std::vector<changes::UndoOperation> steps;
    for (auto& [parent, child] : lost)
    {
        changes::UndoOperation op;
        op.type = changes::UndoOperation::Type::kDeleteKey;
        op.node = parent;
        op.name = child.name;
        op.key_snapshot = std::move(child);
        steps.push_back(std::move(op));
    }
    PushUndo(std::move(steps));
    RefreshTreeSelection();
    UpdateValueListForNode(browse_.current_node());
    ui::ShowError(hwnd_, util::Tr(L"Failed to delete key."));
}

bool MainWindow::Impl::HandleDeleteCommand()
{
    if (!EnsureWritable() || !browse_.current_node())
    {
        return true;
    }
    const HWND focus = GetFocus();
    const bool tree_key = focus == browse_.tree().hwnd() && !browse_.current_node()->subkey.empty();
    std::vector<const ListRow*> selected_rows;
    if (!tree_key)
    {
        selected_rows = SelectedListRows(browse_.values());
        if (selected_rows.empty())
        {
            return true;
        }
    }

    const RegistryNode node = *browse_.current_node();
    const RegistrySession* session = session_.get();
    const RegistryTree* tree = &browse_.tree();
    if (focus == browse_.values().hwnd() && selected_rows.size() > 1)
    {
        const bool all_values = std::ranges::all_of(selected_rows, [](const ListRow* selected) {
            return selected->kind == rowkind::kValue && !selected->simulated;
        });
        if (!all_values)
        {
            ui::ShowWarning(hwnd_, util::Tr(L"Bulk deletion only supports registry values."));
            return true;
        }
        std::erase_if(selected_rows, [](const ListRow* selected) { return selected->missing; });
        if (selected_rows.empty())
        {
            return true;
        }

        std::vector<RegistryValue> entries;
        entries.reserve(selected_rows.size());
        for (const ListRow* selected : selected_rows)
        {
            RegistryValue entry;
            if (!RegistryStore::QueryValue(node, selected->extra, &entry))
            {
                ui::ShowError(hwnd_, util::Tr(L"Failed to read all selected values."));
                return true;
            }
            entries.push_back(std::move(entry));
        }

        std::vector<std::wstring> names;
        names.reserve(entries.size());
        for (const auto& entry : entries)
        {
            names.push_back(entry.name);
        }
        if (!ui::ConfirmDelete(hwnd_, util::Tr(L"Delete Values"), names) || !EnsureSameTarget(session, tree, &node))
        {
            return true;
        }

        std::vector<changes::UndoOperation> steps;
        std::vector<HistoryEntry> history;
        steps.reserve(entries.size());
        history.reserve(entries.size());
        for (auto& entry : entries)
        {
            if (!RegistryStore::DeleteValue(*browse_.current_node(), entry.name))
            {
                continue;
            }
            std::wstring display_name = entry.name.empty() ? L"(Default)" : entry.name;
            history.push_back(ValueHistoryEntry(L"Delete value " + display_name, display_name, L"", *browse_.current_node(), entry.name, HistoryEntry::RevertKind::kSetValue, &entry));
            changes::UndoOperation op;
            op.type = changes::UndoOperation::Type::kDeleteValue;
            op.node = *browse_.current_node();
            op.old_value = std::move(entry);
            steps.push_back(std::move(op));
        }
        const size_t deleted = steps.size();
        AppendHistoryEntries(std::move(history));
        PushUndo(std::move(steps));

        if (deleted > 0)
        {
            MarkOfflineDirty();
            UpdateValueListForNode(browse_.current_node());
        }
        if (deleted != selected_rows.size())
        {
            ui::ShowError(hwnd_, util::Tr(L"Some of the selected values couldn't be deleted."));
        }
        return true;
    }

    if (tree_key || selected_rows.front()->kind == rowkind::kKey)
    {
        const std::wstring name = tree_key ? LeafName(node) : selected_rows.front()->extra;
        const std::wstring display_name = tree_key ? registry_path::DisplayName(name) : selected_rows.front()->name;
        if (!ui::ConfirmDelete(hwnd_, util::Tr(L"Delete Key"), display_name) || !EnsureSameTarget(session, tree, &node))
        {
            return true;
        }
        RegistryNode parent = node;
        if (tree_key)
        {
            parent.subkey = registry_path::Parent(node.subkey);
        }
        const RegistryNode target = tree_key ? node : ChildNode(node, name);
        changes::KeySnapshot snapshot = changes::CaptureKey(target);
        if (!snapshot.complete)
        {
            const auto warning = util::Tr(L"Part of this key couldn't be read, so this delete can't be undone. Delete anyway?");
            if (!ui::ConfirmDelete(hwnd_, util::Tr(L"Delete Key"), display_name, warning) || !EnsureSameTarget(session, tree, &node))
            {
                return true;
            }
        }
        HTREEITEM deleted_item = tree_key ? TreeView_GetSelection(browse_.tree().hwnd()) : nullptr;
        HTREEITEM parent_item = deleted_item ? TreeView_GetParent(browse_.tree().hwnd(), deleted_item) : nullptr;
        const std::wstring neighbour_path = TreeNeighbourPath(deleted_item);
        if (!RegistryStore::DeleteKey(target))
        {
            RecoverFailedDelete(target, snapshot);
            return true;
        }
        AppendHistoryEntry(L"Delete key " + name, name, L"");
        MarkOfflineDirty();
        if (snapshot.complete)
        {
            changes::UndoOperation op;
            op.type = changes::UndoOperation::Type::kDeleteKey;
            op.node = parent;
            op.name = name;
            op.key_snapshot = std::move(snapshot);
            PushUndo(std::move(op));
        }
        if (tree_key)
        {
            if (deleted_item)
            {
                TreeView_DeleteItem(browse_.tree().hwnd(), deleted_item);
            }
            const std::wstring next_path = neighbour_path.empty() ? registry_path::Build(parent) : neighbour_path;
            const bool moved = !next_path.empty() && SelectTreePath(next_path);
            RefreshMatchingTreeNodes(parent_item);
            if (moved)
            {
                return true;
            }
        }
        else
        {
            RefreshTreeSelection();
        }
        UpdateValueListForNode(browse_.current_node());
        return true;
    }

    const ListRow* row = selected_rows.front();
    if (row->kind != rowkind::kValue || row->simulated || row->missing)
    {
        return true;
    }
    const std::wstring name = row->extra;
    if (!ui::ConfirmDelete(hwnd_, util::Tr(L"Delete Value"), registry_path::DisplayName(name)) || !EnsureSameTarget(session, tree, &node))
    {
        return true;
    }
    RegistryValue entry;
    if (!RegistryStore::QueryValue(node, name, &entry))
    {
        ui::ShowError(hwnd_, util::Tr(L"Failed to read value."));
        return true;
    }
    if (!RegistryStore::DeleteValue(*browse_.current_node(), name))
    {
        ui::ShowError(hwnd_, util::Tr(L"Failed to delete value."));
        return true;
    }
    const std::wstring display_name = name.empty() ? L"(Default)" : name;
    AppendValueHistoryEntry(L"Delete value " + display_name, display_name, L"", *browse_.current_node(), name, HistoryEntry::RevertKind::kSetValue, &entry);
    MarkOfflineDirty();
    changes::UndoOperation op;
    op.type = changes::UndoOperation::Type::kDeleteValue;
    op.node = *browse_.current_node();
    op.old_value = std::move(entry);
    PushUndo(std::move(op));
    UpdateValueListForNode(browse_.current_node());
    return true;
}

}
