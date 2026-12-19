// Copyright (C) 2026 nohuto
// SPDX-License-Identifier: AGPL-3.0-or-later

#include "frame/window_impl.h"

#include "changes/key_snapshot.h"
#include "dialogs/binary_editor.h"
#include "dialogs/hive_dialog.h"
#include "dialogs/value_editor.h"
#include "frame/commands/command_detail.h"
#include "registry/registry_backends.h"
#include "registry/registry_path.h"
#include "registry/resource_list.h"
#include "registry/value_format.h"
#include "ui/feedback.h"
#include "win32/process_rights.h"
#include "win32/translation.h"

#include <algorithm>
#include <iterator>
#include <utility>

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
            const LONG status = registry_backend::live::CreateRegistryLink(node, link.name, native, {});
            if (status != ERROR_SUCCESS)
            {
                ui::ShowError(hwnd_, util::TrError(L"Failed to create the symbolic link.", status));
                return true;
            }
            AppendHistoryEntry(L"Create symbolic link " + link.name, L"", native);
            MarkOfflineDirty();
            changes::UndoOperation op;
            op.type = changes::UndoOperation::Type::kCreateKey;
            op.node = node;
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
            const LONG status = CreateRegistryPath(path);
            if (status != ERROR_SUCCESS)
            {
                ui::ShowError(hwnd_, util::TrError(L"Failed to create the key.", status));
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
            const LONG status = RegistryStore::CreateKey(*browse_.current_node(), name, {.is_volatile = command_id == cmd::kNewVolatileKey}, &made_volatile);
            if (status != ERROR_SUCCESS)
            {
                ui::ShowError(hwnd_, util::TrError(L"Failed to create the key.", status));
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
                op.key_snapshot.name = name;
                op.key_snapshot.is_volatile = made_volatile;
                PushUndo(std::move(op));
                HWND focus = GetFocus();
                bool edit_in_list = (focus == browse_.values().hwnd()) && settings_.show_keys_in_list && browse_.values().hwnd();
                if (edit_in_list)
                {
                    ScheduleValueListRename(rowkind::kKey, name);
                    UpdateValueListForNode(browse_.current_node());
                }
                else
                {
                    const std::wstring parent_path = registry_path::Build(*browse_.current_node());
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
                    if (!target && !parent_path.empty() && SelectTreePath(parent_path + L"\\" + name))
                    {
                        target = TreeView_GetSelection(browse_.tree().hwnd());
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
            std::wstring value_name(value->base_name);
            const DWORD type = value->type;
            const std::vector<BYTE> data(value->bytes);
            LONG status = MakeUniqueValueName(*browse_.current_node(), &value_name);
            if (status == ERROR_SUCCESS)
            {
                status = RegistryStore::SetValue(*browse_.current_node(), value_name, type, data);
            }
            if (status != ERROR_SUCCESS)
            {
                ui::ShowError(hwnd_, util::TrError(L"Failed to set value.", status));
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
        if (change_type || sources_.traces().empty() || (!row.type.empty() && row.type != L"TRACE"))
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
            bool accepted;
            if (change_type || trace)
            {
                editors::CustomValueResult result;
                accepted = editors::EditCustomValue(hwnd_, {draft.name, path, draft.type, std::move(draft.data), settings_.read_only}, &result);
                if (accepted)
                {
                    draft.type = result.type;
                    draft.data = std::move(result.data);
                }
            }
            else if (command_id == cmd::kEditBits)
            {
                accepted = editors::EditValueBits(hwnd_, {draft.name, path, draft.type, draft.data, settings_.read_only}, &draft.data);
            }
            else if (typed)
            {
                accepted = editors::EditFlaggedValue(hwnd_, {draft.name, path, draft.type, draft.data, settings_.read_only}, &draft.data);
            }
            else
            {
                accepted = editors::EditBinary(hwnd_, {draft.name, path, draft.data, settings_.read_only}, &draft.data);
            }
            if (!accepted || settings_.read_only || !EnsureSameTarget(session, tree, &node))
            {
                return true;
            }
            if (!trace && draft.type == entry.type && draft.data == entry.data)
            {
                return true;
            }
            if (trace && node.simulated)
            {
                const LONG status = CreateRegistryPath(path);
                if (status != ERROR_SUCCESS)
                {
                    ui::ShowError(hwnd_, util::TrError(L"Failed to create the key.", status));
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
    const LONG status = RegistryStore::SetValue(node, draft.name, draft.type, draft.data);
    if (status != ERROR_SUCCESS)
    {
        ui::ShowError(hwnd_, trace ? util::TrError(L"Failed to set value.", status) : util::TrError(L"Failed to update value.", status));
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
    const auto source = CommentSource(CurrentTabSource());
    if (GetFocus() == browse_.tree().hwnd() || selected_rows.empty())
    {
        targets.push_back({path, {}, 0, 0, true, source});
    }
    else if (selected_rows.size() == 1 && selected_rows.front()->kind == rowkind::kKey &&
             !selected_rows.front()->extra.empty())
    {
        targets.push_back({registry_path::JoinSubkey(path, selected_rows.front()->extra), {}, 0, 0, true, source});
    }
    else
    {
        for (const ListRow* row : selected_rows)
        {
            if (row->kind != rowkind::kValue)
            {
                return {};
            }
            targets.push_back({path, row->extra, row->value_type, row->value_data_size, false, source});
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
    const std::vector<frame::SourceLists::DefaultValueChoice> choices = CollectDefaultChoices(name);
    size_t index = 0;
    if (command_id != cmd::kEditResetDefault)
    {
        index = static_cast<size_t>(command_id - cmd::kResetDefaultBase);
    }
    if (index >= choices.size())
    {
        return true;
    }
    const frame::SourceLists::DefaultValueChoice& choice = choices[index];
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
        const LONG status = RegistryStore::DeleteValue(node, name);
        if (status != ERROR_SUCCESS)
        {
            ui::ShowError(hwnd_, util::TrError(L"Failed to delete value.", status));
            return true;
        }
        AppendValueHistoryEntry(L"Delete value " + display_name, display_name, L"", node, name, HistoryEntry::RevertKind::kSetValue, &entry);
        changes::UndoOperation op;
        op.type = changes::UndoOperation::Type::kDeleteValue;
        op.node = node;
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
    const LONG status = RegistryStore::SetValue(node, name, choice.type, choice.data);
    if (status != ERROR_SUCCESS)
    {
        ui::ShowError(hwnd_, util::TrError(L"Failed to update value.", status));
        return true;
    }
    const std::wstring old_text =
        exists ? value_format::Data(entry.type, entry.data.data(), static_cast<DWORD>(entry.data.size()))
               : std::wstring();
    const std::wstring new_text =
        value_format::Data(choice.type, choice.data.data(), static_cast<DWORD>(choice.data.size()));
    AppendValueHistoryEntry(L"Reset value " + display_name, old_text, new_text, node, name, exists ? HistoryEntry::RevertKind::kSetValue : HistoryEntry::RevertKind::kDeleteValue, exists ? &entry : nullptr);
    changes::UndoOperation op;
    op.node = node;
    op.type = exists ? changes::UndoOperation::Type::kModifyValue : changes::UndoOperation::Type::kCreateValue;
    op.new_value = {exists ? entry.name : name, choice.type, choice.data};
    if (exists)
    {
        op.old_value = std::move(entry);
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
        op.key_snapshot = std::move(child);
        steps.push_back(std::move(op));
    }
    PushUndo(std::move(steps));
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
        std::ranges::transform(entries, std::back_inserter(names), &RegistryValue::name);
        if (!ui::ConfirmDelete(hwnd_, util::Tr(L"Delete Values"), names) || !EnsureSameTarget(session, tree, &node))
        {
            return true;
        }

        std::vector<changes::UndoOperation> steps;
        std::vector<HistoryEntry> history;
        steps.reserve(entries.size());
        history.reserve(entries.size());
        LONG first_error = ERROR_SUCCESS;
        for (auto& entry : entries)
        {
            const LONG status = RegistryStore::DeleteValue(node, entry.name);
            if (status != ERROR_SUCCESS)
            {
                if (first_error == ERROR_SUCCESS)
                {
                    first_error = status;
                }
                continue;
            }
            std::wstring display_name = entry.name.empty() ? L"(Default)" : entry.name;
            history.push_back(ValueHistoryEntry(L"Delete value " + display_name, display_name, L"", node, entry.name, HistoryEntry::RevertKind::kSetValue, &entry));
            changes::UndoOperation op;
            op.type = changes::UndoOperation::Type::kDeleteValue;
            op.node = node;
            op.old_value = std::move(entry);
            steps.push_back(std::move(op));
        }
        const size_t deleted = steps.size();
        AppendHistoryEntries(std::move(history), HistorySource());
        PushUndo(std::move(steps));

        if (deleted > 0)
        {
            MarkOfflineDirty();
            UpdateValueListForNode(browse_.current_node());
        }
        if (first_error != ERROR_SUCCESS)
        {
            ui::ShowError(hwnd_, util::TrError(L"Some of the selected values couldn't be deleted.", first_error));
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
        bool removed = false;
        const LONG status = RegistryStore::DeleteKey(target, &removed);
        if (status != ERROR_SUCCESS)
        {
            if (removed)
            {
                RecoverFailedDelete(target, snapshot);
            }
            RefreshTreeSelection();
            UpdateValueListForNode(browse_.current_node());
            ui::ShowError(hwnd_, util::TrError(L"Failed to delete key.", status));
            return true;
        }
        AppendHistoryEntry(L"Delete key " + name, name, L"");
        MarkOfflineDirty();
        changes::UndoOperation op;
        op.type = changes::UndoOperation::Type::kDeleteKey;
        op.node = parent;
        if (snapshot.complete)
        {
            op.key_snapshot = std::move(snapshot);
            PushUndo(std::move(op));
        }
        else
        {
            op.key_snapshot.name = name;
            UpdateComments({&op, 1}, CurrentTabSource(), true);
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
    const LONG status = RegistryStore::DeleteValue(node, name);
    if (status != ERROR_SUCCESS)
    {
        ui::ShowError(hwnd_, util::TrError(L"Failed to delete value.", status));
        return true;
    }
    const std::wstring display_name = name.empty() ? L"(Default)" : name;
    AppendValueHistoryEntry(L"Delete value " + display_name, display_name, L"", node, name, HistoryEntry::RevertKind::kSetValue, &entry);
    MarkOfflineDirty();
    changes::UndoOperation op;
    op.type = changes::UndoOperation::Type::kDeleteValue;
    op.node = node;
    op.old_value = std::move(entry);
    PushUndo(std::move(op));
    UpdateValueListForNode(browse_.current_node());
    return true;
}

}
