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

#include <win32ui/system/strings.h>

#include <algorithm>
#include <iterator>
#include <unordered_set>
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

bool MainWindow::Impl::HandleMutationCommand(int command_id, const ValueTarget* target)
{
    if (command_id == cmd::kEditResetDefault ||
        (command_id >= cmd::kResetDefaultBase && command_id <= cmd::kResetDefaultMax))
    {
        return HandleResetDefaultCommand(command_id, *target);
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
        return HandleCreateCommand(command_id, target);
    case cmd::kEditModify:
    case cmd::kEditModifyBinary:
    case cmd::kEditChangeType:
    case cmd::kEditModifyComment:
    case cmd::kEditBits:
        return HandleModifyCommand(command_id, target);
    case cmd::kEditRename:
        return HandleRenameCommand(target);
    case cmd::kEditDelete:
        return HandleDeleteCommand(target);
    default:
        return false;
    }
}

bool MainWindow::Impl::HandleCreateCommand(int command_id, const ValueTarget* destination)
{
    const bool find = destination && !destination->tab_id;
    if (ListView_GetEditControl(find ? search_results_list_ : browse_.values().hwnd()) ||
        (!find && (TreeView_GetEditControl(browse_.tree().hwnd()) || !pending_value_list_name_.empty())))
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
                op.key_snapshot.options.is_volatile = made_volatile;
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
            if (EnsureWritable() && destination)
            {
                CreateValue(*destination, {std::wstring(value->base_name), value->type, std::vector<BYTE>(value->bytes)}, false);
            }
            return true;
        }
    }
}

void MainWindow::Impl::CreateValue(const ValueTarget& target, RegistryValue value, bool paste)
{
    const auto& node = target.node;
    if (node.simulated)
    {
        const LONG status = CreateRegistryPath(registry_path::Build(node));
        if (status != ERROR_SUCCESS)
        {
            ui::ShowError(hwnd_, util::TrError(L"Failed to create the key.", status));
            return;
        }
        UpdateSimulatedChain(TreeView_GetSelection(browse_.tree().hwnd()));
    }
    LONG status = MakeUniqueValueName(node, &value.name);
    if (status == ERROR_SUCCESS)
    {
        status = RegistryStore::SetValue(node, value.name, value.type, value.data);
    }
    if (status != ERROR_SUCCESS)
    {
        ui::ShowError(hwnd_, paste ? util::TrError(L"Failed to paste value.", status) : util::TrError(L"Failed to set value.", status));
        return;
    }
    const DWORD size = static_cast<DWORD>(value.data.size());
    const auto text = value_format::Data(value.type, value.data.data(), size);
    AppendValueHistoryEntry(L"Create value " + value.name, L"", text, node, value.name, HistoryEntry::RevertKind::kDeleteValue, nullptr, &target.source);
    MarkSessionDirty(*target.session.lock());
    changes::UndoOperation op;
    op.type = changes::UndoOperation::Type::kCreateValue;
    op.node = node;
    op.node.simulated = false;
    UpdateSearchValue(target, value, true);
    op.new_value = paste ? std::move(value) : value;
    PushUndo(std::move(op), &target);
    if (!target.tab_id || paste)
    {
        RefreshValueTarget(target);
        return;
    }
    // a running load can miss the new value and cancelling it hides the rest
    ScheduleValueListRename(rowkind::kValue, value.name);
    if (value_list_loading_)
    {
        UpdateValueListForNode(browse_.current_node());
        appended_value_name_ = value.name;
        return;
    }
    value_list_generation_.fetch_add(1);
    browse_.values().AppendRow(MakeValueListRow(value.name, value.type, value.data.data(), size));
    ++current_value_count_;
    UpdateStatus();
    appended_value_name_ = value.name;
    StartPendingValueListRename();
}

void MainWindow::Impl::RefreshValueTarget(const ValueTarget& target)
{
    if (target.tab_id || (target.session.lock() == session_ && browse_.current_node() && SameNode(target.node, *browse_.current_node())))
    {
        UpdateValueListForNode(browse_.current_node());
    }
}

bool MainWindow::Impl::HandleModifyCommand(int command_id, const ValueTarget* target)
{
    if (command_id == cmd::kEditModifyComment)
    {
        EditComments(CommentTargets(target), target);
        return true;
    }
    if (!target || target->values.size() != 1 || target->values.front().simulated || Replacing(target->session.lock()))
    {
        return true;
    }
    RegistryNode node = target->node;
    const auto& row = target->values.front();
    const bool change_type = command_id == cmd::kEditChangeType;
    RegistryValue entry;
    bool absent = false;
    const bool trace = !GetValueEntry(node, row.name, &entry, &absent);
    if (!target->tab_id && (trace || absent))
    {
        ui::ShowError(hwnd_, util::Tr(L"Failed to read value."));
        return true;
    }
    if (trace)
    {
        if (!change_type && settings_.read_only)
        {
            return true;
        }
        if (change_type || sources_.traces().empty() || !row.can_materialize)
        {
            ui::ShowError(hwnd_, util::Tr(L"Failed to read value."));
            return true;
        }
        absent = true;
        entry.name = row.name;
        entry.type = command_id == cmd::kEditModifyBinary ? REG_BINARY : REG_SZ;
    }
    if (!trace && command_id == cmd::kEditModify && resource_list::IsResourceType(entry.type) && !ShowResourceList(entry))
    {
        return true;
    }
    const std::wstring path = registry_path::Build(node);
    const bool typed = command_id == cmd::kEditModify && value_format::HasTypedForm(entry.type, entry.data);
    const REGSAM local_view = typed && !absent ? target->PreviewView() : 0;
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
                accepted = editors::EditFlaggedValue(hwnd_, {draft.name, path, draft.type, draft.data, settings_.read_only, local_view}, &draft.data);
            }
            else
            {
                accepted = editors::EditBinary(hwnd_, {draft.name, path, draft.data, settings_.read_only}, &draft.data);
            }
            if (!accepted || settings_.read_only || !EnsureSameTarget(*target))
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
        if (settings_.read_only || !EnsureSameTarget(*target))
        {
            return true;
        }
    }
    CommitValueEdit(*target, std::move(draft), missing ? nullptr : &current, command_id, trace);
    return true;
}

void MainWindow::Impl::CommitValueEdit(const ValueTarget& target, RegistryValue draft, RegistryValue* previous, int command_id, bool trace)
{
    const LONG status = RegistryStore::SetValue(target.node, draft.name, draft.type, draft.data);
    if (status != ERROR_SUCCESS)
    {
        ui::ShowError(hwnd_, trace ? util::TrError(L"Failed to set value.", status) : util::TrError(L"Failed to update value.", status));
        return;
    }
    const std::wstring old_text = previous ? value_format::Data(previous->type, previous->data.data(), static_cast<DWORD>(previous->data.size())) : L"";
    const std::wstring new_text = value_format::Data(draft.type, draft.data.data(), static_cast<DWORD>(draft.data.size()));
    const auto revert = previous ? HistoryEntry::RevertKind::kSetValue : HistoryEntry::RevertKind::kDeleteValue;
    const bool reset = command_id == cmd::kEditResetDefault;
    std::wstring action;
    if (reset || (trace && !previous))
    {
        action = (reset ? L"Reset value " : L"Create value ") + (draft.name.empty() ? L"(Default)" : draft.name);
    }
    else
    {
        action = (command_id == cmd::kEditChangeType ? L"Change type " : L"Modify value ") + draft.name;
    }
    AppendValueHistoryEntry(action, old_text, new_text, target.node, draft.name, revert, previous, &target.source);
    changes::UndoOperation op;
    op.type = previous ? changes::UndoOperation::Type::kModifyValue : changes::UndoOperation::Type::kCreateValue;
    op.node = target.node;
    if (trace)
    {
        op.node.simulated = false;
    }
    if (previous)
    {
        op.old_value = std::move(*previous);
        if (reset)
        {
            draft.name = op.old_value.name;
        }
    }
    UpdateSearchValue(target, draft, false);
    op.new_value = std::move(draft);
    if (!reset)
    {
        MarkSessionDirty(*target.session.lock());
    }
    PushUndo(std::move(op), &target);
    if (reset)
    {
        MarkSessionDirty(*target.session.lock());
    }
    if (trace)
    {
        RefreshTreeSelection();
    }
    RefreshValueTarget(target);
}

std::vector<changes::CommentTarget> MainWindow::Impl::CommentTargets(const ValueTarget* target)
{
    const auto main = target ? std::nullopt : MainValueTarget();
    if (main)
    {
        target = &*main;
    }
    std::vector<changes::CommentTarget> targets;
    const auto* node = target ? &target->node : browse_.current_node();
    if (!node)
    {
        return targets;
    }
    const std::wstring path = CommentKeyPath(*node);
    const auto source = CommentSource(target ? target->source : CurrentTabSource(), node->root);
    if ((target && target->values.empty()) || ((!target || target->tab_id) && GetFocus() == browse_.tree().hwnd()))
    {
        targets.push_back({path, {}, 0, 0, true, source});
    }
    else if (!target)
    {
        const auto rows = SelectedListRows(browse_.values());
        if (rows.size() == 1 && rows.front()->kind == rowkind::kKey && !rows.front()->extra.empty())
        {
            targets.push_back({registry_path::JoinSubkey(path, rows.front()->extra), {}, 0, 0, true, source});
        }
    }
    else
    {
        for (const auto& row : target->values)
        {
            targets.push_back({path, row.name, row.type, row.data_size, false, source});
        }
    }
    return targets;
}

bool MainWindow::Impl::HandleRenameCommand(const ValueTarget* target)
{
    if (target && !target->tab_id)
    {
        const auto* tab = ShownSearchTab();
        if (!tab || tab->generation != target->generation || value_rename_ || ListView_GetEditControl(search_results_list_))
        {
            return true;
        }
        StartPendingValueListRename(target);
        return true;
    }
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

bool MainWindow::Impl::HandleResetDefaultCommand(int command_id, const ValueTarget& target)
{
    if (!settings_.default_reset_enabled || !EnsureWritable())
    {
        return true;
    }
    const auto& name = target.values.front().name;
    const auto choices = CollectDefaultChoices(target);
    const size_t index = command_id == cmd::kEditResetDefault ? 0 : static_cast<size_t>(command_id - cmd::kResetDefaultBase);
    if (index >= choices.size())
    {
        return true;
    }
    const frame::SourceLists::DefaultValueChoice& choice = choices[index];
    const auto& node = target.node;
    RegistryValue entry;
    bool absent = false;
    if (!RegistryStore::QueryValue(node, name, &entry, &absent) && (!absent || !target.tab_id))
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
        if (!ui::ConfirmDelete(hwnd_, util::Tr(L"Delete Value"), registry_path::DisplayName(name)) ||
            (!target.tab_id && !EnsureWritable()) || !EnsureSameTarget(target))
        {
            return true;
        }
        if (target.tab_id)
        {
            const auto selected = MainValueTarget();
            if (!selected || selected->values.size() != 1 || selected->values.front().simulated || selected->values.front().name != name)
            {
                ui::ShowError(hwnd_, util::Tr(L"The selection changed. Reopen the menu and choose again."));
                return true;
            }
        }
        const auto current = CollectDefaultChoices(target);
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
        const LONG status = DeleteValues(target, {&entry, 1}, true);
        if (status != ERROR_SUCCESS)
        {
            ui::ShowError(hwnd_, util::TrError(L"Failed to delete value.", status));
        }
        return true;
    }

    if (exists && entry.type == choice.type && entry.data == choice.data)
    {
        return true;
    }
    CommitValueEdit(target, {name, choice.type, choice.data}, exists ? &entry : nullptr, cmd::kEditResetDefault, false);
    return true;
}

// undo covers deleted keys that rollback could not restore, a partial snapshot holds none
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

bool MainWindow::Impl::HandleDeleteCommand(const ValueTarget* target)
{
    if (!EnsureWritable() || (!target && !browse_.current_node()))
    {
        return true;
    }
    const HWND focus = GetFocus();
    const bool find = target && !target->tab_id;
    const bool tree_key = !find && focus == browse_.tree().hwnd() && !browse_.current_node()->subkey.empty();
    const bool bulk = target ? target->values.size() > 1 : focus == browse_.values().hwnd() && ListView_GetSelectedCount(focus) > 1;
    if (!tree_key && bulk)
    {
        if (!target || std::ranges::any_of(target->values, &ValueTarget::Item::simulated))
        {
            ui::ShowWarning(hwnd_, util::Tr(L"Bulk deletion only supports registry values."));
            return true;
        }
        std::vector<RegistryValue> entries;
        entries.reserve(target->values.size());
        std::vector<std::wstring> names;
        names.reserve(target->values.size());
        std::unordered_set<std::wstring> seen;
        for (const auto& selected : target->values)
        {
            if (selected.missing || (find && !seen.insert(win32ui::ToLower(selected.name)).second))
            {
                continue;
            }
            entries.push_back({selected.name});
            names.push_back(registry_path::DisplayName(selected.name));
        }
        if (entries.empty())
        {
            return true;
        }
        if (!ui::ConfirmDelete(hwnd_, util::Tr(L"Delete Values"), names) || (find && !EnsureWritable()) || !EnsureSameTarget(*target))
        {
            return true;
        }
        for (auto& entry : entries)
        {
            if (!RegistryStore::QueryValue(target->node, entry.name, &entry))
            {
                ui::ShowError(hwnd_, util::Tr(L"Failed to read all selected values."));
                return true;
            }
        }
        const LONG first_error = DeleteValues(*target, entries);
        if (first_error != ERROR_SUCCESS)
        {
            ui::ShowError(hwnd_, util::TrError(L"Some of the selected values couldn't be deleted.", first_error));
        }
        return true;
    }

    if (tree_key || !target)
    {
        const auto* row = tree_key ? nullptr : SelectedValueRow(browse_.values());
        if (!tree_key && (!row || row->kind != rowkind::kKey))
        {
            return true;
        }
        const RegistryNode node = *browse_.current_node();
        const RegistrySession* session = session_.get();
        const RegistryTree* tree = &browse_.tree();
        const std::wstring name = tree_key ? LeafName(node) : row->extra;
        const std::wstring display_name = tree_key ? registry_path::DisplayName(name) : row->name;
        if (!ui::ConfirmDelete(hwnd_, util::Tr(L"Delete Key"), display_name) || !EnsureSameTarget(session, tree, &node))
        {
            return true;
        }
        RegistryNode parent = node;
        if (tree_key)
        {
            parent.subkey = registry_path::Parent(node.subkey);
        }
        const RegistryNode key = tree_key ? node : ChildNode(node, name);
        changes::KeySnapshot snapshot = changes::CaptureKey(key);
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
        const LONG status = RegistryStore::DeleteKey(key, &removed);
        if (status != ERROR_SUCCESS)
        {
            if (removed)
            {
                RecoverFailedDelete(key, snapshot);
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

    if (target->values.empty() || target->values.front().simulated || target->values.front().missing)
    {
        return true;
    }
    const auto& name = target->values.front().name;
    if (!ui::ConfirmDelete(hwnd_, util::Tr(L"Delete Value"), registry_path::DisplayName(name)) ||
        (find && !EnsureWritable()) || !EnsureSameTarget(*target))
    {
        return true;
    }
    RegistryValue entry;
    if (!RegistryStore::QueryValue(target->node, name, &entry))
    {
        ui::ShowError(hwnd_, util::Tr(L"Failed to read value."));
        return true;
    }
    const LONG status = DeleteValues(*target, {&entry, 1});
    if (status != ERROR_SUCCESS)
    {
        ui::ShowError(hwnd_, util::TrError(L"Failed to delete value.", status));
    }
    return true;
}

LONG MainWindow::Impl::DeleteValues(const ValueTarget& target, std::span<RegistryValue> entries, bool reset)
{
    std::vector<changes::UndoOperation> steps;
    std::vector<HistoryEntry> history;
    steps.reserve(entries.size());
    history.reserve(entries.size());
    LONG first_error = ERROR_SUCCESS;
    for (auto& entry : entries)
    {
        const auto& name = target.values.size() == 1 ? target.values.front().name : entry.name;
        const LONG status = RegistryStore::DeleteValue(target.node, name);
        if (status != ERROR_SUCCESS)
        {
            if (first_error == ERROR_SUCCESS)
            {
                first_error = status;
            }
            continue;
        }
        const std::wstring display_name = name.empty() ? L"(Default)" : name;
        history.push_back(ValueHistoryEntry(L"Delete value " + display_name, display_name, L"", target.node, name, HistoryEntry::RevertKind::kSetValue, &entry));
        auto& op = steps.emplace_back();
        op.type = changes::UndoOperation::Type::kDeleteValue;
        op.node = target.node;
        op.old_value = std::move(entry);
    }
    if (!steps.empty())
    {
        AppendHistoryEntries(std::move(history), target.source);
        if (!search_tabs_.empty())
        {
            SearchValueChange change;
            for (const auto& step : steps)
            {
                change.deleted.insert(win32ui::ToLower(step.old_value.name));
            }
            ReconcileSearchValues(target, std::move(change));
        }
        const bool single = !reset && target.values.size() == 1;
        if (single)
        {
            MarkSessionDirty(*target.session.lock());
        }
        PushUndo(std::move(steps), &target);
        if (!single)
        {
            MarkSessionDirty(*target.session.lock());
        }
        RefreshValueTarget(target);
    }
    return first_error;
}

}
