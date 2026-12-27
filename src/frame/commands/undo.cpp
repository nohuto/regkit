// Copyright (C) 2026 nohuto
// SPDX-License-Identifier: AGPL-3.0-or-later

#include "frame/window_impl.h"

#include "changes/key_snapshot.h"
#include "frame/detail/control_detail.h"
#include "regfile/registry_transfer.h"
#include "registry/registry_path.h"
#include "ui/feedback.h"
#include "win32/shell_paths.h"
#include "win32/translation.h"
#include "workspace/state_file.h"

#include <win32ui/system/strings.h>

#include <algorithm>
#include <iterator>
#include <map>
#include <unordered_map>
#include <unordered_set>
#include <utility>

namespace regkit
{

using namespace window_detail;

void MainWindow::Impl::PushUndo(changes::UndoOperation operation, const ValueTarget* target)
{
    if (operation.type == changes::UndoOperation::Type::kRenameKey)
    {
        ReconcileSearchOperations({session_, 0, {}, CurrentTabSource()}, {&operation, 1}, true);
    }
    std::vector<changes::UndoOperation> steps;
    steps.push_back(std::move(operation));
    PushUndo(std::move(steps), target);
}

void MainWindow::Impl::PushUndo(std::vector<changes::UndoOperation> steps, const ValueTarget* target)
{
    const auto session = target ? target->session.lock() : session_;
    UpdateComments(steps, target ? target->source : CurrentTabSource(), true);
    session->undo.Push(std::move(steps));
    if (SearchTab* tab = target ? ShownSearchTab() : nullptr)
    {
        tab->undo_session = session;
    }
    UpdateToolbarStates();
}

// a search tab undoes only in the session it was opened from or last edited, when that tab is behind it and owns every selected hit
const MainWindow::Impl::TabEntry* MainWindow::Impl::SearchUndoOwner(const SearchTab& tab)
{
    const auto owner = std::ranges::find(tabs_, &browse_.tree(), &TabEntry::tree);
    if (tab.is_compare || owner == tabs_.end() || !owner->session || owner->session != session_ || tab.undo_session.lock() != session_)
    {
        return nullptr;
    }
    for (const int row : win32ui::SelectedListItems(search_results_list_))
    {
        const TabEntry* source = static_cast<size_t>(row) < tab.results.size() ? SearchSourceTab(tab, tab.results[static_cast<size_t>(row)].source) : nullptr;
        if (!source || source->session != session_)
        {
            return nullptr;
        }
    }
    return &*owner;
}

namespace
{

using Type = changes::UndoOperation::Type;

std::optional<std::wstring> FreeName(const std::unordered_set<std::wstring>& names, std::wstring base)
{
    if (!names.contains(win32ui::ToLower(base)))
    {
        return base;
    }
    for (int i = 2; i < 10000; ++i)
    {
        std::wstring next = base + L" (" + std::to_wstring(i) + L")";
        if (!names.contains(win32ui::ToLower(next)))
        {
            return next;
        }
    }
    return std::nullopt;
}

bool TouchesKeys(const changes::UndoOperation& operation)
{
    return operation.type == Type::kCreateKey || operation.type == Type::kDeleteKey || operation.type == Type::kRenameKey || operation.type == Type::kReplaceKey ||
           std::any_of(operation.steps.begin(), operation.steps.end(), TouchesKeys);
}

// a failed delete can leave subtrees missing from the next capture
void KeepEarlier(changes::KeySnapshot* current, const changes::KeySnapshot& earlier)
{
    for (const changes::KeySnapshot& child : earlier.children)
    {
        const auto found = std::find_if(current->children.begin(), current->children.end(), [&](const changes::KeySnapshot& entry) { return win32ui::EqualsInsensitive(entry.name, child.name); });
        if (found == current->children.end())
        {
            current->children.push_back(child);
        }
        else if (child.link_target.empty() && found->link_target.empty())
        {
            KeepEarlier(&*found, child);
        }
    }
}

LONG ReplayStep(changes::UndoOperation& operation, bool redo, bool* rename_left_both_names, std::wstring* temporary, bool* changed, SECURITY_INFORMATION* dropped, size_t* replayed = nullptr)
{
    switch (operation.type)
    {
    case Type::kCreateKey:
    case Type::kDeleteKey:
        {
            if (redo != (operation.type == Type::kDeleteKey))
            {
                return changes::RestoreKey(operation.node, operation.key_snapshot, changed, dropped);
            }
            const RegistryNode key = ChildNode(operation.node, operation.key_snapshot.name);
            // rollback also needs children added after the operation
            changes::KeySnapshot current = changes::CaptureKey(key);
            if (!current.complete)
            {
                return ERROR_CANTREAD;
            }
            bool removed = false;
            const LONG status = RegistryStore::DeleteKey(key, &removed);
            if (status == ERROR_SUCCESS)
            {
                operation.key_snapshot = std::move(current);
                return ERROR_SUCCESS;
            }
            if (!removed)
            {
                return status;
            }
            std::vector<std::pair<RegistryNode, changes::KeySnapshot>> lost;
            changes::RestoreMissingKeys(key, current, &lost);
            if (!lost.empty())
            {
                *changed = true;
                KeepEarlier(&current, operation.key_snapshot);
                operation.key_snapshot = std::move(current);
            }
            return status;
        }
    case Type::kRenameKey:
        return RegistryStore::RenameKey(ChildNode(operation.node, redo ? operation.name : operation.new_name), redo ? operation.new_name : operation.name, temporary);
    case Type::kCreateValue:
    case Type::kDeleteValue:
    case Type::kModifyValue:
        {
            const RegistryValue* expected = operation.type == Type::kCreateValue ? nullptr : &operation.old_value;
            const RegistryValue* replacement = operation.type == Type::kDeleteValue ? nullptr : &operation.new_value;
            if (!redo)
            {
                std::swap(expected, replacement);
            }
            const auto& name = expected ? expected->name : replacement->name;
            RegistryValue current;
            bool missing = false;
            if (!RegistryStore::QueryValue(operation.node, name, expected ? &current : nullptr, &missing) && !missing)
            {
                return ERROR_CANTREAD;
            }
            if (expected ? missing || current.type != expected->type || current.data != expected->data : !missing)
            {
                return ERROR_TRANSACTIONAL_CONFLICT;
            }
            return replacement ? RegistryStore::SetValue(operation.node, replacement->name, replacement->type, replacement->data)
                               : RegistryStore::DeleteValue(operation.node, name);
        }
    case Type::kReplaceKey:
        {
            const auto& copy = redo ? operation.hive_after : operation.hive_before;
            if (!copy)
            {
                return ERROR_INVALID_HANDLE;
            }
            LONG status = RestoreKeyCopy(operation.node.root, operation.node.subkey, ViewOf(operation.node), copy->get(), &operation.native_name);
            if (status != ERROR_SUCCESS)
            {
                return status;
            }
            *changed = true;
            if (redo)
            {
                return ERROR_SUCCESS;
            }
            for (const auto& [parent, snapshot] : operation.volatile_keys)
            {
                const LONG result = changes::RestoreKey(parent, snapshot);
                if (status == ERROR_SUCCESS)
                {
                    status = result;
                }
            }
            return status;
        }
    case Type::kRenameValue:
        return RegistryStore::RenameValue(operation.node, redo ? operation.name : operation.new_name, redo ? operation.new_name : operation.name, rename_left_both_names, temporary);
    case Type::kGroup:
        {
            // later steps may depend on the failed one
            const size_t count = operation.steps.size();
            size_t index = replayed ? *replayed : 0;
            LONG status = ERROR_SUCCESS;
            while (index < count)
            {
                status = ReplayStep(operation.steps[redo ? index : count - 1 - index], redo, rename_left_both_names, temporary, changed, dropped);
                if (status != ERROR_SUCCESS)
                {
                    break;
                }
                *dropped = 0;
                ++index;
            }
            if (replayed)
            {
                *replayed = index;
            }
            return status;
        }
    }
    return ERROR_INVALID_PARAMETER;
}

} // namespace

void MainWindow::Impl::UpdateComments(std::span<changes::UndoOperation> steps, search::Source source, bool redo)
{
    std::vector<CommentMutation> mutations;
    changes::CommentRoot root;
    for (size_t i = 0; i < steps.size(); ++i)
    {
        auto& op = steps[redo ? i : steps.size() - 1 - i];
        const bool rename = op.type == Type::kRenameKey || op.type == Type::kRenameValue;
        const bool remove = redo ? op.type == Type::kDeleteKey || op.type == Type::kDeleteValue : op.type == Type::kCreateKey || op.type == Type::kCreateValue;
        if (!rename && !remove && !op.comments)
        {
            continue;
        }
        if (mutations.empty() || mutations.back().operation->node.root != op.node.root || source.view != op.node.view)
        {
            source.view = op.node.view;
            root = CommentSource(source, op.node.root);
        }
        const bool key = op.type == Type::kRenameKey || op.type == Type::kCreateKey || op.type == Type::kDeleteKey;
        const auto& value = op.type == Type::kCreateValue ? op.new_value : op.old_value;
        const auto& name = rename ? (redo ? op.name : op.new_name) : (key ? op.key_snapshot.name : value.name);
        const auto& next = redo ? op.new_name : op.name;
        const auto path = CommentKeyPath(op.node);
        changes::CommentTarget target(key ? registry_path::JoinSubkey(path, name) : path, name, 0, 0, key, root);
        mutations.push_back({std::move(target), &op, rename ? &next : nullptr});
    }
    if (!mutations.empty() && !SaveComments(value_comments_, mutations))
    {
        ReportFileError(CommentsPath(), L"", util::Tr(L"The comment couldn't be saved."));
    }
}

bool MainWindow::Impl::SaveComments(const changes::ValueComments& previous, std::span<CommentMutation> mutations)
{
    const workspace::StateLock lock(util::GetAppDataFolder(), L"Comments");
    const auto file = CommentsPath();
    std::vector<changes::CommentRule> disk;
    const bool writable = lock.owned() && changes::LoadComments(file, &disk);
    if (!writable && mutations.empty())
    {
        return false;
    }
    changes::ValueComments updated;
    bool changed = mutations.empty() || pending_comments_.has_value();
    if (writable && changed)
    {
        updated.Merge(disk);
        if (pending_comments_)
        {
            updated.ApplyChanges(pending_comments_->base, value_comments_, pending_comments_->replaced);
        }
        else
        {
            updated.ApplyChanges(previous, value_comments_, {});
        }
    }
    if (!mutations.empty())
    {
        const auto& current = pending_comments_ ? updated.rules() : disk;
        auto rules = writable ? current : value_comments_.rules();
        const auto less = [](std::wstring_view left, std::wstring_view right) { return win32ui::CompareInsensitive(left, right) < 0; };
        std::map<std::wstring_view, CommentMutation*, decltype(less)> values;
        for (auto& item : mutations)
        {
            if (mutations.size() == 1 || item.rename || item.target.key || item.operation->comments)
            {
                break;
            }
            values.emplace(item.target.name, &item);
        }
        const bool bulk = values.size() == mutations.size();
        if (bulk)
        {
            for (auto& item : mutations)
            {
                item.operation->comments.emplace();
            }
            const auto removed = std::erase_if(rules, [&](const changes::CommentRule& rule) {
                const auto found = values.find(rule.name);
                if (found == values.end() || !found->second->target.Owns(rule))
                {
                    return false;
                }
                auto& captured = *found->second->operation->comments;
                captured.push_back(rule);
                captured.back().key_path.clear();
                return true;
            });
            changed = changed || removed;
        }
        const auto remaining = bulk ? std::span<CommentMutation>() : mutations;
        for (auto& [target, op, rename] : remaining)
        {
            if (!op->comments || rename)
            {
                std::vector<changes::CommentRule> captured;
                std::erase_if(rules, [&](const changes::CommentRule& rule) {
                    if (!target.Owns(rule))
                    {
                        return false;
                    }
                    captured.push_back(rule);
                    captured.back().key_path.erase(0, target.path.size());
                    return true;
                });
                changed = changed || !captured.empty();
                const bool source_changed = op->comments && !op->comments->empty() && !win32ui::EqualsInsensitive(op->comments->front().source, target.source);
                if (!source_changed || !captured.empty())
                {
                    op->comments = std::move(captured);
                }
                if (!rename)
                {
                    continue;
                }
            }
            if (rename)
            {
                if (target.key)
                {
                    target.path.replace(target.path.size() - target.name.size(), target.name.size(), *rename);
                }
                else
                {
                    target.name = *rename;
                }
                auto displaced = std::exchange(op->displaced_comments, {});
                const auto removed = std::erase_if(rules, [&](const changes::CommentRule& rule) {
                    if (!target.Owns(rule))
                    {
                        return false;
                    }
                    op->displaced_comments.push_back(rule);
                    return true;
                });
                rules.insert(rules.end(), std::make_move_iterator(displaced.begin()), std::make_move_iterator(displaced.end()));
                changed = changed || removed || !displaced.empty();
            }
            changed = changed || !op->comments->empty();
            const bool keep = rename && RegistryStore::IsOfflineRoot(op->node.root);
            for (auto& rule : *op->comments)
            {
                rule.source = target.source;
                auto& restored = keep ? rules.emplace_back(rule) : rules.emplace_back(std::move(rule));
                restored.key_path.insert(0, target.path);
                if (!target.key)
                {
                    restored.name = target.name;
                }
            }
            if (!keep)
            {
                op->comments.reset();
            }
        }
        updated = {};
        updated.Merge(rules);
    }
    const bool saved = writable && (!changed || updated.Save(file));
    if (saved)
    {
        pending_comments_.reset();
    }
    else if (mutations.empty())
    {
        return false;
    }
    else
    {
        if (!pending_comments_)
        {
            pending_comments_.emplace().base = std::move(value_comments_);
        }
        if (writable)
        {
            pending_comments_->base = {};
            pending_comments_->base.Merge(disk);
        }
        for (auto& mutation : mutations)
        {
            pending_comments_->replaced.push_back(std::move(mutation.target));
        }
    }
    value_comments_ = std::move(updated);
    comments_loaded_ = true;
    return saved;
}

MainWindow::Impl::ReplayResult MainWindow::Impl::ApplyUndoOperation(changes::UndoOperation& operation, bool redo, const search::Source& source, size_t* replayed, bool* left_both_names, std::wstring* temporary, LONG* error, const std::wstring* revert)
{
    const RegistrySession* session = session_.get();
    const RegistryTree* tree = &browse_.tree();
    std::optional<std::wstring> restored_value;
    size_t steps = 0;
    bool changed = false;
    SECURITY_INFORMATION dropped = 0;
    const auto replay = [&] {
        const size_t start = steps;
        *error = ReplayStep(operation, redo, left_both_names, temporary, &changed, &dropped, &steps);
        const bool group = operation.type == Type::kGroup;
        const auto members = group ? std::span(operation.steps) : std::span(&operation, 1);
        const size_t end = group ? steps : (*error == ERROR_SUCCESS ? 1 : 0);
        const auto completed = members.subspan(redo ? start : members.size() - end, end - start);
        UpdateComments(completed, source, redo);
        const bool partial_rename = *left_both_names || !temporary->empty();
        changed = changed || partial_rename;
        ReconcileSearchOperations({session_, 0, {}, source}, completed, redo);
        std::vector<HistoryEntry> history;
        history.reserve(completed.size());
        for (size_t i = 0; i < completed.size(); ++i)
        {
            history.push_back(StepHistoryEntry(completed[redo ? i : completed.size() - 1 - i], redo, redo ? L"Redo: " : L"Undo: "));
            if (revert)
            {
                history.back().action = *revert;
            }
        }
        AppendHistoryEntries(std::move(history), source);
        if (partial_rename && !search_tabs_.empty())
        {
            const auto& op = members[redo ? end : members.size() - 1 - end];
            if (op.type == Type::kRenameValue)
            {
                ValueTarget target{session_, 0, op.node, source};
                target.source.view = op.node.view;
                target.values.push_back({redo ? op.name : op.new_name});
                const auto& name = redo ? op.new_name : op.name;
                RefreshRenamedValue(target, temporary->empty() ? name : *temporary, *left_both_names);
            }
        }
        return *error == ERROR_SUCCESS;
    };
    bool ok = replay();
    bool cancelled = false;
    while (!ok && dropped)
    {
        std::wstring names;
        for (const auto& [part, name] : {std::pair{OWNER_SECURITY_INFORMATION, util::Tr(L"Owner")}, {GROUP_SECURITY_INFORMATION, util::Tr(L"Group")}, {LABEL_SECURITY_INFORMATION, util::Tr(L"Integrity level")}, {SACL_SECURITY_INFORMATION, L"SACL"}})
        {
            if (dropped & part)
            {
                names.append(names.empty() ? L"" : L"\r\n").append(name);
            }
        }
        if (ui::PromptKeyChoice(hwnd_, util::Tr(L"These security settings can't be restored with the current rights. Restore the key and its values without them?"), names, revert ? util::Tr(L"Revert") : (redo ? util::Tr(L"Redo") : util::Tr(L"Undo")), util::Tr(L"Restore"), L"", util::Tr(L"Cancel")) != IDYES ||
            !EnsureSameTarget(session, tree, nullptr))
        {
            cancelled = true;
            break;
        }
        ok = replay();
    }
    *replayed = steps;

    const bool changed_some = changed || steps > 0;
    if (TouchesKeys(operation) && (ok || changed_some))
    {
        if (operation.type == Type::kGroup)
        {
            RefreshWholeTree();
        }
        else
        {
            RefreshTreeSelection();
            if (!browse_.current_node() || !SameNode(*browse_.current_node(), operation.node))
            {
                RefreshTreeItem(FindTreeItem(registry_path::Build(operation.node)));
            }
        }
    }
    if (ok)
    {
        switch (operation.type)
        {
        case Type::kCreateKey:
        case Type::kDeleteKey:
            if (redo == (operation.type == Type::kCreateKey))
            {
                SelectTreePath(registry_path::Build(operation.node) + L"\\" + operation.key_snapshot.name);
            }
            break;
        case Type::kRenameKey:
            if (std::wstring path = registry_path::Build(operation.node); !path.empty())
            {
                SelectTreePath(path + L"\\" + (redo ? operation.new_name : operation.name));
            }
            break;
        case Type::kCreateValue:
        case Type::kDeleteValue:
            if (redo == (operation.type == Type::kCreateValue))
            {
                restored_value = redo ? operation.new_value.name : operation.old_value.name;
            }
            break;
        default:
            break;
        }
    }

    if (ok || changed_some)
    {
        MarkOfflineDirty();
        if (browse_.current_node())
        {
            UpdateValueListForNode(browse_.current_node());
            if (restored_value && SameNode(*browse_.current_node(), operation.node))
            {
                SelectValueAfterRefresh(*restored_value);
            }
        }
    }
    if (cancelled)
    {
        return ReplayResult::kCancelled;
    }
    if (changed_some && !ok)
    {
        return ReplayResult::kPartial;
    }
    return ok ? ReplayResult::kSuccess : ReplayResult::kUnchanged;
}

bool MainWindow::Impl::SameNode(const RegistryNode& left, const RegistryNode& right)
{
    if (left.root != right.root || ViewOf(left) != ViewOf(right))
    {
        return false;
    }
    if (!win32ui::EqualsInsensitive(left.subkey, right.subkey))
    {
        return false;
    }
    return win32ui::EqualsInsensitive(left.root_name, right.root_name);
}

bool MainWindow::Impl::EnsureSameTarget(const ValueTarget& target)
{
    const auto session = target.session.lock();
    if (target.tab_id)
    {
        const size_t index = static_cast<size_t>(TabCtrl_GetCurSel(tab_));
        if (index < tabs_.size() && tabs_[index].id == target.tab_id && tabs_[index].session == session)
        {
            return EnsureSameTarget(session.get(), tabs_[index].tree, &target.node);
        }
    }
    else if (const auto tab = std::ranges::find(search_tabs_, target.generation, &SearchTab::generation); session && tab != search_tabs_.end())
    {
        std::unordered_map<uint64_t, size_t> selected;
        for (size_t i = 0; i < target.values.size(); ++i)
        {
            selected.emplace(target.values[i].row_id, i);
        }
        std::vector<int> rows(target.values.size(), -1);
        for (size_t i = 0; i < tab->results.size() && !selected.empty(); ++i)
        {
            const auto found = selected.find(tab->results[i].row_id);
            if (found != selected.end())
            {
                rows[found->second] = static_cast<int>(i);
                selected.erase(found);
            }
        }
        const auto current = SearchValueTarget(*tab, rows);
        if (current && current->session.lock() == session && search::SameSource(current->source, target.source) &&
            SameNode(current->node, target.node) && std::ranges::equal(current->values, target.values, {}, &ValueTarget::Item::name, &ValueTarget::Item::name))
        {
            return true;
        }
    }
    ui::ShowError(hwnd_, util::Tr(L"The selected key changed while the dialog was open. Nothing was changed."));
    return false;
}

// a modal loop can switch tabs or follow a handoff, local tabs share one session but not their tree
bool MainWindow::Impl::EnsureSameTarget(const RegistrySession* session, const RegistryTree* tree, const RegistryNode* node)
{
    if (session_.get() == session && &browse_.tree() == tree && (!node || (browse_.current_node() && SameNode(*browse_.current_node(), *node))))
    {
        return true;
    }
    ui::ShowError(hwnd_, util::Tr(L"The selected key changed while the dialog was open. Nothing was changed."));
    return false;
}

LONG MainWindow::Impl::MakeUniqueValueName(const RegistryNode& node, std::wstring* name)
{
    std::unordered_set<std::wstring> names;
    RegistryStore::KeyEnumResult result;
    bool reserved = false;
    const bool listed = RegistryStore::EnumKeyStreaming(node, {.values = true}, &result, [&](const ValueInfo& value, const BYTE*, DWORD) {
        if (!reserved && result.info_valid)
        {
            names.reserve(result.info.value_count);
        }
        reserved = true;
        names.insert(win32ui::ToLower(value.name));
        return true;
    },
                                                        {});
    if (!listed || result.error != ERROR_SUCCESS)
    {
        return result.error == ERROR_SUCCESS ? ERROR_CANTREAD : result.error;
    }
    return MakeUniqueValueName(names, name);
}

LONG MainWindow::Impl::MakeUniqueValueName(const std::unordered_set<std::wstring>& names, std::wstring* name)
{
    auto unique = FreeName(names, name->empty() && names.contains(L"") ? L"Default" : *name);
    if (!unique)
    {
        return ERROR_ALREADY_EXISTS;
    }
    *name = std::move(*unique);
    return ERROR_SUCCESS;
}

std::optional<std::wstring> MainWindow::Impl::MakeUniqueKeyName(const RegistryNode& node, std::wstring_view base) const
{
    std::unordered_set<std::wstring> names;
    for (const std::wstring& name : RegistryStore::EnumSubKeyNames(node, false))
    {
        names.insert(win32ui::ToLower(name));
    }
    return FreeName(names, base.empty() ? L"New Key" : std::wstring(base));
}

bool MainWindow::Impl::ResolvePathToNode(std::wstring_view path, RegistryNode* node) const
{
    return ResolvePathInRoots(browse_.roots(), path, node);
}

bool MainWindow::Impl::ResolvePathInRoots(const std::vector<RegistryRootEntry>& roots, std::wstring_view path, RegistryNode* node)
{
    if (path.empty())
    {
        return false;
    }
    for (const auto& root_entry : roots)
    {
        const size_t name_size = root_entry.path_name.size();
        if (!win32ui::StartsWithInsensitive(path, root_entry.path_name) ||
            (path.size() > name_size && path[name_size] != L'\\' && path[name_size] != L'/'))
        {
            continue;
        }
        const std::wstring_view tail = path.substr(std::min(path.size(), name_size + 1));
        node->root = root_entry.root;
        node->view = root_entry.view;
        node->root_name = root_entry.path_name;
        node->subkey = registry_path::RawName(tail);
        // the null symbol is a valid name character too
        if (tail.find(L'\x2400') != std::wstring_view::npos && !RegistryStore::KeyExists(*node))
        {
            RegistryNode literal = *node;
            literal.subkey = std::wstring(tail);
            if (RegistryStore::KeyExists(literal))
            {
                node->subkey = std::move(literal.subkey);
            }
        }
        return true;
    }
    return false;
}

} // namespace regkit
