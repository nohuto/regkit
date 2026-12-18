// Copyright (C) 2026 nohuto
// SPDX-License-Identifier: AGPL-3.0-or-later

#include "frame/window_impl.h"

#include "frame/window_detail.h"
#include "regfile/registry_transfer.h"
#include "win32/translation.h"
#include "workspace/state_file.h"

namespace regkit
{

using namespace window_detail;

void MainWindow::Impl::PushUndo(changes::UndoOperation operation)
{
    std::vector<changes::UndoOperation> steps;
    steps.push_back(std::move(operation));
    PushUndo(std::move(steps));
}

void MainWindow::Impl::PushUndo(std::vector<changes::UndoOperation> steps)
{
    UpdateComments(steps, CurrentTabSource(), true);
    session_->undo.Push(std::move(steps));
    UpdateToolbarStates();
}

namespace
{

using Type = changes::UndoOperation::Type;

std::optional<std::wstring> FreeName(const std::unordered_set<std::wstring>& names, std::wstring base)
{
    if (!names.contains(ToLower(base)))
    {
        return base;
    }
    for (int i = 2; i < 10000; ++i)
    {
        std::wstring next = base + L" (" + std::to_wstring(i) + L")";
        if (!names.contains(ToLower(next)))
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
        const auto found = std::find_if(current->children.begin(), current->children.end(), [&](const changes::KeySnapshot& entry) { return EqualsInsensitive(entry.name, child.name); });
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

bool ReplayStep(changes::UndoOperation& operation, bool redo, bool* rename_left_both_names, bool* changed, SECURITY_INFORMATION* dropped, size_t* replayed = nullptr)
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
                return false;
            }
            bool removed = false;
            if (RegistryStore::DeleteKey(key, &removed))
            {
                operation.key_snapshot = std::move(current);
                return true;
            }
            if (!removed)
            {
                return false;
            }
            std::vector<std::pair<RegistryNode, changes::KeySnapshot>> lost;
            changes::RestoreMissingKeys(key, current, &lost);
            // retries need the keys that earlier attempts couldnt recreate
            if (!lost.empty())
            {
                *changed = true;
                KeepEarlier(&current, operation.key_snapshot);
                operation.key_snapshot = std::move(current);
            }
            return false;
        }
    case Type::kRenameKey:
        return RegistryStore::RenameKey(ChildNode(operation.node, redo ? operation.name : operation.new_name), redo ? operation.new_name : operation.name);
    case Type::kCreateValue:
        return redo ? RegistryStore::SetValue(operation.node, operation.new_value.name, operation.new_value.type, operation.new_value.data)
                    : RegistryStore::DeleteValue(operation.node, operation.new_value.name);
    case Type::kDeleteValue:
        return redo ? RegistryStore::DeleteValue(operation.node, operation.old_value.name)
                    : RegistryStore::SetValue(operation.node, operation.old_value.name, operation.old_value.type, operation.old_value.data);
    case Type::kModifyValue:
        {
            const RegistryValue& value = redo ? operation.new_value : operation.old_value;
            return RegistryStore::SetValue(operation.node, value.name, value.type, value.data);
        }
    case Type::kReplaceKey:
        {
            const auto& copy = redo ? operation.hive_after : operation.hive_before;
            if (!copy || RestoreKeyCopy(operation.node.root, operation.node.subkey, ViewOf(operation.node), copy->get(), &operation.native_name) != ERROR_SUCCESS)
            {
                return false;
            }
            *changed = true;
            if (redo)
            {
                return true;
            }
            bool restored = true;
            for (const auto& [parent, snapshot] : operation.volatile_keys)
            {
                restored = changes::RestoreKey(parent, snapshot) && restored;
            }
            return restored;
        }
    case Type::kRenameValue:
        return RegistryStore::RenameValue(operation.node, redo ? operation.name : operation.new_name, redo ? operation.new_name : operation.name, rename_left_both_names);
    case Type::kGroup:
        {
            // the steps after a failed one may depend on it
            const size_t count = operation.steps.size();
            size_t index = replayed ? *replayed : 0;
            while (index < count && ReplayStep(operation.steps[redo ? index : count - 1 - index], redo, rename_left_both_names, changed, dropped))
            {
                *dropped = 0;
                ++index;
            }
            if (replayed)
            {
                *replayed = index;
            }
            return index == count;
        }
    }
    return false;
}

}

void MainWindow::Impl::UpdateComments(std::span<changes::UndoOperation> steps, search::Source source, bool redo)
{
    const auto relevant = [redo](const changes::UndoOperation& op) {
        return op.type == Type::kRenameKey || op.type == Type::kRenameValue || !op.comments.empty() ||
               (redo ? op.type == Type::kDeleteKey || op.type == Type::kDeleteValue : op.type == Type::kCreateKey || op.type == Type::kCreateValue);
    };
    if (std::ranges::none_of(steps, relevant))
    {
        return;
    }
    if (source.kind == search::Source::Kind::kLocal)
    {
        source.view = steps.front().node.view;
    }
    const auto identity = CommentSource(source);
    const workspace::StateLock lock(util::GetAppDataFolder(), L"Comments");
    const auto file = CommentsPath();
    std::vector<changes::CommentRule> rules;
    const bool writable = lock.owned() && !comments_unreadable_ && changes::LoadComments(file, &rules);
    if (!writable)
    {
        rules = value_comments_.rules();
    }
    bool changed = false;
    for (size_t i = 0; i < steps.size(); ++i)
    {
        auto& op = steps[redo ? i : steps.size() - 1 - i];
        if (!relevant(op))
        {
            continue;
        }
        const bool rename = op.type == Type::kRenameKey || op.type == Type::kRenameValue;
        const bool restore = !op.comments.empty();
        const bool key = op.type == Type::kRenameKey || op.type == Type::kCreateKey || op.type == Type::kDeleteKey;
        const auto path = CommentKeyPath(op.node);
        const auto& value = op.type == Type::kCreateValue ? op.new_value : op.old_value;
        const auto& name = rename ? (redo ? op.name : op.new_name) : (key ? op.key_snapshot.name : value.name);
        const auto target = key ? registry_path::JoinSubkey(path, name) : name;
        const auto matches = [&](const changes::CommentRule& rule, std::wstring_view object) {
            if (rule.key_scope != changes::CommentKeyScope::kExact || !EqualsInsensitive(rule.source, identity))
            {
                return false;
            }
            return key ? registry_path::HasComponentPrefix(rule.key_path, object)
                       : !rule.key && EqualsInsensitive(rule.key_path, path) && EqualsInsensitive(rule.name, object);
        };
        if (!restore)
        {
            std::erase_if(rules, [&](const changes::CommentRule& rule) {
                if (!matches(rule, target))
                {
                    return false;
                }
                op.comments.push_back(rule);
                return true;
            });
        }
        if (op.comments.empty())
        {
            continue;
        }
        changed = true;
        if (rename || restore)
        {
            const auto& next = redo ? op.new_name : op.name;
            const auto destination = rename ? (key ? registry_path::JoinSubkey(path, next) : next) : target;
            std::erase_if(rules, [&](const changes::CommentRule& rule) { return matches(rule, destination); });
            for (auto& rule : op.comments)
            {
                if (key)
                {
                    rule.key_path.replace(0, target.size(), destination);
                }
                else
                {
                    rule.name = destination;
                }
                rules.push_back(std::move(rule));
            }
            op.comments.clear();
        }
    }
    if (changed)
    {
        value_comments_ = {};
        value_comments_.Merge(rules);
        comments_loaded_ = true;
        if (!writable || !value_comments_.Save(file))
        {
            ReportFileError(file, L"", util::Tr(L"The comment couldn't be saved."));
        }
    }
}

MainWindow::Impl::ReplayResult MainWindow::Impl::ApplyUndoOperation(changes::UndoOperation& operation, bool redo, size_t* replayed, bool* left_both_names)
{
    if (!browse_.current_node())
    {
        return ReplayResult::kUnchanged;
    }
    const RegistrySession* session = session_.get();
    const RegistryTree* tree = &browse_.tree();
    const auto source = CurrentTabSource();
    bool rename_left_both_names = false;
    std::optional<std::wstring> restored_value;
    size_t steps = 0;
    bool changed = false;
    SECURITY_INFORMATION dropped = 0;
    const auto replay = [&] {
        const size_t start = steps;
        const bool done = ReplayStep(operation, redo, &rename_left_both_names, &changed, &dropped, &steps);
        if (operation.type == Type::kGroup)
        {
            const auto completed = std::span(operation.steps).subspan(redo ? start : operation.steps.size() - steps, steps - start);
            UpdateComments(completed, source, redo);
        }
        else if (done)
        {
            UpdateComments({&operation, 1}, source, redo);
        }
        return done;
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
        if (ui::PromptKeyChoice(hwnd_, util::Tr(L"These security settings can't be restored with the current rights. Restore the key and its values without them?"), names, redo ? util::Tr(L"Redo") : util::Tr(L"Undo"), util::Tr(L"Restore"), L"", util::Tr(L"Cancel")) != IDYES ||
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
    *left_both_names = rename_left_both_names;
    if (ok)
    {
        switch (operation.type)
        {
        case Type::kCreateKey:
        case Type::kDeleteKey:
            if (redo == (operation.type == Type::kCreateKey))
            {
                SelectChildKey(operation.node, operation.key_snapshot.name);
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

    if (ok || rename_left_both_names || changed_some)
    {
        MarkOfflineDirty();
    }
    if ((ok || rename_left_both_names || changed_some) && browse_.current_node())
    {
        UpdateValueListForNode(browse_.current_node());
        if (ok && restored_value)
        {
            SelectValueAfterRefresh(*restored_value);
        }
    }
    if (cancelled)
    {
        return ReplayResult::kCancelled;
    }
    if (rename_left_both_names || (changed_some && !ok))
    {
        return ReplayResult::kPartial;
    }
    return ok ? ReplayResult::kSuccess : ReplayResult::kUnchanged;
}

bool MainWindow::Impl::SameNode(const RegistryNode& left, const RegistryNode& right) const
{
    if (left.root != right.root || ViewOf(left) != ViewOf(right))
    {
        return false;
    }
    if (!EqualsInsensitive(left.subkey, right.subkey))
    {
        return false;
    }
    return EqualsInsensitive(left.root_name, right.root_name);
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

std::optional<std::wstring> MainWindow::Impl::MakeUniqueValueName(const RegistryNode& node, std::wstring_view base) const
{
    std::unordered_set<std::wstring> names;
    RegistryStore::KeyEnumResult result;
    bool reserved = false;
    const bool listed = RegistryStore::EnumKeyStreaming(node, true, false, false, &result, [&](const ValueInfo& value, const BYTE*, DWORD) {
        if (!reserved && result.info_valid)
        {
            names.reserve(result.info.value_count);
        }
        reserved = true;
        names.insert(ToLower(value.name));
        return true;
    },
                                                        {});
    if (!listed || result.error != ERROR_SUCCESS)
    {
        return std::nullopt;
    }
    return FreeName(names, base.empty() && names.contains(L"") ? L"Default" : std::wstring(base));
}

std::optional<std::wstring> MainWindow::Impl::MakeUniqueKeyName(const RegistryNode& node, std::wstring_view base) const
{
    std::unordered_set<std::wstring> names;
    for (const std::wstring& name : RegistryStore::EnumSubKeyNames(node, false))
    {
        names.insert(ToLower(name));
    }
    return FreeName(names, base.empty() ? L"New Key" : std::wstring(base));
}

bool MainWindow::Impl::ResolvePathToNode(std::wstring_view path, RegistryNode* node) const
{
    return ResolvePathInRoots(browse_.roots(), path, node);
}

bool MainWindow::Impl::ResolvePathInRoots(const std::vector<RegistryRootEntry>& roots, std::wstring_view path, RegistryNode* node)
{
    if (!node || path.empty())
    {
        return false;
    }
    for (const auto& root_entry : roots)
    {
        const size_t name_size = root_entry.path_name.size();
        if (!StartsWithInsensitive(path, root_entry.path_name) ||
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

}
