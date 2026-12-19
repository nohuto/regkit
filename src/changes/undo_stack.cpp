// Copyright (C) 2026 nohuto
// SPDX-License-Identifier: AGPL-3.0-or-later

#include "changes/undo_stack.h"

#include "changes/change_history.h"
#include "registry/registry_path.h"

#include <win32ui/system/strings.h>

#include <algorithm>
#include <iterator>
#include <span>

namespace regkit::changes
{

void UndoStack::Push(UndoOperation operation)
{
    const auto steps = operation.type == UndoOperation::Type::kGroup ? std::span(operation.steps) : std::span(&operation, 1);
    for (auto& step : steps)
    {
        if (!step.timestamp)
        {
            step.timestamp = NextChangeTimestamp();
        }
    }
    undo_.push_back(std::move(operation));
    redo_.clear();
}

void UndoStack::Push(std::vector<UndoOperation> steps)
{
    if (steps.size() == 1)
    {
        Push(std::move(steps.front()));
        return;
    }
    if (!steps.empty())
    {
        UndoOperation group;
        group.type = UndoOperation::Type::kGroup;
        group.steps = std::move(steps);
        Push(std::move(group));
    }
}

void UndoStack::CompletePartial(UndoOperation group, size_t replayed, bool redo, bool drop_failed)
{
    auto& steps = group.steps;
    const auto first = redo ? steps.begin() : steps.end() - static_cast<std::ptrdiff_t>(replayed);
    const auto last = first + static_cast<std::ptrdiff_t>(replayed);
    UndoOperation done;
    done.type = UndoOperation::Type::kGroup;
    done.steps.assign(std::make_move_iterator(first), std::make_move_iterator(last));
    steps.erase(first, last);
    if (drop_failed && !steps.empty())
    {
        steps.erase(redo ? steps.begin() : steps.end() - 1);
    }
    if (!done.steps.empty())
    {
        (redo ? undo_ : redo_).push_back(std::move(done));
    }
    if (!steps.empty())
    {
        (redo ? redo_ : undo_).push_back(std::move(group));
    }
}

std::optional<UndoOperation> UndoStack::Take(bool redo)
{
    auto& stack = redo ? redo_ : undo_;
    if (stack.empty())
    {
        return std::nullopt;
    }
    UndoOperation operation = std::move(stack.back());
    stack.pop_back();
    return operation;
}

void UndoStack::CompleteUndo(UndoOperation operation)
{
    // newer redo steps may depend on the restored state
    if (operation.type == UndoOperation::Type::kReplaceKey && !operation.hive_after)
    {
        redo_.clear();
        return;
    }
    redo_.push_back(std::move(operation));
}

void UndoStack::CompleteRedo(UndoOperation operation)
{
    undo_.push_back(std::move(operation));
}

bool UndoStack::CanTake(bool redo) const noexcept
{
    return !(redo ? redo_ : undo_).empty();
}

bool UndoStack::ChangedSince(const RegistryNode& node, std::wstring_view value_name, uint64_t timestamp) const
{
    using Type = UndoOperation::Type;
    const auto changed = [&](const UndoOperation& op) {
        if (op.timestamp <= timestamp || op.node.root != node.root)
        {
            return false;
        }
        const auto affects_key = [&](std::wstring_view name) {
            return registry_path::HasComponentPrefix(node.subkey, registry_path::JoinSubkey(op.node.subkey, name));
        };
        const auto affects_value = [&](std::wstring_view name) {
            return win32ui::EqualsInsensitive(op.node.subkey, node.subkey) && win32ui::EqualsInsensitive(name, value_name);
        };
        switch (op.type)
        {
        case Type::kCreateKey:
        case Type::kDeleteKey:
            return affects_key(op.key_snapshot.name);
        case Type::kRenameKey:
            return affects_key(op.name) || affects_key(op.new_name);
        case Type::kReplaceKey:
            return op.node.subkey.empty() || registry_path::HasComponentPrefix(node.subkey, op.node.subkey);
        case Type::kCreateValue:
            return affects_value(op.new_value.name);
        case Type::kDeleteValue:
            return affects_value(op.old_value.name);
        case Type::kRenameValue:
            return affects_value(op.name) || affects_value(op.new_name);
        default:
            return false;
        }
    };
    const auto conflicts = [&](const UndoOperation& op) {
        return op.type == Type::kGroup ? std::ranges::any_of(op.steps, changed) : changed(op);
    };
    return std::ranges::any_of(undo_, conflicts) || std::ranges::any_of(redo_, conflicts);
}

}
