// Copyright (C) 2026 nohuto
// SPDX-License-Identifier: AGPL-3.0-or-later

#pragma once

#include "changes/key_snapshot.h"
#include "changes/value_comments.h"
#include "registry/registry_store.h"
#include "registry/registry_value.h"

#include <win32ui/handle_owner.h>

#include <cstdint>
#include <memory>
#include <optional>
#include <string>
#include <string_view>
#include <vector>

namespace regkit::changes
{

struct UndoOperation
{
    enum class Type
    {
        kCreateKey,
        kDeleteKey,
        kRenameKey,
        kCreateValue,
        kDeleteValue,
        kModifyValue,
        kRenameValue,
        kReplaceKey,
        kGroup,
    };

    Type type = Type::kCreateKey;
    uint64_t timestamp = 0;
    RegistryNode node;
    std::wstring name;
    std::wstring new_name;
    RegistryValue old_value;
    RegistryValue new_value;
    KeySnapshot key_snapshot;
    std::optional<std::vector<CommentRule>> comments;
    std::vector<CommentRule> displaced_comments;
    std::shared_ptr<win32ui::UniqueFile> hive_before;
    std::shared_ptr<win32ui::UniqueFile> hive_after;
    std::wstring native_name;
    std::vector<std::pair<RegistryNode, KeySnapshot>> volatile_keys;
    std::vector<UndoOperation> steps;
};

class UndoStack
{
  public:
    void Push(UndoOperation operation);
    void Push(std::vector<UndoOperation> steps);
    void CompletePartial(UndoOperation group, size_t replayed, bool redo, bool drop_failed);
    std::optional<UndoOperation> Take(bool redo);
    void CompleteUndo(UndoOperation operation);
    void CompleteRedo(UndoOperation operation);

    bool CanTake(bool redo) const noexcept;
    bool ChangedSince(const RegistryNode& node, std::wstring_view value_name, uint64_t timestamp) const;

  private:
    std::vector<UndoOperation> undo_;
    std::vector<UndoOperation> redo_;
};

}
