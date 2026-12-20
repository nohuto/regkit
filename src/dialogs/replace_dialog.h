// Copyright (C) 2026 nohuto
// SPDX-License-Identifier: AGPL-3.0-or-later

#pragma once

#include <windows.h>

#include <vector>

namespace regkit::search
{
struct ReplaceOptions;
}

namespace regkit::workspace
{
class DialogFields;
}

namespace regkit
{

struct RegistryRootEntry;

bool ShowReplaceDialog(HWND owner, search::ReplaceOptions* result, const std::vector<RegistryRootEntry>& roots);
void ReplaceDialogFields(workspace::DialogFields& fields, search::ReplaceOptions* result);

} // namespace regkit
