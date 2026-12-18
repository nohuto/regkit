// Copyright (C) 2026 nohuto
// SPDX-License-Identifier: AGPL-3.0-or-later

#pragma once

#include "search/replace.h"

#include <windows.h>

#include <string>

namespace regkit::workspace
{
class DialogFields;
}

namespace regkit
{

bool ShowReplaceDialog(HWND owner, search::ReplaceOptions* result);
void ReplaceDialogFields(workspace::DialogFields& fields, search::ReplaceOptions* result);

}
