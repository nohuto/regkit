// Copyright (C) 2026 nohuto
// SPDX-License-Identifier: AGPL-3.0-or-later

#pragma once

#include "registry/registry_store.h"

#include <windows.h>

namespace regkit
{

bool ShowRegistryPermissions(HWND owner, const RegistryNode& node);

}
