// Copyright (C) 2026 nohuto
// SPDX-License-Identifier: AGPL-3.0-or-later

#pragma once

#include <windows.h>

#include <functional>

namespace regkit
{

struct RegistryNode;

bool ShowRegistryPermissions(HWND owner, const RegistryNode& node, const std::function<bool()>& can_apply = {});

} // namespace regkit
