// Copyright (C) 2026 nohuto
// SPDX-License-Identifier: AGPL-3.0-or-later

#pragma once

#include "registry/registry_store.h"

#include <string>

namespace regkit::search
{

struct ReplaceOptions
{
    std::wstring find_text;
    std::wstring replace_text;
    std::wstring start_key;
    RegistryNode start_node;
    bool recursive = true;
    bool match_case = false;
    bool match_whole = false;
    bool use_regex = false;
    bool replace_keys = false;
    bool replace_values = true;
    bool replace_data = true;
    bool number_decimal = true;
    bool number_hex = false;
};

} // namespace regkit::search
