// Copyright (C) 2026 nohuto
// SPDX-License-Identifier: AGPL-3.0-or-later

#pragma once

#include "win32/translation.h"

#include <win32ui/system/worker.h>

#include <windows.h>
#include <shtypes.h>

#include <cstdint>
#include <memory>
#include <string>
#include <vector>

namespace regkit
{
struct VirtualRegistryData;
}

namespace regkit::window_detail
{

constexpr wchar_t kIconSetPhosphor[] = L"phosphor";
constexpr wchar_t kIconSetClassic[] = L"classic";
constexpr wchar_t kIconSetCustom[] = L"custom";

bool IsKnownIconSetName(const std::wstring& value);

std::wstring AssetsIconsRoot();

constexpr COMDLG_FILTERSPEC kOfflineHiveFilter[] = {
    {util::TrNoop(L"Registry Hive Files"), L"*.dat;*.hiv;*.hive;*.sav;SYSTEM;SOFTWARE;SAM;SECURITY;DEFAULT;NTUSER.DAT;USRCLASS.DAT"},
    {util::TrNoop(L"All Files (*.*)"), L"*.*"},
};

std::wstring NormalizeMachineName(const std::wstring& text);

std::wstring StripMachinePrefix(const std::wstring& machine);

bool ReadActiveEntries(const std::wstring& path, std::vector<std::wstring>* entries, std::wstring* error);

struct RegFileParsePayload : win32ui::PostedPayload
{
    uint64_t generation = 0;
    std::wstring source_lower;
    std::vector<std::shared_ptr<VirtualRegistryData>> roots;
    std::wstring error;
};

}
