// Copyright (C) 2026 nohuto
// SPDX-License-Identifier: AGPL-3.0-or-later

#include "frame/detail/file_detail.h"

#include <win32ui/system/paths.h>
#include <win32ui/system/strings.h>

namespace regkit::window_detail
{

bool IsKnownIconSetName(const std::wstring& value)
{
    return win32ui::EqualsInsensitive(value, kIconSetClassic) || win32ui::EqualsInsensitive(value, kIconSetPhosphor) ||
           win32ui::EqualsInsensitive(value, kIconSetCustom);
}

std::wstring NormalizeMachineName(const std::wstring& text)
{
    std::wstring trimmed = win32ui::TrimTrailingSeparators(win32ui::TrimWhitespace(text));
    if (trimmed.empty() || trimmed.starts_with(L"\\\\"))
    {
        return trimmed;
    }
    return L"\\\\" + trimmed;
}

std::wstring StripMachinePrefix(const std::wstring& machine)
{
    if (machine.starts_with(L"\\\\"))
    {
        return machine.substr(2);
    }
    return machine;
}

} // namespace regkit::window_detail
