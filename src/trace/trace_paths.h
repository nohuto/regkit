// Copyright (C) 2026 nohuto
// SPDX-License-Identifier: AGPL-3.0-or-later

#pragma once

#include <string>

namespace regkit::trace
{

struct Normalizers;

std::wstring NormalizeKeyPathBasic(const std::wstring& text);
std::wstring LookupPathLower(const std::wstring& text, bool resolve_links);
std::wstring NormalizeSelectionPath(const std::wstring& text);
Normalizers PathNormalizers();
std::wstring MapControlSetToCurrent(const std::wstring& path);

} // namespace regkit::trace
