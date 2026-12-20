// Copyright (C) 2026 nohuto
// SPDX-License-Identifier: AGPL-3.0-or-later

#pragma once

#include "win32/translation.h"

#include <windows.h>
#include <shtypes.h>

#include <atomic>
#include <string>
#include <string_view>
#include <vector>

namespace regkit::regfile
{

struct Operation;

enum class Format
{
    kReg,
    kBatch,
    kPowerShell,
};

inline constexpr COMDLG_FILTERSPEC kFormatFilters[] = {
    {util::TrNoop(L"Registry Files (*.reg)"), L"*.reg"},
    {util::TrNoop(L"Batch Files (*.bat;*.cmd)"), L"*.bat;*.cmd"},
    {util::TrNoop(L"PowerShell Scripts (*.ps1)"), L"*.ps1"},
};
inline constexpr COMDLG_FILTERSPEC kConvertFilter[] = {
    {util::TrNoop(L"Registry Scripts (*.reg;*.bat;*.cmd;*.ps1)"), L"*.reg;*.bat;*.cmd;*.ps1"},
    kFormatFilters[0],
    kFormatFilters[1],
    kFormatFilters[2],
    {util::TrNoop(L"All Files (*.*)"), L"*.*"},
};

bool FormatFromPath(std::wstring_view path, Format* format);
const wchar_t* FormatExtension(Format format);
bool ReadOperations(const std::wstring& path, Format format, std::vector<Operation>* operations, std::wstring* error);
bool ParseText(std::wstring_view content, Format format, std::vector<Operation>* operations, std::wstring* error, const std::atomic_bool* cancel = nullptr);
bool ReadRegistry(const std::wstring& key_path, REGSAM view, bool recursive, std::vector<Operation>* operations, std::wstring* error, std::vector<std::wstring>* skipped);
bool SelectKey(const std::wstring& key_path, bool recursive, std::vector<Operation>* operations, std::wstring* error);
std::wstring RenderOperations(Format format, const std::vector<Operation>& operations, bool admin_check, std::vector<std::wstring>* skipped, std::vector<size_t>* omitted = nullptr);
DWORD SaveRendered(const std::wstring& path, Format format, const std::wstring& text);

bool NormalizeKeyPath(std::wstring_view text, std::wstring* path);
bool NeedsAdmin(const std::vector<Operation>& operations);
std::vector<std::wstring> MultiStringItems(const std::vector<BYTE>& data);
std::wstring Describe(const Operation& operation, std::wstring_view reason);
bool ParseBatch(std::wstring_view content, std::vector<Operation>* output, std::wstring* error, const std::atomic_bool* cancel);
std::wstring RenderBatch(const std::vector<Operation>& operations, bool admin_check, std::vector<std::wstring>* skipped, std::vector<size_t>* omitted);
bool ParsePowerShell(std::wstring_view content, std::vector<Operation>* output, std::wstring* error, const std::atomic_bool* cancel);
std::wstring RenderPowerShell(const std::vector<Operation>& operations, bool admin_check, std::vector<std::wstring>* skipped, std::vector<size_t>* omitted);

} // namespace regkit::regfile
