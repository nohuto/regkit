// Copyright (C) 2026 nohuto
// SPDX-License-Identifier: AGPL-3.0-or-later

#include "win32/translation.h"

#include <win32ui/system/error_text.h>
#include <win32ui/system/paths.h>
#include <win32ui/text/language_pack.h>

namespace regkit::util
{
namespace
{

std::wstring LanguageFolder()
{
    return win32ui::JoinPath(win32ui::ModuleDirectory(), L"assets\\lang");
}

} // namespace

bool LoadLanguage(const std::wstring& code)
{
    return win32ui::LoadLanguage(LanguageFolder().c_str(), code) == ERROR_SUCCESS;
}

std::vector<win32ui::LanguagePack> InstalledLanguages()
{
    return win32ui::InstalledLanguages(LanguageFolder().c_str());
}

std::wstring TrDetail(const wchar_t* headline, std::wstring_view detail)
{
    return std::wstring(Tr(headline)).append(L"\n").append(detail);
}

std::wstring TrError(const wchar_t* headline, DWORD error)
{
    const std::wstring detail = win32ui::FormatWin32Error(error);
    return detail.empty() ? Tr(headline) : TrDetail(headline, detail);
}

std::wstring TrLabel(const wchar_t* label, std::wstring_view value)
{
    return std::wstring(Tr(label)).append(L": ").append(value);
}

} // namespace regkit::util
