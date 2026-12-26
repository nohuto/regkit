// Copyright (C) 2026 nohuto
// SPDX-License-Identifier: AGPL-3.0-or-later

#pragma once

#include "win32/translation.h"

#include <windows.h>
#include <shtypes.h>

#include <string>
#include <vector>

namespace regkit::ui
{

void ShowError(HWND owner, const std::wstring& message);
void ShowStartError(HWND owner);
// background saves run often, the first failure of each file per session is shown
void ReportSaveFailure(HWND owner, const std::wstring& path, DWORD error);
void ShowWarning(HWND owner, const std::wstring& message);
void ShowInfo(HWND owner, const std::wstring& message);
void ShowAbout(HWND owner);
bool ConfirmRegFileMerge(HWND owner, const std::wstring& path);
void ShowRegFileMergeSucceeded(HWND owner, const std::wstring& path);
void ShowRegFileMergeFailed(HWND owner, const std::wstring& path, const std::wstring& detail);
bool ConfirmOverwrite(HWND owner, const std::wstring& path);
bool ConfirmConversionSkips(HWND owner, const std::vector<std::wstring>& skipped, const wchar_t* action = nullptr);
void ShowConversionSucceeded(HWND owner, const std::wstring& path);
std::wstring EditorText(std::wstring text, bool multiline = false);
bool ConfirmDelete(HWND owner, const std::wstring& title, const std::wstring& message, const std::vector<std::wstring>& names);

struct ChoiceButtonWidths
{
    int yes = 70;
    int no = 70;
    int cancel = 70;
};

int PromptKeyChoice(HWND owner, const std::wstring& message, const std::wstring& key_path, const std::wstring& title, const std::wstring& yes_label, const std::wstring& no_label, const std::wstring& cancel_label, ChoiceButtonWidths widths = {});
int PromptChoice(HWND owner, const std::wstring& message, const std::wstring& title, const std::wstring& yes_label, const std::wstring& no_label, const std::wstring& cancel_label, ChoiceButtonWidths widths = {}, int width = 420);
bool ConfirmPrivilegedRestart(HWND owner, const std::wstring& title);

inline constexpr COMDLG_FILTERSPEC kRegFileFilter[] = {{util::TrNoop(L"Registry Files (*.reg)"), L"*.reg"}, {util::TrNoop(L"All Files (*.*)"), L"*.*"}};
inline constexpr COMDLG_FILTERSPEC kHiveFileFilter[] = {{util::TrNoop(L"Hive Files (*.*)"), L"*.*"}};
inline constexpr COMDLG_FILTERSPEC kImportFileFilter[] = {
    {util::TrNoop(L"Registry Files (*.reg)"), L"*.reg"},
    {util::TrNoop(L"Registry Hive Files"), L"*.dat;*.hiv;*.hive;*.sav"},
    {util::TrNoop(L"All Files (*.*)"), L"*.*"},
};

} // namespace regkit::ui
