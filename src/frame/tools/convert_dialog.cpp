// Copyright (C) 2026 nohuto
// SPDX-License-Identifier: AGPL-3.0-or-later

#include "frame/tools/convert_dialog.h"

#include "registry/registry_path.h"
#include "registry/registry_store.h"
#include "resource.h"
#include "ui/autocomplete.h"
#include "ui/feedback.h"
#include "win32/file_dialog.h"
#include "win32/text_transform.h"
#include "win32/translation.h"
#include "workspace/dialog_state.h"

#include <win32ui/dialog/autocomplete.h>
#include <win32ui/dialog/combo_box.h>
#include <win32ui/dialog/dialog_layout.h>
#include <win32ui/dialog/dialog_window.h>
#include <win32ui/dialog/file_dialog.h>
#include <win32ui/handle_owner.h>
#include <win32ui/system/error_text.h>
#include <win32ui/system/file_io.h>
#include <win32ui/system/paths.h>
#include <win32ui/system/shell_open.h>
#include <win32ui/system/worker.h>
#include <win32ui/system_api.h>
#include <win32ui/window.h>

#include <ktmw32.h>

#include <algorithm>
#include <filesystem>
#include <initializer_list>
#include <set>

namespace regkit
{
namespace
{

constexpr UINT kKeysReady = WM_APP + 1;

struct Suggestions : win32ui::PostedPayload
{
    static constexpr auto kLess = [](const std::wstring& left, const std::wstring& right) {
        return util::CompareInsensitive(left, right) < 0;
    };

    WPARAM generation = 0;
    std::wstring path;
    regfile::Format format = regfile::Format::kReg;
    std::set<std::wstring, decltype(kLess)> keys;
};

struct Destination
{
    std::wstring path;
    win32ui::UniqueFile file;
    BY_HANDLE_FILE_INFORMATION info = {};
};

struct State
{
    ConvertSettings* settings = nullptr;
    RegistryNode seed;
    std::wstring suggestion_path;
    ConvertSource suggestion_source = ConvertSource::kRegistry;
    WPARAM generation = 0;
    win32ui::LatestTask<Suggestions> suggestions;
};

int Selection(HWND dialog, int id)
{
    return std::max(0, static_cast<int>(SendDlgItemMessageW(dialog, id, CB_GETCURSEL, 0, 0)));
}

ConvertSource SourceAt(HWND dialog)
{
    return static_cast<ConvertSource>(Selection(dialog, IDC_CONVERT_SOURCE));
}

regfile::Format FormatAt(HWND dialog)
{
    return static_cast<regfile::Format>(Selection(dialog, IDC_CONVERT_FORMAT));
}

regfile::Format SourceFormat(ConvertSource source)
{
    return static_cast<regfile::Format>(static_cast<int>(source) - 1);
}

std::wstring WithExtension(std::wstring path, regfile::Format format)
{
    regfile::Format current = regfile::Format::kReg;
    if (path.empty() || (regfile::FormatFromPath(path, &current) && current == format))
    {
        return path;
    }
    return win32ui::ReplaceFileExtension(std::move(path), regfile::FormatExtension(format));
}

void UpdateInputControls(HWND dialog)
{
    const bool file = SourceAt(dialog) != ConvertSource::kRegistry;
    EnableWindow(GetDlgItem(dialog, IDC_CONVERT_INPUT), file);
    EnableWindow(GetDlgItem(dialog, IDC_CONVERT_INPUT_BROWSE), file);
}

void PopulateKeys(HWND dialog, State* state)
{
    const ConvertSource source = SourceAt(dialog);
    const std::wstring path = win32ui::DialogItemText(dialog, IDC_CONVERT_INPUT);
    if (!path.empty() && source == state->suggestion_source && path == state->suggestion_path)
    {
        return;
    }
    state->suggestion_path.clear();
    HWND combo = GetDlgItem(dialog, IDC_CONVERT_KEY);
    const std::wstring current = win32ui::DialogItemText(dialog, IDC_CONVERT_KEY);
    SendMessageW(combo, CB_RESETCONTENT, 0, 0);
    SetWindowTextW(combo, current.c_str());
    ++state->generation;
    if (source == ConvertSource::kRegistry || path.empty())
    {
        return;
    }
    if (!state->suggestions.running())
    {
        state->suggestions.Start(L"ConvertKeys", [dialog](std::unique_ptr<Suggestions> result, const std::atomic_bool& cancel) {
            std::vector<regfile::Operation> operations;
            std::wstring error;
            std::wstring content;
            if (cancel.load() || !regfile::ReadText(result->path, &content, &error) || cancel.load())
            {
                return;
            }
            if (!regfile::ParseText(content, result->format, &operations, &error, &cancel) || operations.empty())
            {
                return;
            }
            for (regfile::Operation& operation : operations)
            {
                if (cancel.load())
                {
                    return;
                }
                result->keys.insert(std::move(operation.path));
            }
            while (!cancel.load() && !win32ui::PostPayload(dialog, kKeysReady, result->generation, result))
            {
                Sleep(50);
            }
        });
    }
    auto request = std::make_unique<Suggestions>();
    request->generation = state->generation;
    request->format = SourceFormat(source);
    request->path = path;
    state->suggestions.Submit(std::move(request));
}

DWORD ResolveOutput(const std::wstring& output, std::wstring* resolved)
{
    const std::filesystem::path target(win32ui::ExtendedPath(output.c_str()));
    std::error_code code;
    const auto directory = std::filesystem::canonical(target.parent_path(), code);
    if (code)
    {
        return static_cast<DWORD>(code.value());
    }
    *resolved = (directory / target.filename()).native();
    return ERROR_SUCCESS;
}

DWORD PublishOutput(const std::wstring& staged, const std::wstring& requested, const Destination& approved)
{
    std::wstring output;
    const DWORD status = ResolveOutput(requested, &output);
    if (status != ERROR_SUCCESS)
    {
        return status;
    }
    if (output != approved.path)
    {
        return ERROR_FILE_EXISTS;
    }
    if (!approved.file)
    {
        return MoveFileExW(staged.c_str(), output.c_str(), MOVEFILE_WRITE_THROUGH) ? ERROR_SUCCESS : GetLastError();
    }

    // a replacement by name can hit a different file after the identity check
    const win32ui::UniqueNullable<HMODULE, win32ui::NativeCloser<FreeLibrary>> ktm(LoadLibraryExW(L"ktmw32.dll", nullptr, LOAD_LIBRARY_SEARCH_SYSTEM32));
    const auto create = win32ui::ImportProc<decltype(&CreateTransaction)>(ktm.get(), "CreateTransaction");
    const auto commit = win32ui::ImportProc<decltype(&CommitTransaction)>(ktm.get(), "CommitTransaction");
    if (!create || !commit)
    {
        return ERROR_NOT_SUPPORTED;
    }
    const win32ui::UniqueHandle transaction(create(nullptr, nullptr, 0, 0, 0, 0, nullptr));
    if (!transaction)
    {
        return GetLastError();
    }
    win32ui::UniqueFile current;
    for (int retry = 0;; ++retry)
    {
        current.reset(CreateFileTransactedW(output.c_str(), FILE_READ_ATTRIBUTES | DELETE, FILE_SHARE_READ | FILE_SHARE_WRITE, nullptr, OPEN_EXISTING, FILE_FLAG_OPEN_REPARSE_POINT, nullptr, transaction.get(), nullptr, nullptr));
        if (current)
        {
            break;
        }
        const DWORD error = GetLastError();
        if (retry == 20 || (error != ERROR_SHARING_VIOLATION && error != ERROR_ACCESS_DENIED && error != ERROR_TRANSACTIONAL_CONFLICT))
        {
            return error;
        }
        Sleep(25);
    }
    BY_HANDLE_FILE_INFORMATION info = {};
    if (!GetFileInformationByHandle(current.get(), &info))
    {
        return GetLastError();
    }
    if (approved.info.dwVolumeSerialNumber != info.dwVolumeSerialNumber || approved.info.nFileIndexHigh != info.nFileIndexHigh ||
        approved.info.nFileIndexLow != info.nFileIndexLow)
    {
        return ERROR_FILE_EXISTS;
    }
    FILE_DISPOSITION_INFO dispose = {TRUE};
    if (!SetFileInformationByHandle(current.get(), FileDispositionInfo, &dispose, sizeof(dispose)))
    {
        return GetLastError();
    }
    current.reset();
    if (!MoveFileTransactedW(staged.c_str(), output.c_str(), nullptr, nullptr, MOVEFILE_WRITE_THROUGH, transaction.get()))
    {
        return GetLastError();
    }
    return commit(transaction.get()) ? ERROR_SUCCESS : GetLastError();
}

bool Convert(HWND dialog, State* state)
{
    ConvertSettings& settings = *state->settings;
    settings.source = SourceAt(dialog);
    settings.input_path = util::TrimWhitespace(win32ui::DialogItemText(dialog, IDC_CONVERT_INPUT));
    settings.key_path = win32ui::DialogItemText(dialog, IDC_CONVERT_KEY);
    const bool registry = settings.source == ConvertSource::kRegistry;
    const bool seeded = registry && state->seed.root && settings.key_path == registry_path::Build(state->seed);
    if (!seeded && (registry || SendDlgItemMessageW(dialog, IDC_CONVERT_KEY, CB_GETCURSEL, 0, 0) == CB_ERR))
    {
        settings.key_path = util::TrimWhitespace(settings.key_path);
    }
    settings.recursive = IsDlgButtonChecked(dialog, IDC_CONVERT_RECURSIVE) == BST_CHECKED;
    settings.format = FormatAt(dialog);
    settings.output_path = WithExtension(util::TrimWhitespace(win32ui::DialogItemText(dialog, IDC_CONVERT_OUTPUT)), settings.format);
    settings.admin_check = IsDlgButtonChecked(dialog, IDC_CONVERT_ADMIN) == BST_CHECKED;
    settings.open_in_editor = IsDlgButtonChecked(dialog, IDC_CONVERT_OPEN) == BST_CHECKED;
    SetDlgItemTextW(dialog, IDC_CONVERT_OUTPUT, settings.output_path.c_str());

    if (registry ? settings.key_path.empty() : settings.input_path.empty())
    {
        ui::ShowError(dialog, registry ? util::Tr(L"Registry key is required.") : util::Tr(L"Input file path is required."));
        return false;
    }
    if (settings.output_path.empty())
    {
        ui::ShowError(dialog, util::Tr(L"Output file path is required."));
        return false;
    }
    std::error_code file_error;
    if (!registry && (util::EqualsInsensitive(settings.input_path, settings.output_path) ||
                      std::filesystem::equivalent(settings.input_path, settings.output_path, file_error)))
    {
        ui::ShowError(dialog, util::Tr(L"The output file can't be the input file."));
        return false;
    }

    std::vector<regfile::Operation> operations;
    std::wstring error;
    std::vector<std::wstring> skipped;
    win32ui::UniqueFile input;
    if (!registry)
    {
        const auto path = win32ui::ExtendedPath(settings.input_path.c_str());
        input.reset(CreateFileW(path.c_str(), GENERIC_READ, FILE_SHARE_READ | FILE_SHARE_WRITE, nullptr, OPEN_EXISTING, FILE_ATTRIBUTE_NORMAL, nullptr));
        if (!input)
        {
            ui::ShowError(dialog, win32ui::FormatWin32Error(GetLastError()) + L"\n" + settings.input_path);
            return false;
        }
    }
    HCURSOR cursor = SetCursor(LoadCursorW(nullptr, IDC_WAIT));
    bool read = false;
    if (seeded)
    {
        const RegistryNode& node = state->seed;
        const LONG status = regfile::ReadRegistryOperations(node.root, node.subkey, settings.key_path, ViewOf(node), settings.recursive, &operations, &skipped);
        read = status == ERROR_SUCCESS;
        if (!read)
        {
            error = win32ui::FormatWin32Error(static_cast<DWORD>(status)) + L"\n" + settings.key_path;
        }
    }
    else if (registry)
    {
        read = regfile::ReadRegistry(settings.key_path, settings.recursive, &operations, &error, &skipped);
    }
    else
    {
        read = regfile::ReadOperations(settings.input_path, SourceFormat(settings.source), &operations, &error) &&
               (settings.key_path.empty() || regfile::SelectKey(settings.key_path, settings.recursive, &operations, &error));
    }
    const std::wstring text = read ? regfile::RenderOperations(settings.format, operations, settings.admin_check, &skipped) : std::wstring();
    SetCursor(cursor);
    if (!read)
    {
        ui::ShowError(dialog, error);
        return false;
    }
    Destination output;
    DWORD status = ResolveOutput(settings.output_path, &output.path);
    if (status == ERROR_SUCCESS)
    {
        output.file.reset(CreateFileW(output.path.c_str(), FILE_READ_ATTRIBUTES, FILE_SHARE_READ | FILE_SHARE_WRITE | FILE_SHARE_DELETE, nullptr, OPEN_EXISTING, FILE_FLAG_OPEN_REPARSE_POINT, nullptr));
        if (!output.file)
        {
            const DWORD code = GetLastError();
            status = code == ERROR_FILE_NOT_FOUND ? ERROR_SUCCESS : code;
        }
        else if (!GetFileInformationByHandle(output.file.get(), &output.info))
        {
            status = GetLastError();
        }
        else if (!output.info.nFileIndexHigh && !output.info.nFileIndexLow)
        {
            status = ERROR_INVALID_DATA;
        }
    }
    if (status != ERROR_SUCCESS)
    {
        ui::ShowError(dialog, util::TrError(L"The output file couldn't be written.", status) + L"\n" + settings.output_path);
        return false;
    }
    if (output.file && !ui::ConfirmOverwrite(dialog, settings.output_path))
    {
        return false;
    }
    if (!skipped.empty() && !ui::ConfirmConversionSkips(dialog, skipped))
    {
        return false;
    }
    if (!registry && std::filesystem::equivalent(settings.input_path, output.path, file_error))
    {
        ui::ShowError(dialog, util::Tr(L"The output file can't be the input file."));
        return false;
    }
    const std::wstring staged = win32ui::JoinPath(win32ui::ParentDirectory(output.path), win32ui::RandomFileSuffix(L".part"));
    status = regfile::SaveRendered(staged, settings.format, text);
    if (status == ERROR_SUCCESS)
    {
        status = PublishOutput(staged, settings.output_path, output);
        if (status != ERROR_SUCCESS)
        {
            DeleteFileW(staged.c_str());
        }
    }
    if (status != ERROR_SUCCESS)
    {
        ui::ShowError(dialog, util::TrError(L"The output file couldn't be written.", status) + L"\n" + settings.output_path);
        return false;
    }
    if (settings.open_in_editor)
    {
        ui::ReportUnlessCancelled(dialog, win32ui::ShellOpen(GetWindow(dialog, GW_OWNER), settings.output_path.c_str(), L".txt"));
    }
    else
    {
        ui::ShowConversionSucceeded(dialog, settings.output_path);
    }
    return true;
}

void Browse(HWND dialog, State* state, bool input)
{
    std::wstring path = win32ui::DialogItemText(dialog, input ? IDC_CONVERT_INPUT : IDC_CONVERT_OUTPUT);
    const auto output_filter = std::span(regfile::kFormatFilters).subspan(static_cast<size_t>(FormatAt(dialog)), 1);
    const DWORD error = input ? win32ui::ChooseFileToOpen(dialog, {.filters = regfile::kConvertFilter}, &path)
                              : win32::ChooseFileToSave(dialog, output_filter, path, &path);
    if (!ui::ReportUnlessCancelled(dialog, error))
    {
        return;
    }
    regfile::Format format = regfile::Format::kReg;
    const bool known = regfile::FormatFromPath(path, &format);
    SetDlgItemTextW(dialog, input ? IDC_CONVERT_INPUT : IDC_CONVERT_OUTPUT, path.c_str());
    if (!input)
    {
        SendDlgItemMessageW(dialog, IDC_CONVERT_FORMAT, CB_SETCURSEL, known ? static_cast<int>(format) : Selection(dialog, IDC_CONVERT_FORMAT), 0);
        return;
    }
    if (known)
    {
        SendDlgItemMessageW(dialog, IDC_CONVERT_SOURCE, CB_SETCURSEL, static_cast<int>(format) + 1, 0);
    }
    SetDlgItemTextW(dialog, IDC_CONVERT_KEY, L"");
    PopulateKeys(dialog, state);
    if (FormatAt(dialog) != SourceFormat(SourceAt(dialog)))
    {
        SetDlgItemTextW(dialog, IDC_CONVERT_OUTPUT, WithExtension(path, FormatAt(dialog)).c_str());
    }
}

void Fill(HWND dialog, int id, std::initializer_list<const wchar_t*> items, int selected)
{
    win32ui::SetComboItems(GetDlgItem(dialog, id), std::vector<std::wstring>(items.begin(), items.end()));
    win32ui::SetComboIndex(GetDlgItem(dialog, id), selected);
}

INT_PTR CALLBACK DialogProc(HWND dialog, UINT message, WPARAM wparam, LPARAM lparam)
{
    auto* state = reinterpret_cast<State*>(GetWindowLongPtrW(dialog, DWLP_USER));
    if (message == WM_INITDIALOG)
    {
        state = reinterpret_cast<State*>(lparam);
        SetWindowLongPtrW(dialog, DWLP_USER, reinterpret_cast<LONG_PTR>(state));
        const ConvertSettings& settings = *state->settings;
        Fill(dialog, IDC_CONVERT_SOURCE, {util::Tr(L"Local Registry"), util::Tr(L"Reg File"), util::Tr(L"Batch File"), util::Tr(L"PowerShell Script")}, static_cast<int>(settings.source));
        Fill(dialog, IDC_CONVERT_FORMAT, {util::Tr(L"Reg File"), util::Tr(L"Batch File"), util::Tr(L"PowerShell Script")}, static_cast<int>(settings.format));
        SetDlgItemTextW(dialog, IDC_CONVERT_INPUT, settings.input_path.c_str());
        SetDlgItemTextW(dialog, IDC_CONVERT_OUTPUT, settings.output_path.c_str());
        CheckDlgButton(dialog, IDC_CONVERT_RECURSIVE, settings.recursive ? BST_CHECKED : BST_UNCHECKED);
        CheckDlgButton(dialog, IDC_CONVERT_ADMIN, settings.admin_check ? BST_CHECKED : BST_UNCHECKED);
        CheckDlgButton(dialog, IDC_CONVERT_OPEN, settings.open_in_editor ? BST_CHECKED : BST_UNCHECKED);
        SetDlgItemTextW(dialog, IDC_CONVERT_KEY, settings.key_path.c_str());
        PopulateKeys(dialog, state);
        UpdateInputControls(dialog);
        HWND key = GetDlgItem(dialog, IDC_CONVERT_KEY);
        win32ui::AttachAutoComplete(key, [dialog, key](const std::wstring& text) {
            return SourceAt(dialog) == ConvertSource::kRegistry ? appearance::SuggestKeys(text) : win32ui::SuggestComboPaths(key, text);
        });
        win32ui::MatchComboHeights(GetDlgItem(dialog, IDC_CONVERT_INPUT), {GetDlgItem(dialog, IDC_CONVERT_SOURCE), GetDlgItem(dialog, IDC_CONVERT_KEY), GetDlgItem(dialog, IDC_CONVERT_FORMAT)});
        return TRUE;
    }
    if (message == kKeysReady)
    {
        auto result = win32ui::TakePayload<Suggestions>(lparam);
        if (state && wparam == state->generation && result->path == win32ui::DialogItemText(dialog, IDC_CONVERT_INPUT))
        {
            for (const auto& key : result->keys)
            {
                if (SendDlgItemMessageW(dialog, IDC_CONVERT_KEY, CB_ADDSTRING, 0, reinterpret_cast<LPARAM>(key.c_str())) < 0)
                {
                    return TRUE;
                }
            }
            state->suggestion_path = std::move(result->path);
            state->suggestion_source = SourceAt(dialog);
        }
        return TRUE;
    }
    if (message == WM_DESTROY && state)
    {
        state->suggestions.Stop();
        MSG pending = {};
        while (PeekMessageW(&pending, dialog, kKeysReady, kKeysReady, PM_REMOVE))
        {
            win32ui::TakePayload<Suggestions>(pending.lParam).reset();
        }
    }
    if (message != WM_COMMAND || !state)
    {
        return FALSE;
    }
    const int id = LOWORD(wparam);
    const int code = HIWORD(wparam);
    if (code == EN_KILLFOCUS && id == IDC_CONVERT_INPUT)
    {
        PopulateKeys(dialog, state);
    }
    else if (code == CBN_SELCHANGE && id == IDC_CONVERT_SOURCE)
    {
        SetDlgItemTextW(dialog, IDC_CONVERT_KEY, L"");
        UpdateInputControls(dialog);
        PopulateKeys(dialog, state);
    }
    else if (code == CBN_SELCHANGE && id == IDC_CONVERT_FORMAT)
    {
        SetDlgItemTextW(dialog, IDC_CONVERT_OUTPUT, WithExtension(win32ui::DialogItemText(dialog, IDC_CONVERT_OUTPUT), FormatAt(dialog)).c_str());
    }
    else if (code == BN_CLICKED && (id == IDC_CONVERT_INPUT_BROWSE || id == IDC_CONVERT_OUTPUT_BROWSE))
    {
        Browse(dialog, state, id == IDC_CONVERT_INPUT_BROWSE);
    }
    else if (id == IDOK)
    {
        if (Convert(dialog, state))
        {
            win32ui::EndDialogWindow(dialog, IDOK);
        }
    }
    else if (id == IDCANCEL)
    {
        win32ui::EndDialogWindow(dialog, IDCANCEL);
    }
    else
    {
        return FALSE;
    }
    return TRUE;
}

}

void ShowConvertDialog(HWND owner, ConvertSettings* settings, const RegistryNode* seed)
{
    State state;
    state.settings = settings;
    if (seed)
    {
        state.seed = *seed;
    }
    win32ui::RunProcDialog(owner, MAKEINTRESOURCEW(IDD_CONVERT), DialogProc, reinterpret_cast<LPARAM>(&state));
}

void ConvertDialogFields(workspace::DialogFields& fields, ConvertSettings* settings)
{
    fields.Field(L"convert_source", &settings->source, ConvertSource::kPowerShell);
    fields.Field(L"convert_input", &settings->input_path);
    fields.Field(L"convert_key", &settings->key_path);
    fields.Field(L"convert_recursive", &settings->recursive);
    fields.Field(L"convert_format", &settings->format, regfile::Format::kPowerShell);
    fields.Field(L"convert_output", &settings->output_path);
    fields.Field(L"convert_admin_check", &settings->admin_check);
    fields.Field(L"convert_open_in_editor", &settings->open_in_editor);
}

}
