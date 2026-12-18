// Copyright (C) 2026 nohuto
// SPDX-License-Identifier: AGPL-3.0-or-later

#include "frame/window_impl.h"

#include "frame/sources/source_worker.h"
#include "frame/window_detail.h"
#include "regfile/script_convert.h"
#include "registry/hive_files.h"
#include "ui/feedback.h"
#include "win32/shell_paths.h"
#include "win32/text_transform.h"
#include "win32/translation.h"

#include <win32ui/system/file_io.h>
#include <win32ui/system/paths.h>
#include <win32ui/system/shell_open.h>

#include <algorithm>
#include <new>

namespace regkit
{
using namespace window_detail;

bool MainWindow::Impl::SaveRegFileTab(int tab_index)
{
    if (!IsTabKind(tab_index, TabEntry::Kind::kRegFile))
    {
        return false;
    }
    TabEntry& entry = tabs_[static_cast<size_t>(tab_index)];
    if (entry.reg_file_path.empty())
    {
        return false;
    }
    const std::wstring content = BuildRegFileContent(entry);
    const DWORD error = win32ui::WriteTextFileAtomic(entry.reg_file_path.c_str(), content, win32ui::TextEncoding::kUtf16);
    if (error != ERROR_SUCCESS)
    {
        ui::ReportSaveFailure(hwnd_, entry.reg_file_path, error);
        return false;
    }
    // a pending reload may contain stale bytes
    if (auto pending = reg_file_parse_sessions_.find(entry.reg_file_session_key); pending != reg_file_parse_sessions_.end())
    {
        pending->second->work.CancelAndJoin();
        reg_file_parse_sessions_.erase(pending);
        entry.reg_file_loading = false;
    }
    entry.reg_file_dirty = false;
    AppendHistoryEntry(L"Save .reg file " + util::FileName(entry.reg_file_path), L"", entry.reg_file_path);
    return true;
}

bool MainWindow::Impl::ExportRegFileTab(int tab_index, std::wstring* path, win32::OpenAfter* open_after)
{
    if (!IsTabKind(tab_index, TabEntry::Kind::kRegFile))
    {
        return false;
    }
    if (path->empty())
    {
        return false;
    }
    std::wstring content = BuildRegFileContent(tabs_[static_cast<size_t>(tab_index)]);
    regfile::Format format = regfile::Format::kReg;
    if (!regfile::FormatFromPath(*path, &format))
    {
        *path = util::EnsureFileExtension(*path, L".reg");
    }
    if (format != regfile::Format::kReg)
    {
        if (*open_after == win32::OpenAfter::kRegKit)
        {
            *open_after = win32::OpenAfter::kEditor;
        }
        std::vector<regfile::Operation> operations;
        std::vector<std::wstring> skipped;
        std::wstring error;
        if (!regfile::ParseText(content, regfile::Format::kReg, &operations, &error))
        {
            ui::ShowError(hwnd_, error);
            return false;
        }
        content = regfile::RenderOperations(format, operations, true, &skipped);
        if (!skipped.empty() && !ui::ConfirmConversionSkips(hwnd_, skipped, util::Tr(L"Export")))
        {
            return false;
        }
    }
    const std::wstring target = win32ui::ExtendedPath(path->c_str());
    const std::wstring staged = win32ui::JoinPath(win32ui::ParentDirectory(target), win32ui::RandomFileSuffix(L".part"));
    DWORD status = regfile::SaveRendered(staged, format, content);
    if (status == ERROR_SUCCESS)
    {
        if (MoveFileExW(staged.c_str(), target.c_str(), MOVEFILE_WRITE_THROUGH))
        {
            return true;
        }
        status = GetLastError();
        if (status == ERROR_ALREADY_EXISTS || status == ERROR_FILE_EXISTS)
        {
            if (!ui::ConfirmOverwrite(hwnd_, *path))
            {
                DeleteFileW(staged.c_str());
                return false;
            }
            if (MoveFileExW(staged.c_str(), target.c_str(), MOVEFILE_REPLACE_EXISTING | MOVEFILE_WRITE_THROUGH))
            {
                return true;
            }
            status = GetLastError();
        }
        DeleteFileW(staged.c_str());
    }
    if (format == regfile::Format::kReg)
    {
        ui::ReportSaveFailure(hwnd_, *path, status);
    }
    else
    {
        ui::ShowError(hwnd_, util::TrError(L"Failed to write the exported registry file.", status) + L"\n" + *path);
    }
    return false;
}

std::wstring MainWindow::Impl::BuildRegFileContent(const TabEntry& entry)
{
    regfile::Writer writer;
    std::function<void(const VirtualRegistryKey&, const std::wstring&)> append_key;
    append_key = [&](const VirtualRegistryKey& key, const std::wstring& full_path) {
        if (key.removed)
        {
            writer.AppendRemovedKey(full_path);
        }
        if (!key.removed || key.recreated || !key.values.empty())
        {
            std::vector<const RegistryValue*> values;
            values.reserve(key.values.size());
            for (const auto& source : key.values)
            {
                values.push_back(&source.second);
            }
            writer.AppendKey(full_path);
            std::sort(values.begin(), values.end(), [](const RegistryValue* left, const RegistryValue* right) {
                return left->name.empty() != right->name.empty() ? left->name.empty()
                                                                 : win32ui::CompareInsensitive(left->name, right->name) < 0;
            });
            for (const RegistryValue* value : values)
            {
                writer.AppendValue(*value);
            }
            for (const std::wstring& name : key.removed_values)
            {
                if (!key.values.contains(ToLower(name)))
                {
                    writer.AppendRemovedValue(name);
                }
            }
        }
        std::vector<const VirtualRegistryKey*> children;
        children.reserve(key.children.size());
        for (const auto& child : key.children)
        {
            if (child.second)
            {
                children.push_back(child.second.get());
            }
        }
        std::sort(children.begin(), children.end(), [](const VirtualRegistryKey* left, const VirtualRegistryKey* right) {
            return util::CompareInsensitive(left->name, right->name) < 0;
        });
        for (const auto* child : children)
        {
            append_key(*child, full_path + L"\\" + child->name);
        }
    };

    for (const auto& root : entry.reg_file_roots)
    {
        if (!root.data || !root.data->root)
        {
            continue;
        }
        append_key(*root.data->root, root.data->root->name);
    }
    return std::move(writer).Finish();
}

void MainWindow::Impl::ReleaseRegFileRoots(TabEntry* entry)
{
    if (!entry)
    {
        return;
    }
    for (auto& root : entry->reg_file_roots)
    {
        if (root.root)
        {
            RegistryStore::UnregisterVirtualRoot(root.root);
            root.root = nullptr;
        }
        root.data.reset();
    }
    entry->reg_file_roots.clear();
    // clear undo and hidden tree references, released roots would reach the live registry
    entry->session.reset();
    if (entry->tree && entry->tree != &browse_.tree())
    {
        entry->tree->Clear();
    }
}

void MainWindow::Impl::StartRegFileParse(const std::wstring& path, const std::wstring& session_key)
{
    if (path.empty() || session_key.empty() || reg_file_parse_sessions_.contains(session_key))
    {
        return;
    }
    try
    {
        auto payload = std::make_unique<RegFileParsePayload>();
        payload->source_lower = session_key;
        payload->error = util::Tr(L"Failed to read registry file.");
        auto task = [file = path, payload = std::move(payload)](const std::atomic_bool& cancel, auto publish) mutable {
            try
            {
                std::wstring error;
                if (regfile::LoadVirtualRoots(file, &payload->roots, &error, &cancel))
                {
                    payload->error.clear();
                }
                else if (!error.empty())
                {
                    payload->error = std::move(error);
                }
            }
            catch (...)
            {
            }
            publish(payload);
        };
        auto session = std::make_unique<RegFileParseSession>();
        auto& work = session->work;
        reg_file_parse_sessions_.emplace(session_key, std::move(session));
        if (StartSourceWorker(work, L"RegFileParseThread", hwnd_, frame::message_id::kRegFileLoadReady, std::move(task)))
        {
            return;
        }
    }
    catch (const std::bad_alloc&)
    {
    }
    reg_file_parse_sessions_.erase(session_key);
    const auto tab = std::ranges::find(tabs_, session_key, &TabEntry::reg_file_session_key);
    if (tab != tabs_.end())
    {
        tab->reg_file_loading = false;
        ui::ShowError(hwnd_, util::Tr(L"Failed to read registry file."));
        UpdateStatus();
    }
}

void MainWindow::Impl::OpenSavedFile(const std::wstring& path, win32::OpenAfter open_after)
{
    if (open_after == win32::OpenAfter::kRegKit)
    {
        OpenRegFileTab(path, true);
    }
    else if (open_after == win32::OpenAfter::kEditor)
    {
        ui::ReportUnlessCancelled(hwnd_, win32ui::ShellOpen(hwnd_, path.c_str(), L".txt"));
    }
}

bool MainWindow::Impl::OpenFile(const std::wstring& path)
{
    return IsHiveFile(path) ? LoadOfflineRegistryFromPath(path, true) : OpenRegFileTab(path);
}

bool MainWindow::Impl::OpenRegFileTab(const std::wstring& path, bool force_new_tab)
{
    if (!tab_ || path.empty())
    {
        return false;
    }
    if (!util::IsFile(path.c_str()))
    {
        ui::ShowError(hwnd_, util::Tr(L"Registry file not found."));
        return false;
    }
    std::wstring label = util::FileName(path);
    if (label.empty())
    {
        label = util::Tr(L"Registry File");
    }
    auto tab = tabs_.end();
    if (!force_new_tab)
    {
        tab = std::ranges::find_if(tabs_, [&](const TabEntry& entry) {
            return entry.kind == TabEntry::Kind::kRegFile && EqualsInsensitive(entry.reg_file_path, path);
        });
    }
    TCITEMW item = {};
    item.mask = TCIF_TEXT;
    item.pszText = label.data();
    const bool insert = tab == tabs_.end();
    const int index = insert ? TabCtrl_GetItemCount(tab_) : static_cast<int>(tab - tabs_.begin());
    if (insert && TabCtrl_InsertItem(tab_, index, &item) < 0)
    {
        ui::ShowError(hwnd_, util::Tr(L"The tab couldn't be opened."));
        return false;
    }
    TabEntry& entry = insert ? tabs_.emplace_back() : *tab;
    entry.kind = TabEntry::Kind::kRegFile;
    entry.reg_file_path = path;
    entry.reg_file_label = label;
    if (entry.reg_file_session_key.empty())
    {
        entry.reg_file_session_key = ToLower(path) + L"|" + std::to_wstring(++reg_file_session_serial_);
    }
    if (!insert)
    {
        TabCtrl_SetItem(tab_, index, &item);
    }
    const std::wstring session_key = entry.reg_file_session_key;
    if (insert)
    {
        UpdateTabWidth();
    }
    SelectTabIndex(index);
    if (!SyncRegFileTabSelection(true))
    {
        if (insert)
        {
            tabs_.pop_back();
            TabCtrl_DeleteItem(tab_, index);
            UpdateTabWidth();
        }
        ui::ShowError(hwnd_, util::Tr(L"The tab couldn't be opened."));
        return false;
    }
    ApplyViewVisibility();
    UpdateStatus();
    StartRegFileParse(path, session_key);
    AppendHistoryEntry(L"Open .reg file " + util::FileName(path), L"", path);
    return true;
}

}
