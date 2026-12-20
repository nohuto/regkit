// Copyright (C) 2026 nohuto
// SPDX-License-Identifier: AGPL-3.0-or-later

#include "frame/window_impl.h"

#include "dialogs/export_dialog.h"
#include "frame/sources/source_worker.h"
#include "frame/window/message_ids.h"
#include "regfile/reg_file.h"
#include "regfile/script_convert.h"
#include "registry/hive_files.h"
#include "registry/virtual_registry.h"
#include "ui/feedback.h"
#include "win32/translation.h"

#include <win32ui/system/error_text.h>
#include <win32ui/system/file_io.h>
#include <win32ui/system/paths.h>
#include <win32ui/system/shell_open.h>
#include <win32ui/system/strings.h>
#include <win32ui/system/worker.h>

#include <algorithm>
#include <cstdint>
#include <memory>
#include <new>
#include <optional>
#include <shared_mutex>
#include <string>
#include <utility>
#include <vector>

namespace regkit
{
using namespace window_detail;

namespace
{

struct RegFileParsePayload : win32ui::PostedPayload
{
    uint64_t generation = 0;
    std::wstring source_lower;
    std::vector<std::shared_ptr<VirtualRegistryData>> roots;
    std::wstring error;
};

} // namespace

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
        ui::ShowError(hwnd_, util::TrDetail(L"RegKit couldn't save this file.", entry.reg_file_path + L"\n" + win32ui::FormatWin32Error(error)));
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
    HistoryEntry history;
    history.action = L"Save .reg file " + win32ui::FileName(entry.reg_file_path);
    history.new_data = entry.reg_file_path;
    if (entry.tree && entry.tree->current_node())
    {
        history.SetKey(*entry.tree->current_node());
    }
    const auto source = TabSource(entry);
    AppendHistoryEntry(std::move(history), &source);
    return true;
}

bool MainWindow::Impl::ExportRegFileTab(int tab_index, std::wstring* path, win32::OpenAfter* open_after)
{
    if (!IsTabKind(tab_index, TabEntry::Kind::kRegFile))
    {
        return false;
    }
    const auto& entry = tabs_[static_cast<size_t>(tab_index)];
    if (path->empty() || entry.reg_file_loading || !entry.reg_file_loaded || !entry.session)
    {
        ui::ShowError(hwnd_, util::Tr(L"The registry file couldn't be exported."));
        return false;
    }
    std::wstring content = BuildRegFileContent(entry);
    regfile::Format format = regfile::Format::kReg;
    if (!regfile::FormatFromPath(*path, &format))
    {
        *path = win32ui::EnsureFileExtension(*path, L".reg");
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
    DWORD status;
    const bool saved = editors::PublishExport(hwnd_, {.path = *path, .format = format}, nullptr, content, &status);
    if (status == ERROR_SUCCESS)
    {
        return saved;
    }
    if (format == regfile::Format::kReg)
    {
        ui::ShowError(hwnd_, util::TrDetail(L"RegKit couldn't save this file.", *path + L"\n" + win32ui::FormatWin32Error(status)));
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
        if (key.create || !key.values.empty())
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
                if (!key.values.contains(win32ui::ToLower(name)))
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
            return win32ui::CompareInsensitive(left->name, right->name) < 0;
        });
        for (const auto* child : children)
        {
            append_key(*child, full_path + L"\\" + child->name);
        }
    };

    if (entry.session)
    {
        for (const auto& data : entry.session->reg_file_data)
        {
            std::shared_lock lock(data->mutex);
            append_key(*data->root, data->root->name);
        }
    }
    return std::move(writer).Finish();
}

void MainWindow::Impl::ReleaseRegFileRoots(TabEntry* entry)
{
    if (!entry)
    {
        return;
    }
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
        ReportFileError(L"", L"", util::Tr(L"Failed to read registry file."));
        UpdateStatus();
    }
}

std::optional<LRESULT> MainWindow::Impl::HandleRegFileWorkerMessage(UINT message, WPARAM, LPARAM lparam)
{
    if (message != frame::message_id::kRegFileLoadReady)
    {
        return std::nullopt;
    }
    auto owned = win32ui::TakePayload<RegFileParsePayload>(lparam);
    if (!owned)
    {
        return 0;
    }
    auto session_it = reg_file_parse_sessions_.find(owned->source_lower);
    if (session_it == reg_file_parse_sessions_.end())
    {
        return 0;
    }
    if (!session_it->second || !session_it->second->work.IsCurrent(owned->generation))
    {
        return 0;
    }
    auto session = std::move(session_it->second);
    session->work.Join();
    reg_file_parse_sessions_.erase(session_it);

    const auto tab = std::ranges::find_if(tabs_, [&](const TabEntry& entry) {
        return entry.kind == TabEntry::Kind::kRegFile && entry.reg_file_session_key == owned->source_lower;
    });
    if (tab == tabs_.end())
    {
        return 0;
    }
    const int tab_index = static_cast<int>(tab - tabs_.begin());
    TabEntry& entry = *tab;
    entry.reg_file_loading = false;
    if (!owned->error.empty())
    {
        ui::ShowError(hwnd_, owned->error);
        UpdateStatus();
        return 0;
    }
    if (entry.reg_file_dirty || (replace_result_pending_ && replace_target_.lock() == entry.session))
    {
        UpdateStatus();
        return 0;
    }

    ReleaseRegFileRoots(&entry);
    entry.session = std::make_shared<RegistrySession>();
    auto& roots = entry.session->roots;
    roots.reserve(owned->roots.size());
    entry.session->reg_file_data.reserve(owned->roots.size());
    for (auto& parsed : owned->roots)
    {
        if (const HKEY root = RegistryStore::RegisterVirtualRoot(parsed))
        {
            const auto& name = parsed->root->name;
            roots.push_back({root, name, name});
            entry.session->reg_file_data.push_back(std::move(parsed));
        }
    }
    if (!session->selected_path.empty() && !roots.empty())
    {
        entry.selected_path = std::move(session->selected_path);
        entry.selected_values = std::move(session->selected_values);
        entry.value_top_index = 0;
    }
    entry.reg_file_dirty = false;
    entry.reg_file_loaded = true;
    if (tab_ && TabCtrl_GetCurSel(tab_) == tab_index)
    {
        SyncRegFileTabSelection();
        ApplyViewVisibility();
        UpdateStatus();
    }
    return 0;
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
    return IsHiveFile(path) ? LoadOfflineRegistryFromPath(path, true) : OpenRegFileTab(win32ui::FullPath(path.c_str()));
}

const std::wstring& MainWindow::Impl::RegFileSessionKey(TabEntry& entry)
{
    if (entry.reg_file_session_key.empty())
    {
        entry.reg_file_session_key = win32ui::ToLower(entry.reg_file_path) + L"|" + std::to_wstring(++reg_file_session_serial_);
    }
    return entry.reg_file_session_key;
}

bool MainWindow::Impl::OpenRegFileTab(const std::wstring& path, bool force_new_tab, std::wstring* opened_key)
{
    if (!tab_ || path.empty())
    {
        return false;
    }
    if (!win32ui::IsFile(path.c_str()))
    {
        ui::ShowError(hwnd_, util::Tr(L"Registry file not found."));
        return false;
    }
    std::wstring label = win32ui::FileName(path);
    if (label.empty())
    {
        label = util::Tr(L"Registry File");
    }
    auto tab = tabs_.end();
    if (!force_new_tab)
    {
        tab = std::ranges::find_if(tabs_, [&](const TabEntry& entry) {
            return entry.kind == TabEntry::Kind::kRegFile && win32ui::EqualsInsensitive(entry.reg_file_path, path);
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
    const std::wstring session_key = RegFileSessionKey(entry);
    if (!insert)
    {
        TabCtrl_SetItem(tab_, index, &item);
    }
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
    AppendHistoryEntry(L"Open .reg file " + win32ui::FileName(path), L"", path);
    if (opened_key)
    {
        *opened_key = session_key;
    }
    return true;
}

} // namespace regkit
