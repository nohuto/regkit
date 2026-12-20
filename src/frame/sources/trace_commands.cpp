// Copyright (C) 2026 nohuto
// SPDX-License-Identifier: AGPL-3.0-or-later

#include "frame/window_impl.h"

#include "frame/sources/source_detail.h"
#include "frame/sources/source_worker.h"
#include "registry/registry_path.h"
#include "trace/trace_data.h"
#include "trace/trace_paths.h"
#include "ui/feedback.h"
#include "win32/translation.h"

#include <win32ui/system/paths.h>
#include <win32ui/system/strings.h>

#include <shared_mutex>

namespace regkit
{
using namespace window_detail;

bool frame::SourceLists::AllowTraceSimulation(const RegistryNode& node, bool show_simulated_keys) const
{
    if (active_traces_.empty())
    {
        return false;
    }
    if (!show_simulated_keys)
    {
        return false;
    }
    if (!node.root_name.empty() && win32ui::EqualsInsensitive(node.root_name, L"REGISTRY"))
    {
        return false;
    }
    return true;
}

std::wstring frame::SourceLists::SourceLookupPath(const RegistryNode& node)
{
    if (node.subkey.find(L'\0') != std::wstring::npos)
    {
        return {};
    }
    const std::wstring current = RegistryStore::OfflineControlSet(node);
    if (current.empty() || !registry_path::HasComponentPrefix(node.subkey, current))
    {
        return registry_path::Build(node);
    }
    RegistryNode lookup = node;
    lookup.subkey = L"CurrentControlSet" + node.subkey.substr(current.size());
    return registry_path::Build(lookup);
}

void frame::SourceLists::CollectTraceChildren(const std::vector<ActiveTrace>& traces, const std::wstring& key_lower, const std::unordered_set<std::wstring>& existing_lower, std::vector<std::wstring>* out)
{
    std::unordered_set<std::wstring> seen;
    for (const auto& trace : traces)
    {
        if (!trace.data)
        {
            continue;
        }
        std::shared_lock<std::shared_mutex> trace_lock(*trace.data->mutex);
        if (!trace.selection || !trace::IncludesKey(*trace.selection, key_lower))
        {
            continue;
        }
        auto it = trace.data->children_by_key.find(key_lower);
        if (it == trace.data->children_by_key.end())
        {
            continue;
        }
        for (const auto& child : it->second)
        {
            if (child.second.empty() || existing_lower.find(child.first) != existing_lower.end() ||
                !trace::IncludesKey(*trace.selection, key_lower + L"\\" + child.first) || !seen.insert(child.first).second)
            {
                continue;
            }
            out->push_back(child.second);
        }
    }
    registry_path::SortNames(out);
}

void MainWindow::Impl::AppendTraceChildren(const RegistryNode& node, const std::unordered_set<std::wstring>& existing_lower, std::vector<std::wstring>* out) const
{
    if (!out)
    {
        return;
    }
    out->clear();
    if (IsRegFileTabSelected())
    {
        return;
    }
    if (!sources_.AllowTraceSimulation(node, settings_.show_simulated_keys))
    {
        return;
    }
    const std::wstring key_lower = trace::LookupPathLower(frame::SourceLists::SourceLookupPath(node), true);
    if (key_lower.empty())
    {
        return;
    }
    frame::SourceLists::CollectTraceChildren(sources_.traces(), key_lower, existing_lower, out);
}

std::wstring frame::SourceLists::ResolveBundledTracePath(std::wstring_view label)
{
    std::wstring file = win32ui::TrimWhitespace(label);
    if (file.empty())
    {
        return L"";
    }
    if (!win32ui::EndsWithInsensitive(file, L".txt"))
    {
        file.append(L".txt");
    }

    std::wstring module_dir = win32ui::ModuleDirectory();
    if (module_dir.empty())
    {
        return L"";
    }
    std::wstring assets = win32ui::JoinPath(module_dir, L"assets");
    return win32ui::JoinPath(win32ui::JoinPath(assets, L"records"), file);
}

frame::SourceLists::Refresh frame::SourceLists::LoadBundledTrace(HWND hwnd, const std::wstring& label)
{
    std::wstring path = ResolveBundledTracePath(label);
    if (path.empty())
    {
        return Refresh::kNone;
    }
    return AddTraceFromFile(hwnd, label, path);
}

std::wstring frame::SourceLists::ResolveBundledDefaultPath(const std::wstring& label, const std::vector<BundledDefault>& catalog)
{
    std::wstring file = win32ui::TrimWhitespace(label);
    if (file.empty() || file.find_first_of(L"\\/:") != std::wstring::npos)
    {
        return L"";
    }
    if (!win32ui::HasFileExtension(file, L".reg"))
    {
        file.append(L".reg");
    }

    std::wstring module_dir = win32ui::ModuleDirectory();
    if (module_dir.empty())
    {
        return L"";
    }
    std::wstring assets = win32ui::JoinPath(module_dir, L"assets");
    std::wstring defaults = win32ui::JoinPath(assets, L"defaults");
    std::wstring direct = win32ui::JoinPath(defaults, file);
    if (win32ui::IsFile(direct.c_str()))
    {
        return direct;
    }
    std::wstring requested = win32ui::FileBaseName(file);
    for (const auto& entry : catalog)
    {
        if (win32ui::EqualsInsensitive(entry.label, win32ui::FileBaseName(label)) ||
            win32ui::EqualsInsensitive(win32ui::FileBaseName(entry.path), requested))
        {
            return entry.path;
        }
    }
    std::wstring found;
    win32ui::ForEachFile(win32ui::JoinPath(defaults, L"*").c_str(), [&](const WIN32_FIND_DATAW& data) {
        if (data.dwFileAttributes & FILE_ATTRIBUTE_DIRECTORY)
        {
            std::wstring candidate = win32ui::JoinPath(win32ui::JoinPath(defaults, data.cFileName), file);
            if (win32ui::IsFile(candidate.c_str()))
            {
                found = std::move(candidate);
                return false;
            }
        }
        return true;
    });
    return found.empty() ? direct : found;
}

frame::SourceLists::Refresh frame::SourceLists::AddTraceFromFile(HWND hwnd, const std::wstring& label, const std::wstring& path)
{
    std::wstring source = win32ui::TrimWhitespace(path);
    if (source.empty())
    {
        return Refresh::kNone;
    }
    std::wstring use_label = label;
    if (!win32ui::IsFile(source.c_str()))
    {
        std::wstring candidate_label = use_label.empty() ? source : use_label;
        std::wstring bundled = ResolveBundledTracePath(candidate_label);
        if (!bundled.empty() && win32ui::IsFile(bundled.c_str()))
        {
            source = bundled;
            if (use_label.empty())
            {
                use_label = candidate_label;
            }
        }
        else
        {
            ui::ShowError(hwnd, util::Tr(L"Trace file not found."));
            return Refresh::kNone;
        }
    }
    if (use_label.empty())
    {
        use_label = win32ui::FileBaseName(source);
    }
    if (use_label.empty())
    {
        use_label = L"Trace";
    }
    source = win32ui::FullPath(source.c_str());
    for (const auto& trace : active_traces_)
    {
        if (win32ui::EqualsInsensitive(trace.source_path, source))
        {
            return Refresh::kAlreadyActive;
        }
    }
    std::wstring source_lower = win32ui::ToLower(source);
    if (trace_parse_sessions_.find(source_lower) != trace_parse_sessions_.end())
    {
        return Refresh::kAlreadyActive;
    }

    auto session = std::make_unique<TraceParseSession>();
    session->label = use_label;
    session->source_path = source;
    session->source_lower = source_lower;
    session->data = std::make_shared<trace::Data>();
    const wchar_t* title = util::Tr(L"Trace entries");
    if (!RegisterSource(hwnd, use_label, title, std::move(session), trace_parse_sessions_, active_traces_, [hwnd](TraceParseSession* pending) { return StartTraceParseThread(hwnd, pending); }))
    {
        return Refresh::kNone;
    }
    SaveActiveTraces(hwnd);
    SaveTraceSettings(hwnd);
    return Refresh::kTreeValuesAndSettings;
}

bool MainWindow::Impl::LoadTraceFromPrompt()
{
    std::wstring path;
    static constexpr COMDLG_FILTERSPEC kTraceFilter[] = {{util::TrNoop(L"Trace Files (*.txt)"), L"*.txt"}, {util::TrNoop(L"All Files (*.*)"), L"*.*"}};
    if (!ui::PromptOpenFile(hwnd_, kTraceFilter, &path))
    {
        return false;
    }
    std::wstring label = win32ui::FileBaseName(path);
    if (label.empty())
    {
        label = L"Custom";
    }
    if (!FinishSourceChange(sources_.AddTraceFromFile(hwnd_, label, path)))
    {
        return false;
    }
    recent_trace_paths_.Add(win32ui::TrimWhitespace(path));
    SaveSettings();
    return true;
}

frame::SourceLists::Refresh frame::SourceLists::ClearTrace(HWND hwnd)
{
    trace_load_session_.Cancel();
    traces_unread_ = false;
    trace_settings_unread_ = false;
    pending_traces_.clear();
    pending_trace_settings_.clear();
    StopSessions(trace_parse_sessions_);
    active_traces_.clear();
    SaveActiveTraces(hwnd);
    SaveTraceSettings(hwnd);
    return Refresh::kTreeValuesAndSettings;
}

bool MainWindow::Impl::FinishSourceChange(frame::SourceLists::Refresh refresh)
{
    using Refresh = frame::SourceLists::Refresh;
    if (refresh == Refresh::kNone)
    {
        return false;
    }
    if (refresh == Refresh::kAlreadyActive)
    {
        return true;
    }
    if (refresh == Refresh::kTreeAndValues || refresh == Refresh::kTreeValuesAndSettings)
    {
        RegistryStore::NoteKeyChange();
        RefreshWholeTree();
    }
    UpdateValueListForNode(browse_.current_node());
    if (refresh == Refresh::kValuesAndSettings || refresh == Refresh::kTreeValuesAndSettings)
    {
        SaveSettings();
    }
    return true;
}

} // namespace regkit
