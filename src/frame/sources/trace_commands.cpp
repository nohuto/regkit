// Copyright (C) 2026 nohuto
// SPDX-License-Identifier: AGPL-3.0-or-later

#include "frame/window_detail.h"
#include "frame/window_impl.h"
#include "trace/trace_paths.h"
#include "win32/text_transform.h"
#include "win32/translation.h"

namespace regkit
{
using namespace window_detail;

void MainWindow::Impl::StartTraceDialogLoad(HWND hwnd, void* context)
{
    auto* ctx = reinterpret_cast<TraceDialogStartContext*>(context);
    if (!ctx || !ctx->window || !ctx->session)
    {
        return;
    }
    ctx->session->dialog = hwnd;
    ctx->window->StartTraceParseThread(ctx->session);
}

void MainWindow::Impl::StartDefaultDialogLoad(HWND hwnd, void* context)
{
    auto* ctx = reinterpret_cast<DefaultDialogStartContext*>(context);
    if (!ctx || !ctx->window || !ctx->session)
    {
        return;
    }
    ctx->session->dialog = hwnd;
    ctx->window->StartDefaultParseThread(ctx->session);
}

bool MainWindow::Impl::AllowTraceSimulation(const RegistryNode& node) const
{
    if (active_traces_.empty())
    {
        return false;
    }
    if (!settings_.show_simulated_keys)
    {
        return false;
    }
    if (!node.root_name.empty() && EqualsInsensitive(node.root_name, L"REGISTRY"))
    {
        return false;
    }
    return true;
}

std::wstring MainWindow::Impl::SourceLookupPath(const RegistryNode& node)
{
    const std::wstring current = RegistryStore::OfflineControlSet(node);
    if (current.empty() || !registry_path::HasComponentPrefix(node.subkey, current))
    {
        return registry_path::Build(node);
    }
    RegistryNode lookup = node;
    lookup.subkey = L"CurrentControlSet" + node.subkey.substr(current.size());
    return registry_path::Build(lookup);
}

std::wstring MainWindow::Impl::TracePathLowerForNode(const RegistryNode& node)
{
    std::wstring path = SourceLookupPath(node);
    std::wstring trace_path = trace::NormalizeKeyPath(path);
    if (trace_path.empty())
    {
        trace_path = path;
    }
    return ToLower(trace_path);
}

void MainWindow::Impl::CollectTraceChildren(const std::vector<ActiveTrace>& traces, const std::wstring& key_lower, const std::unordered_set<std::wstring>& existing_lower, std::vector<std::wstring>* out)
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
    std::sort(out->begin(), out->end(), [](const std::wstring& left, const std::wstring& right) {
        return util::CompareInsensitive(left, right) < 0;
    });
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
    if (!AllowTraceSimulation(node))
    {
        return;
    }
    std::wstring key_lower = TracePathLowerForNode(node);
    if (key_lower.empty())
    {
        return;
    }
    CollectTraceChildren(active_traces_, key_lower, existing_lower, out);
}

std::wstring MainWindow::Impl::ResolveBundledTracePath(const std::wstring& label) const
{
    std::wstring file = TrimWhitespace(label);
    if (file.empty())
    {
        return L"";
    }
    if (!util::EndsWithInsensitive(file, L".txt"))
    {
        file.append(L".txt");
    }

    std::wstring module_dir = util::ModuleDirectory();
    if (module_dir.empty())
    {
        return L"";
    }
    std::wstring assets = util::JoinPath(module_dir, L"assets");
    return util::JoinPath(util::JoinPath(assets, L"records"), file);
}

bool MainWindow::Impl::LoadBundledTrace(const std::wstring& label, const trace::Selection* selection_override)
{
    std::wstring path = ResolveBundledTracePath(label);
    if (path.empty())
    {
        return false;
    }
    return LoadTraceFromFile(label, path, selection_override);
}

std::wstring MainWindow::Impl::ResolveBundledDefaultPath(const std::wstring& label) const
{
    std::wstring file = TrimWhitespace(label);
    if (file.empty())
    {
        return L"";
    }
    if (!util::HasFileExtension(file, L".reg"))
    {
        file.append(L".reg");
    }

    std::wstring module_dir = util::ModuleDirectory();
    if (module_dir.empty())
    {
        return L"";
    }
    std::wstring assets = util::JoinPath(module_dir, L"assets");
    std::wstring defaults = util::JoinPath(assets, L"defaults");
    std::wstring direct = util::JoinPath(defaults, file);
    if (util::IsFile(direct.c_str()))
    {
        return direct;
    }
    std::wstring requested = util::FileBaseName(file);
    for (const auto& entry : bundled_defaults_)
    {
        if (EqualsInsensitive(entry.label, util::FileBaseName(label)) ||
            EqualsInsensitive(util::FileBaseName(entry.path), requested))
        {
            return entry.path;
        }
    }
    std::wstring found;
    util::ForEachFile(util::JoinPath(defaults, L"*").c_str(), [&](const WIN32_FIND_DATAW& data) {
        if (data.dwFileAttributes & FILE_ATTRIBUTE_DIRECTORY)
        {
            std::wstring candidate = util::JoinPath(util::JoinPath(defaults, data.cFileName), file);
            if (util::IsFile(candidate.c_str()))
            {
                found = std::move(candidate);
                return false;
            }
        }
        return true;
    });
    return found.empty() ? direct : found;
}

bool MainWindow::Impl::AddTraceFromFile(const std::wstring& label, const std::wstring& path, const trace::Selection* selection_override, bool prompt_for_selection, bool update_ui)
{
    std::wstring source = TrimWhitespace(path);
    if (source.empty())
    {
        return false;
    }
    std::wstring use_label = label;
    if (!util::IsFile(source.c_str()))
    {
        std::wstring candidate_label = use_label.empty() ? source : use_label;
        std::wstring bundled = ResolveBundledTracePath(candidate_label);
        if (!bundled.empty() && util::IsFile(bundled.c_str()))
        {
            source = bundled;
            if (use_label.empty())
            {
                use_label = candidate_label;
            }
        }
        else
        {
            if (update_ui)
            {
                ui::ShowError(hwnd_, util::Tr(L"Trace file not found."));
            }
            return false;
        }
    }
    if (use_label.empty())
    {
        use_label = util::FileBaseName(source);
    }
    if (use_label.empty())
    {
        use_label = L"Trace";
    }
    for (const auto& trace : active_traces_)
    {
        if (EqualsInsensitive(trace.source_path, source))
        {
            return true;
        }
    }
    std::wstring source_lower = ToLower(source);
    if (trace_parse_sessions_.find(source_lower) != trace_parse_sessions_.end())
    {
        return true;
    }

    trace::Selection selection = {};
    selection.select_all = true;
    selection.recursive = true;
    if (selection_override)
    {
        selection = *selection_override;
    }
    else if (!prompt_for_selection)
    {
        auto it = trace_selection_cache_.find(source_lower);
        if (it != trace_selection_cache_.end())
        {
            selection = it->second;
        }
    }

    auto session = std::make_unique<TraceParseSession>();
    session->label = use_label;
    session->source_path = source;
    session->source_lower = source_lower;
    session->data = std::make_shared<trace::Data>();
    session->data->label = use_label;
    session->data->source_path = source;
    session->selection = selection;

    TraceParseSession* session_ptr = session.get();
    const auto data = session->data;
    trace_parse_sessions_.emplace(source_lower, std::move(session));

    if (prompt_for_selection)
    {
        trace::Selection dialog_selection = selection;
        TraceDialogOptions options;
        options.title = util::Tr(L"Trace entries") + (use_label.empty() ? std::wstring() : L" - " + use_label);
        options.show_values = true;
        TraceDialogStartContext context;
        context.window = this;
        context.session = session_ptr;
        const bool accepted = ShowTraceDialog(hwnd_, options, &dialog_selection, StartTraceDialogLoad, &context);
        const auto current = trace_parse_sessions_.find(source_lower);
        if (current == trace_parse_sessions_.end() || current->second->data != data)
        {
            return false;
        }
        session_ptr = current->second.get();
        if (!accepted)
        {
            session_ptr->work.CancelAndJoin();
            trace_parse_sessions_.erase(source_lower);
            return false;
        }
        session_ptr->dialog = nullptr;
        session_ptr->selection = std::move(dialog_selection);
    }
    else
    {
        StartTraceParseThread(session_ptr);
        const auto current = trace_parse_sessions_.find(source_lower);
        if (current == trace_parse_sessions_.end() || current->second->data != data)
        {
            return false;
        }
    }

    session_ptr->added_to_active = true;
    active_traces_.push_back(
        {use_label, source, session_ptr->data, std::make_shared<trace::Selection>(session_ptr->selection)}
    );
    trace_selection_cache_[source_lower] = session_ptr->selection;
    if (session_ptr->parsing_done)
    {
        session_ptr->work.Join();
        trace_parse_sessions_.erase(source_lower);
    }

    if (update_ui)
    {
        SaveActiveTraces();
        SaveTraceSettings();
        RefreshTreeSelection();
        UpdateValueListForNode(browse_.current_node());
        SaveSettings();
    }
    return true;
}

bool MainWindow::Impl::LoadTraceFromFile(const std::wstring& label, const std::wstring& path, const trace::Selection* selection_override)
{
    return AddTraceFromFile(label, path, selection_override, true, true);
}

bool MainWindow::Impl::LoadTraceFromPrompt()
{
    std::wstring path;
    static constexpr COMDLG_FILTERSPEC kTraceFilter[] = {{util::TrNoop(L"Trace Files (*.txt)"), L"*.txt"}, {util::TrNoop(L"All Files (*.*)"), L"*.*"}};
    if (!ui::PromptOpenFile(hwnd_, kTraceFilter, &path))
    {
        return false;
    }
    std::wstring label = util::FileBaseName(path);
    if (label.empty())
    {
        label = L"Custom";
    }
    if (!LoadTraceFromFile(label, path))
    {
        return false;
    }
    AddRecentTracePath(path);
    SaveSettings();
    return true;
}

void MainWindow::Impl::ClearTrace()
{
    trace_load_session_.Cancel();
    StopTraceParseSessions();
    active_traces_.clear();
    trace_selection_cache_.clear();
    SaveActiveTraces();
    SaveTraceSettings();
    RefreshTreeSelection();
    UpdateValueListForNode(browse_.current_node());
    SaveSettings();
}

}
