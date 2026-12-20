// Copyright (C) 2026 nohuto
// SPDX-License-Identifier: AGPL-3.0-or-later

#include "frame/window_impl.h"

#include "defaults/default_data.h"
#include "defaults/default_loader.h"
#include "frame/commands/command_detail.h"
#include "frame/detail/control_detail.h"
#include "frame/detail/draw_detail.h"
#include "frame/window/message_ids.h"
#include "registry/registry_path.h"
#include "registry/value_format.h"
#include "search/result_file.h"
#include "trace/trace_data.h"
#include "win32/shell_paths.h"
#include "win32/translation.h"
#include "workspace/state_file.h"

#include <win32ui/list_view/sort.h>
#include <win32ui/system/date_time.h>
#include <win32ui/system/paths.h>
#include <win32ui/system/strings.h>
#include <win32ui/system/worker.h>

#include <commctrl.h>

#include <algorithm>
#include <cstdint>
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

struct ValuePreviewItem
{
    int index = 0;
    std::wstring name;
    DWORD type = 0;
    DWORD size = 0;
    std::wstring preview;
};

struct ValuePreviewPayload : win32ui::PostedPayload
{
    uint64_t generation = 0;
    std::vector<ValuePreviewItem> items;
};

struct SearchPreviewItem
{
    int index = 0;
    uint64_t row_id = 0;
    DWORD type = 0;
    DWORD data_size = 0;
    std::wstring preview;
};

std::wstring ValuePreview(const RegistryValue& value)
{
    DWORD type = value.type;
    const DWORD size = static_cast<DWORD>(value.data.size());
    if (size > kValuePreviewBytes && !value_format::HasTypedForm(value_format::NormalizeType(type), value.data))
    {
        type = REG_BINARY;
    }
    return FormatValuePreview(type, value.data.data(), size);
}

} // namespace

void MainWindow::Impl::StartValueListWorker()
{
    if (value_loader_.running())
    {
        return;
    }
    auto build = [&generation = value_list_generation_](ValueListTask* task, const std::atomic_bool& stopping) {
        const auto cancelled = [&] { return stopping.load() || task->generation != generation.load(); };
        auto& payload = task->payload;
        const std::wstring parent_native = win32ui::ToLower(registry_path::BuildNative(task->snapshot));
        const bool children_may_be_hives = task->hive_list && !parent_native.empty() &&
                                           std::ranges::any_of(*task->hive_list, [&](const auto& hive) {
                                               return registry_path::Parent(hive.first) == parent_native;
                                           });
        auto key_icon = [&](const RegistryNode& node, const KeyInspection& inspection) -> int {
            if (inspection.link)
            {
                return kSymlinkIconIndex;
            }
            if (children_may_be_hives && task->hive_list->contains(win32ui::ToLower(registry_path::BuildNative(node))))
            {
                return inspection.denied ? kDatabaseDeniedIconIndex : kDatabaseIconIndex;
            }
            return inspection.denied ? kFolderDeniedIconIndex : inspection.is_volatile ? kFolderVolatileIconIndex
                                                                                       : kFolderIconIndex;
        };

        std::vector<std::wstring> subkeys;
        const bool subkeys_readable = RegistryStore::EnumKeyStreaming(
            task->snapshot,
            {.subkeys = true, .ordered = false},
            nullptr,
            RegistryStore::ValueStreamCallback(),
            [&](const std::wstring& name) {
                subkeys.push_back(name);
                return !cancelled();
            }
        );
        if (cancelled())
        {
            return;
        }
        std::unordered_set<std::wstring> existing_keys;
        existing_keys.reserve(subkeys.size());
        for (const auto& name : subkeys)
        {
            existing_keys.insert(win32ui::ToLower(name));
        }
        std::vector<std::wstring> simulated_subkeys;
        const auto& node = task->snapshot;
        if (task->show_simulated_keys && (subkeys_readable || node.simulated) &&
            !task->trace_data_list.empty() && !win32ui::EqualsInsensitive(node.root_name, L"REGISTRY"))
        {
            frame::SourceLists::CollectTraceChildren(task->trace_data_list, task->trace_path_lower, existing_keys, &simulated_subkeys);
        }
        payload->key_count = static_cast<int>(subkeys.size() + simulated_subkeys.size());
        payload->rows.reserve((task->show_keys_in_list ? subkeys.size() + simulated_subkeys.size() : 0) + 16);

        struct TraceMatch
        {
            std::wstring label;
            trace::KeyValues values;
            const trace::Selection* selection = nullptr;
        };
        std::vector<TraceMatch> trace_matches;
        for (const auto& trace : task->trace_data_list)
        {
            if (!trace.data)
            {
                continue;
            }
            std::shared_lock<std::shared_mutex> trace_lock(*trace.data->mutex);
            if (!trace.selection || !trace::IncludesKey(*trace.selection, task->trace_path_lower))
            {
                continue;
            }
            auto it = trace.data->values_by_key.find(task->trace_path_lower);
            if (it == trace.data->values_by_key.end())
            {
                continue;
            }
            TraceMatch match;
            match.label = trace.label.empty() ? util::Tr(L"Trace") : trace.label;
            match.values = it->second;
            match.selection = trace.selection.get();
            trace_matches.push_back(std::move(match));
        }

        struct DefaultMatch
        {
            std::wstring label;
            defaults::Key values;
            const trace::Selection* selection = nullptr;
        };
        std::vector<DefaultMatch> default_keys;
        if (!task->default_path_lower.empty())
        {
            default_keys.reserve(task->default_data_list.size());
            for (const auto& defaults : task->default_data_list)
            {
                if (!defaults.data)
                {
                    continue;
                }
                std::shared_lock<std::shared_mutex> defaults_lock(*defaults.data->mutex);
                if (!defaults.selection || !trace::IncludesKey(*defaults.selection, task->default_path_lower))
                {
                    continue;
                }
                auto it = defaults.data->values_by_key.find(task->default_path_lower);
                if (it == defaults.data->values_by_key.end())
                {
                    continue;
                }
                default_keys.push_back(
                    {defaults::ShortLabel(defaults.label, defaults.source_path), it->second, defaults.selection.get()}
                );
            }
        }
        auto resolve_default_data = [&](const std::wstring& value_name) -> std::wstring {
            if (default_keys.empty())
            {
                return {};
            }
            std::wstring value_lower = win32ui::ToLower(value_name);
            struct DefaultGroup
            {
                std::wstring text;
                std::wstring labels;
            };
            std::vector<DefaultGroup> groups;
            for (const auto& match : default_keys)
            {
                if (!trace::IncludesValue(*match.selection, task->default_path_lower, value_lower))
                {
                    continue;
                }
                auto it = match.values.values.find(value_lower);
                std::wstring text = it != match.values.values.end() ? it->second.data : std::wstring(util::Tr(L"(Missing)"));
                auto group = std::find_if(groups.begin(), groups.end(), [&](const DefaultGroup& entry) { return entry.text == text; });
                if (group == groups.end())
                {
                    groups.push_back({std::move(text), match.label});
                    continue;
                }
                if (!match.label.empty())
                {
                    if (!group->labels.empty())
                    {
                        group->labels.append(L", ");
                    }
                    group->labels.append(match.label);
                }
            }
            if (groups.empty())
            {
                return {};
            }
            if (groups.size() == 1)
            {
                return std::move(groups.front().text);
            }
            std::wstring text;
            for (size_t i = 0; i < groups.size(); ++i)
            {
                if (i > 0)
                {
                    text.append(L" - ");
                }
                text.append(groups[i].text);
                if (!groups[i].labels.empty())
                {
                    text.append(L" (").append(groups[i].labels).append(L")");
                }
            }
            return text;
        };

        if (task->show_keys_in_list)
        {
            for (const auto& name : subkeys)
            {
                if (cancelled())
                {
                    return;
                }
                ListRow row;
                row.name = registry_path::DisplayName(name);
                const RegistryNode child = registry_path::ChildNode(task->snapshot, name);
                const KeyInspection inspection = RegistryStore::InspectKey(child, task->include_dates || task->include_details, task->include_details);
                row.image_index = key_icon(child, inspection);
                row.type = inspection.link ? util::Tr(L"Link") : inspection.is_volatile ? util::Tr(L"Volatile Key")
                                                                                        : util::Tr(L"Key");
                row.extra = name;
                row.kind = rowkind::kKey;
                const KeyInfo& info = inspection.info;
                if (inspection.info_valid && task->include_dates)
                {
                    row.date = FormatFileTime(info.last_write);
                    row.date_value = win32ui::FileTimeTicks(info.last_write);
                }
                if (inspection.info_valid && task->include_details)
                {
                    row.detail_key_count = info.subkey_count;
                    row.detail_value_count = info.value_count;
                    row.details = util::TrLabel(L"Keys", std::to_wstring(info.subkey_count)) + L", " + util::TrLabel(L"Values", std::to_wstring(info.value_count));
                    if (inspection.class_source != ClassSource::kNone)
                    {
                        row.details.insert(0, std::wstring(inspection.class_source == ClassSource::kMachine ? util::Tr(L"Machine") : util::Tr(L"User")) + L", ");
                    }
                }
                payload->rows.emplace_back(std::move(row));
            }
            for (const auto& name : simulated_subkeys)
            {
                ListRow row;
                row.name = registry_path::DisplayName(name);
                row.image_index = kFolderSimIconIndex;
                row.simulated = true;
                row.type = util::Tr(L"Key");
                row.extra = name;
                row.kind = rowkind::kKey;
                payload->rows.emplace_back(std::move(row));
            }
        }

        std::unordered_set<std::wstring> existing_values;

        auto gather_labels = [&](const std::wstring& value_lower) -> std::vector<std::wstring> {
            std::vector<std::wstring> labels;
            for (const auto& match : trace_matches)
            {
                if (match.values.values_lower.find(value_lower) != match.values.values_lower.end())
                {
                    if (!trace::IncludesValue(*match.selection, task->trace_path_lower, value_lower))
                    {
                        continue;
                    }
                    labels.push_back(match.label);
                }
            }
            if (labels.size() < 2)
            {
                return labels;
            }
            std::unordered_set<std::wstring> seen;
            std::erase_if(labels, [&](const std::wstring& label) {
                return !seen.insert(win32ui::ToLowerText(label)).second;
            });
            return labels;
        };
        auto format_read_on_boot = [&](const std::vector<std::wstring>& labels) -> std::wstring {
            if (labels.empty())
            {
                return util::Tr(L"No");
            }
            std::wstring out = util::Tr(L"Yes") + std::wstring(L" (");
            for (size_t i = 0; i < labels.size(); ++i)
            {
                if (i > 0)
                {
                    out.append(L", ");
                }
                out.append(labels[i]);
            }
            out.push_back(L')');
            return out;
        };
        bool have_traces = !trace_matches.empty();

        bool has_default = false;
        constexpr DWORD kEagerValueDataLimit = 64u * 1024u;
        const DWORD max_data_size = task->include_all_value_data ? MAXDWORD : kEagerValueDataLimit;
        auto append_value = [&](const ValueInfo& value, const BYTE* data, DWORD data_size) -> bool {
            if (value.name.empty())
            {
                has_default = true;
            }
            ListRow row = MakeValueListRow(value.name, value.type, data, data_size, !task->include_all_value_data);
            row.default_data = resolve_default_data(value.name);
            if (have_traces)
            {
                std::wstring lower = win32ui::ToLower(value.name);
                row.read_on_boot = format_read_on_boot(gather_labels(lower));
                existing_values.insert(lower);
            }
            payload->rows.emplace_back(std::move(row));
            ++payload->value_count;
            return !cancelled();
        };
        if (cancelled())
        {
            return;
        }
        std::wstring link_target;
        RegistryStore::KeyEnumResult listed;
        listed.link_target = &link_target;
        RegistryStore::EnumKeyStreaming(task->snapshot, {.values = true, .data = true}, &listed, append_value, RegistryStore::SubkeyStreamCallback(), max_data_size);
        // trace only simulated keys are expected to be absent
        payload->error = task->snapshot.simulated ? ERROR_SUCCESS : listed.error;

        // offline enumeration can supply the source link value, a live target can have a value with the same name
        const auto marker = [](const ListRow& row) { return win32ui::EqualsInsensitive(row.extra, L"SymbolicLinkValue"); };
        if (!link_target.empty() && ((listed.link_status == LinkStatus::kLink && !RegistryStore::IsOfflineRoot(task->snapshot.root)) || std::ranges::none_of(payload->rows, marker)))
        {
            ListRow row;
            row.name = L"SymbolicLinkValue";
            row.type = L"REG_LINK";
            row.data = link_target;
            row.data_ready = true;
            row.image_index = UseBinaryValueIcon(REG_LINK) ? kBinaryIconIndex : kValueIconIndex;
            row.kind = rowkind::kValue;
            row.extra = row.name;
            row.default_data = resolve_default_data(row.extra);
            const DWORD link_bytes = static_cast<DWORD>(link_target.size() * sizeof(wchar_t));
            row.size = std::to_wstring(link_bytes);
            row.value_data_size = link_bytes;
            row.value_type = REG_LINK;
            row.read_on_boot = have_traces ? util::Tr(L"No") : L"";
            row.simulated = true;
            payload->rows.emplace_back(std::move(row));
        }

        // a failed read does not establish that the default value is unset
        if (!has_default && payload->error == ERROR_SUCCESS)
        {
            ListRow row;
            row.name = util::Tr(L"(Default)");
            row.type = L"REG_SZ";
            row.data = util::Tr(L"(value not set)");
            row.data_ready = true;
            row.image_index = kValueIconIndex;
            row.kind = rowkind::kValue;
            row.extra = L"";
            row.default_data = resolve_default_data(row.extra);
            row.size = L"0";
            row.value_type = REG_SZ;
            row.missing = true;
            if (have_traces)
            {
                row.read_on_boot = format_read_on_boot(gather_labels(L""));
                existing_values.insert(L"");
            }
            payload->rows.emplace_back(std::move(row));
            payload->value_count += 1;
        }

        const size_t before_traces = payload->rows.size();
        for (const auto& match : trace_matches)
        {
            payload->rows.reserve(payload->rows.size() + match.values.values_display.size());
            for (const auto& value_name : match.values.values_display)
            {
                std::wstring value_lower = win32ui::ToLower(value_name);
                if (!trace::IncludesValue(*match.selection, task->trace_path_lower, value_lower))
                {
                    continue;
                }
                if (!existing_values.insert(value_lower).second)
                {
                    continue;
                }
                ListRow row;
                row.name = value_name.empty() ? util::Tr(L"(Default)") : value_name;
                row.type = L"TRACE";
                row.missing = true;
                row.data = util::Tr(L"(value not set)");
                row.read_on_boot = format_read_on_boot(gather_labels(value_lower));
                row.image_index = kTraceIconIndex;
                row.kind = rowkind::kValue;
                row.extra = value_name;
                row.data_ready = true;
                row.default_data = resolve_default_data(value_name);
                payload->rows.emplace_back(std::move(row));
            }
        }
        payload->value_count += static_cast<int>(payload->rows.size() - before_traces);

        if (task->sort_column != kValueColComment)
        {
            SortValueRows(&payload->rows, task->sort_column, task->sort_ascending, task->sort_earlier);
        }
    };
    value_loader_.Start(L"ValueListThread", [&generation = value_list_generation_, build](std::unique_ptr<ValueListTask> task, const std::atomic_bool& stopping) {
        if (stopping.load() || task->generation != generation.load())
        {
            return;
        }
        auto& payload = task->payload;
        try
        {
            build(task.get(), stopping);
        }
        catch (const std::bad_alloc&)
        {
            *payload = {};
            payload->error = ERROR_NOT_ENOUGH_MEMORY;
        }
        payload->generation = task->generation;
        // a full queue can refuse the completion
        while (!stopping.load() && task->generation == generation.load() &&
               !win32ui::PostPayload(task->hwnd, frame::message_id::kValueListReady, static_cast<WPARAM>(task->generation), payload))
        {
            Sleep(50);
        }
    });
}

void MainWindow::Impl::StartValuePreviewWorker()
{
    if (value_preview_loader_.running())
    {
        return;
    }
    value_preview_loader_.Start(L"ValuePreviewThread", [&generation = value_list_generation_](std::unique_ptr<ValuePreviewTask> task, const std::atomic_bool& stopping) {
        if (task->generation != generation.load())
        {
            return;
        }
        auto payload = std::make_unique<ValuePreviewPayload>();
        payload->generation = task->generation;
        payload->items.reserve(task->rows.size());
        for (auto& [index, name] : task->rows)
        {
            if (stopping.load() || task->generation != generation.load())
            {
                return;
            }
            RegistryValue entry;
            ValuePreviewItem item;
            item.index = index;
            item.name = std::move(name);
            if (!RegistryStore::QueryValue(task->snapshot, item.name, &entry))
            {
                continue;
            }
            item.type = entry.type;
            item.size = static_cast<DWORD>(entry.data.size());
            item.preview = ValuePreview(entry);
            payload->items.push_back(std::move(item));
        }
        if (stopping.load() || task->generation != generation.load())
        {
            return;
        }
        win32ui::PostPayload(task->hwnd, frame::message_id::kValuePreviewReady, static_cast<WPARAM>(task->generation), payload);
    });
}

void MainWindow::Impl::QueueValuePreviews(int first, int last)
{
    if (!browse_.current_node() || first < 0 || last < first)
    {
        return;
    }
    auto task = std::make_unique<ValuePreviewTask>();
    for (int i = first; i <= last; ++i)
    {
        const ListRow* row = browse_.values().RowAt(i);
        if (!row || row->kind != rowkind::kValue || row->data_ready)
        {
            continue;
        }
        task->rows.emplace_back(i, row->extra);
    }
    if (task->rows.empty())
    {
        return;
    }
    StartValuePreviewWorker();
    task->generation = value_list_generation_.load();
    task->snapshot = *browse_.current_node();
    task->hold.sessions.push_back(session_);
    task->snapshot.root = task->hold.Hold(task->snapshot.root);
    task->hwnd = hwnd_;
    value_preview_loader_.Submit(std::move(task));
}

std::optional<LRESULT> MainWindow::Impl::HandleValueWorkerMessage(UINT message, WPARAM, LPARAM lparam)
{
    switch (message)
    {
    case frame::message_id::kValuePreviewRequest:
        {
            value_preview_request_posted_ = false;
            HWND list = browse_.values().hwnd();
            if (!list)
            {
                return 0;
            }
            const int top = ListView_GetTopIndex(list);
            const int page = ListView_GetCountPerPage(list);
            const int count = ListView_GetItemCount(list);
            QueueValuePreviews(std::max(0, top), std::min(count - 1, top + std::max(page, 1)));
            return 0;
        }
    case frame::message_id::kValuePreviewReady:
        {
            auto owned = win32ui::TakePayload<ValuePreviewPayload>(lparam);
            if (!owned || owned->generation != value_list_generation_.load())
            {
                return 0;
            }
            int first = -1;
            int last = -1;
            for (const auto& item : owned->items)
            {
                int index = item.index;
                ListRow* row = browse_.values().MutableRowAt(index);
                if (!row || row->kind != rowkind::kValue || row->simulated || row->extra != item.name)
                {
                    row = nullptr;
                    const int count = static_cast<int>(browse_.values().RowCount());
                    for (int i = 0; i < count; ++i)
                    {
                        ListRow* candidate = browse_.values().MutableRowAt(i);
                        if (candidate && candidate->kind == rowkind::kValue && !candidate->simulated && candidate->extra == item.name)
                        {
                            row = candidate;
                            index = i;
                            break;
                        }
                    }
                }
                if (!row)
                {
                    continue;
                }
                row->data = item.preview;
                row->value_type = item.type;
                row->value_data_size = item.size;
                row->type = value_format::TypeName(item.type);
                row->size = std::to_wstring(item.size);
                row->data_ready = true;
                row->data_preview = item.size > kValuePreviewBytes || item.preview.size() >= kValuePreviewLimit;
                browse_.values().InvalidateFilterCache(row);
                first = first < 0 ? index : std::min(first, index);
                last = std::max(last, index);
            }
            browse_.values().RefreshFilter();
            if (first >= 0 && browse_.values().hwnd())
            {
                ListView_RedrawItems(browse_.values().hwnd(), first, last);
            }
            return 0;
        }
    case frame::message_id::kValueListReady:
        {
            auto owned = win32ui::TakePayload<ValueListPayload>(lparam);
            if (!owned || owned->generation != value_list_generation_.load())
            {
                return 0;
            }
            HWND list_hwnd = IsSearchTabSelected() ? nullptr : browse_.values().hwnd();
            const bool merge = owned->generation == merge_value_list_generation_ && browse_.current_node();
            if (list_hwnd && !merge)
            {
                SendMessageW(list_hwnd, WM_SETREDRAW, FALSE, 0);
            }
            if (browse_.current_node())
            {
                ApplyValueComments(&owned->rows);
                if (browse_.columns().SortsBy(kValueColComment))
                {
                    SortValueRows(&owned->rows, browse_.columns().sort_column, browse_.columns().sort_ascending, browse_.columns().sort_earlier);
                }
            }
            bool merged = false;
            if (merge)
            {
                merged = browse_.values().MergeRows(std::move(owned->rows));
            }
            else
            {
                browse_.values().SetRows(std::move(owned->rows));
            }
            current_key_count_ = owned->key_count;
            current_value_count_ = owned->value_count;
            value_list_error_ = owned->error;
            if (!merged && list_hwnd && !jump_ui_batch_active_)
            {
                SendMessageW(list_hwnd, WM_SETREDRAW, TRUE, 0);
                RedrawWindow(list_hwnd, nullptr, nullptr, RDW_INVALIDATE | RDW_NOERASE);
            }
            FinishValueListLoad(owned->error == ERROR_SUCCESS);
            UpdateStatus();
            StartPendingValueListRename();
            if (!merge && !retained_value_key_path_.empty() && browse_.current_node() &&
                win32ui::EqualsInsensitive(registry_path::Build(*browse_.current_node()), retained_value_key_path_) &&
                !browse_.SelectValue(retained_value_name_, retained_value_link_) && !retained_value_link_)
            {
                SelectListRowAtIndex(browse_.values().hwnd(), retained_value_index_);
            }
            retained_value_name_.clear();
            retained_value_link_ = false;
            retained_value_key_path_.clear();
            retained_value_index_ = -1;
            if (!pending_value_selection_key_.empty() && browse_.current_node() &&
                win32ui::EqualsInsensitive(registry_path::Build(*browse_.current_node()), pending_value_selection_key_))
            {
                RestoreValueSelection();
            }
            if (auto pending = std::exchange(pending_value_, std::nullopt); pending && browse_.current_node())
            {
                if (browse_.SelectValue(pending->name) && pending->command != 0 && !IsSearchTabSelected())
                {
                    FocusPane(browse_.values().hwnd());
                    HandleMenuCommand(pending->command);
                }
            }
            return 0;
        }
    default:
        return std::nullopt;
    }
}

struct MainWindow::Impl::SearchPreviewPayload : win32ui::PostedPayload
{
    uint64_t generation = 0;
    uint64_t sort_revision = 0;
    std::vector<SearchPreviewItem> items;
    std::vector<std::shared_ptr<RegistrySession>> sessions;
};

struct MainWindow::Impl::SearchSortPayload : win32ui::PostedPayload
{
    uint64_t generation = 0;
    uint64_t sort_revision = 0;
    std::vector<search::Result> rows;
    std::vector<std::shared_ptr<RegistrySession>> sessions;
};

void MainWindow::Impl::StartSearchPreviewWorker()
{
    if (search_preview_loader_.running())
    {
        return;
    }
    search_preview_loader_.Start(L"SearchPreviewThread", [](std::unique_ptr<SearchPreviewTask> task, const std::atomic_bool& stopping) {
        auto payload = std::make_unique<SearchPreviewPayload>();
        payload->generation = task->generation;
        payload->sort_revision = task->sort_revision;
        payload->sessions.resize(task->hold.sessions.size());
        payload->items.reserve(task->requests.size());
        for (const auto& request : task->requests)
        {
            if (stopping.load())
            {
                return;
            }
            RegistryValue entry;
            SearchPreviewItem item;
            item.index = request.index;
            item.row_id = request.row_id;
            if (!RegistryStore::QueryValue(request.node, request.value_name, &entry))
            {
                continue;
            }
            payload->sessions[request.source] = task->hold.sessions[request.source];
            item.type = entry.type;
            item.data_size = static_cast<DWORD>(entry.data.size());
            item.preview = ValuePreview(entry);
            payload->items.push_back(std::move(item));
        }
        if (stopping.load())
        {
            return;
        }
        win32ui::PostPayload(task->hwnd, frame::message_id::kSearchPreviewReady, static_cast<WPARAM>(task->generation), payload);
    });
}

void MainWindow::Impl::ApplySearchPreviewPayload(LPARAM lparam)
{
    auto owned = win32ui::TakePayload<SearchPreviewPayload>(lparam);
    if (!owned)
    {
        return;
    }
    const auto found = std::find_if(search_tabs_.begin(), search_tabs_.end(), [&](const SearchTab& tab) { return tab.generation == owned->generation; });
    if (found == search_tabs_.end() || found->sort_revision != owned->sort_revision || !BindPreviewSources(*found, owned->sessions))
    {
        return;
    }
    SearchTab& tab = *found;
    int first = -1;
    int last = -1;
    for (auto& item : owned->items)
    {
        int index = -1;
        if (item.index >= 0 && static_cast<size_t>(item.index) < tab.results.size() &&
            tab.results[static_cast<size_t>(item.index)].row_id == item.row_id)
        {
            index = item.index;
        }
        else
        {
            const auto match = std::ranges::find(tab.results, item.row_id, &search::Result::row_id);
            if (match != tab.results.end())
            {
                index = static_cast<int>(match - tab.results.begin());
            }
        }
        if (index < 0)
        {
            continue;
        }
        search::Result& row = tab.results[static_cast<size_t>(index)];
        if (row.data_state != search::DataState::kNotLoaded)
        {
            continue;
        }
        row.data_text = std::move(item.preview);
        row.type = item.type;
        row.data_size = item.data_size;
        row.data_state = search::DataState::kLoaded;
        first = first < 0 ? index : std::min(first, index);
        last = std::max(last, index);
    }
    if (first >= 0 && search_results_list_ && ShownSearchTab() == &tab)
    {
        ListView_RedrawItems(search_results_list_, first, last);
    }
}

void MainWindow::Impl::SearchValueChange::SetValue(const RegistryValue& entry)
{
    value.value_name = entry.name;
    value.type = entry.type;
    value.data_size = static_cast<DWORD>(entry.data.size());
    value.data_text = ValuePreview(entry);
    value.data_state = search::DataState::kLoaded;
}

void MainWindow::Impl::UpdateSearchValue(const ValueTarget& target, const RegistryValue& value, bool append)
{
    if (search_tabs_.empty())
    {
        return;
    }
    SearchValueChange change;
    change.node = target.node;
    change.original = append ? value.name : target.values.front().name;
    change.SetValue(value);
    ReconcileSearchValues(target, {&change, 1}, append);
}

void MainWindow::Impl::RefreshRenamedValue(const ValueTarget& target, const std::wstring& name, bool both)
{
    if (search_tabs_.empty())
    {
        return;
    }
    const auto& old = target.values.front();
    RegistryValue value;
    const bool copied = RegistryStore::QueryValue(target.node, name, &value);
    RegistryValue original;
    if (both && RegistryStore::QueryValue(target.node, old.name, &original))
    {
        UpdateSearchValue(target, original, false);
    }
    else if (copied)
    {
        UpdateSearchValue(target, value, false);
    }
    else
    {
        SearchValueChange change;
        change.node = target.node;
        change.original = old.name;
        change.value.value_name = both ? old.name : name;
        change.value.data_state = search::DataState::kNotLoaded;
        ReconcileSearchValues(target, {&change, 1});
    }
}

REGSAM MainWindow::Impl::ValueTarget::PreviewView() const
{
    const auto owner = session.lock();
    if (source.kind != search::Source::Kind::kLocal || !owner || owner->mode != RegistryMode::kLocal ||
        node.simulated || values.size() != 1 || values.front().missing || values.front().simulated ||
        std::ranges::find(owner->roots, node.root, &RegistryRootEntry::root) == owner->roots.end())
    {
        return 0;
    }
    return ViewOf(node);
}

std::optional<MainWindow::Impl::ValueTarget> MainWindow::Impl::MainValueTarget(int command_id) const
{
    if (!browse_.current_node() || IsSearchTabSelected())
    {
        return {};
    }
    const auto owner = std::ranges::find(tabs_, &browse_.tree(), &TabEntry::tree);
    if (owner == tabs_.end() || owner->session != session_)
    {
        return {};
    }
    ValueTarget target{session_, owner->id, *browse_.current_node(), TabSource(*owner)};
    if (command_id == cmd::kEditPaste || (command_id >= cmd::kNewString && command_id <= cmd::kNewExpandString))
    {
        return target;
    }
    for (const ListRow* row : command_detail::SelectedListRows(browse_.values()))
    {
        if (row->kind != rowkind::kValue)
        {
            return {};
        }
        const bool can_materialize = row->type.empty() || row->type == L"TRACE";
        target.values.push_back({row->extra, row->value_type, row->value_data_size, 0, row->missing, row->simulated, can_materialize});
        if (command_id == cmd::kEditCopyValueData || ((command_id == cmd::kEditCopy || command_id == cmd::kEditDelete) && GetFocus() != browse_.values().hwnd()))
        {
            break;
        }
    }
    return target;
}

MainWindow::Impl::SourceHold::~SourceHold()
{
    for (HKEY root : virtual_roots)
    {
        RegistryStore::UnregisterVirtualRoot(root);
    }
}

HKEY MainWindow::Impl::SourceHold::Hold(HKEY root)
{
    if (!RegistryStore::IsVirtualRoot(root))
    {
        return root;
    }
    virtual_roots.reserve(virtual_roots.size() + 1);
    const HKEY own = RegistryStore::DuplicateVirtualRoot(root);
    if (own)
    {
        virtual_roots.push_back(own);
    }
    return own;
}

std::vector<std::vector<RegistryRootEntry>> MainWindow::Impl::SearchSourceRoots(const SearchTab& tab, SourceHold* hold)
{
    std::vector<std::vector<RegistryRootEntry>> roots(tab.sources.size());
    hold->sessions.resize(tab.sources.size());
    for (size_t i = 0; i < tab.sources.size(); ++i)
    {
        const auto& source = tab.sources[i];
        if (const auto* owner = SearchSourceTab(tab, i))
        {
            hold->sessions[i] = owner->session;
        }
        else if (i < tab.source_sessions.size() && tab.source_sessions[i] && source.kind == search::Source::Kind::kLocal && !source.view)
        {
            hold->sessions[i] = local_session_;
        }
        else
        {
            continue;
        }
        if (source.kind == search::Source::Kind::kLocal && i < tab.source_roots.size() && !tab.source_roots[i].empty())
        {
            roots[i] = tab.source_roots[i];
            continue;
        }
        const auto& session = hold->sessions[i];
        roots[i] = session == local_session_ && session->roots.empty() ? LocalRoots(0) : session->roots;
        if (source.kind == search::Source::Kind::kRegFile)
        {
            for (auto& root : roots[i])
            {
                root.root = hold->Hold(root.root);
            }
        }
    }
    return roots;
}

bool MainWindow::Impl::BindPreviewSources(SearchTab& tab, const std::vector<std::shared_ptr<RegistrySession>>& sessions)
{
    for (size_t i = 0; i < sessions.size(); ++i)
    {
        if (!sessions[i])
        {
            continue;
        }
        auto& binding = tab.source_sessions[i];
        if (!binding)
        {
            const auto* owner = SearchSourceTab(tab, i);
            if (!owner || owner->session != sessions[i])
            {
                return false;
            }
            binding = sessions[i];
        }
        else if (binding->lock() != sessions[i] && !(sessions[i] == local_session_ && binding->expired()))
        {
            return false;
        }
    }
    return true;
}

void MainWindow::Impl::QueueSearchPreviews(int first, int last)
{
    SearchTab* tab = ShownSearchTab();
    if (!tab || tab->is_compare || first < 0 || last < first)
    {
        return;
    }
    auto task = std::make_unique<SearchPreviewTask>();
    const size_t count = tab->results.size();
    const auto source_roots = SearchSourceRoots(*tab, &task->hold);
    for (int i = first; i <= last && static_cast<size_t>(i) < count; ++i)
    {
        search::Result& row = tab->results[static_cast<size_t>(i)];
        if (row.data_state != search::DataState::kNotLoaded || search::IsKeyRow(row))
        {
            continue;
        }
        SearchPreviewRequest request;
        if (row.source >= source_roots.size() || !ResolveSearchNode(tab->sources[row.source], row, source_roots[row.source], &request.node))
        {
            continue;
        }
        request.index = i;
        request.source = row.source;
        request.row_id = row.row_id;
        request.value_name = row.value_name;
        task->requests.push_back(std::move(request));
    }
    if (task->requests.empty())
    {
        return;
    }
    StartSearchPreviewWorker();
    task->generation = tab->generation;
    task->sort_revision = tab->sort_revision;
    task->hwnd = hwnd_;
    search_preview_loader_.Submit(std::move(task));
}

void MainWindow::Impl::StartSearchSortWorker()
{
    if (search_sort_loader_.running())
    {
        return;
    }
    search_sort_loader_.Start(L"SearchSortThread", [](std::unique_ptr<SearchSortTask> task, const std::atomic_bool& stopping) {
        auto payload = std::make_unique<SearchSortPayload>();
        payload->sessions.resize(task->hold.sessions.size());
        for (size_t i = 0; i < task->rows.size(); ++i)
        {
            if (stopping.load())
            {
                return;
            }
            search::Result& row = task->rows[i];
            if (row.data_state != search::DataState::kNotLoaded || !task->nodes[i].root)
            {
                continue;
            }
            RegistryValue entry;
            if (!RegistryStore::QueryValue(task->nodes[i], row.value_name, &entry))
            {
                continue;
            }
            row.data_state = search::DataState::kLoaded;
            payload->sessions[row.source] = task->hold.sessions[row.source];
            row.type = entry.type;
            row.data_size = static_cast<DWORD>(entry.data.size());
            row.data_text = ValuePreview(entry);
        }
        if (stopping.load())
        {
            return;
        }
        search::SortResults(&task->rows, task->column, task->ascending, task->earlier, task->sources);
        payload->generation = task->generation;
        payload->sort_revision = task->sort_revision;
        payload->rows = std::move(task->rows);
        while (!win32ui::PostPayload(task->hwnd, frame::message_id::kSearchSortReady, static_cast<WPARAM>(task->generation), payload) && !stopping.load())
        {
            Sleep(50);
        }
    });
}

void MainWindow::Impl::ApplySearchSortPayload(LPARAM lparam)
{
    auto owned = win32ui::TakePayload<SearchSortPayload>(lparam);
    if (!owned || owned->generation != search_sort_generation_ || owned->sort_revision != search_sort_revision_)
    {
        return;
    }
    search_sort_generation_ = 0;
    const auto found = std::find_if(search_tabs_.begin(), search_tabs_.end(), [&](const SearchTab& tab) { return tab.generation == owned->generation; });
    if (found == search_tabs_.end() || found->results.size() != owned->rows.size() || found->sort_revision != owned->sort_revision)
    {
        return;
    }
    const bool shown = ShownSearchTab() == &*found;
    if ((shown && ListView_GetEditControl(search_results_list_)) || !BindPreviewSources(*found, owned->sessions))
    {
        found->sort_dirty = true;
        return;
    }
    found->sort_dirty = false;
    ApplySortedSearchRows(&*found, std::move(owned->rows), shown);
}

void MainWindow::Impl::QueueSearchSort(SearchTab* tab, const win32ui::SortKeys& earlier)
{
    if (!tab || (tab->generation == search_sort_generation_ && tab->sort_revision == search_sort_revision_))
    {
        return;
    }
    if (search_sort_generation_ && search_sort_generation_ != tab->generation)
    {
        const auto previous = std::ranges::find(search_tabs_, search_sort_generation_, &SearchTab::generation);
        if (previous != search_tabs_.end() && previous->sort_revision == search_sort_revision_)
        {
            previous->sort_dirty = true;
        }
    }
    auto task = std::make_unique<SearchSortTask>();
    task->rows = tab->results;
    task->nodes.resize(task->rows.size());
    const auto source_roots = SearchSourceRoots(*tab, &task->hold);
    for (size_t i = 0; i < task->rows.size(); ++i)
    {
        const auto& row = task->rows[i];
        if (row.data_state == search::DataState::kNotLoaded && row.source < source_roots.size() &&
            !ResolveSearchNode(tab->sources[row.source], row, source_roots[row.source], &task->nodes[i]))
        {
            task->nodes[i] = {};
        }
    }
    StartSearchSortWorker();
    task->generation = tab->generation;
    task->column = tab->sort_column;
    task->ascending = tab->sort_ascending;
    task->earlier = earlier;
    task->sort_revision = tab->sort_revision;
    task->sources = tab->sources;
    task->hwnd = hwnd_;
    search_sort_generation_ = tab->generation;
    search_sort_revision_ = tab->sort_revision;
    search_sort_loader_.Submit(std::move(task));
}

void MainWindow::Impl::StartSearchTabLoadWorker()
{
    if (search_tab_loader_.running())
    {
        return;
    }
    search_tab_loader_.Start(L"SearchTabLoadThread", [](std::unique_ptr<SearchTabLoadTask> task, const std::atomic_bool& superseded) {
        std::unique_ptr<SearchTabLoadPayload> payload = std::move(task->payload);
        const uint64_t generation = payload->generation;
        try
        {
            bool loaded = false;
            {
                const workspace::StateLock lock(util::GetCacheFolder());
                if (lock.owned())
                {
                    loaded = search::LoadResults(payload->path, &payload->rows, &payload->error);
                    if (!loaded && payload->error.empty() && win32ui::IsMissing(payload->path.c_str()))
                    {
                        payload->error_code = ERROR_FILE_NOT_FOUND;
                    }
                }
                else
                {
                    payload->error_code = ERROR_LOCK_VIOLATION;
                }
            }
            if (loaded && task->sort_column >= 0)
            {
                search::SortResults(&payload->rows, task->sort_column, task->sort_ascending, task->sort_earlier, task->sources);
            }
        }
        catch (const std::exception&)
        {
            payload->rows = std::vector<search::Result>();
            payload->error.clear();
            payload->error_code = ERROR_NOT_ENOUGH_MEMORY;
        }
        while (!win32ui::PostPayload(task->hwnd, frame::message_id::kSearchTabLoadReady, static_cast<WPARAM>(generation), payload) && !superseded.load())
        {
            Sleep(50);
        }
    });
}

} // namespace regkit
