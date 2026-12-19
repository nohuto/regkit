// Copyright (C) 2026 nohuto
// SPDX-License-Identifier: AGPL-3.0-or-later

#include "dialogs/trace_dialog.h"

#include "registry/registry_path.h"
#include "resource.h"
#include "trace/trace_data.h"
#include "trace/trace_paths.h"
#include "ui/feedback.h"
#include "win32/translation.h"

#include <win32ui/dialog/dialog_window.h>
#include <win32ui/handle_owner.h>
#include <win32ui/system/strings.h>
#include <win32ui/tree_view/tree_view.h>

#include <commctrl.h>

#include <algorithm>
#include <deque>
#include <unordered_map>
#include <unordered_set>
#include <utility>
#include <vector>

#ifndef NMTVITEMCHANGE
typedef struct tagNMTVITEMCHANGE
{
    NMHDR hdr;
    UINT uChanged;
    HTREEITEM hItem;
    UINT uStateNew;
    UINT uStateOld;
    LPARAM lParam;
} NMTVITEMCHANGE;
#endif

namespace regkit
{

namespace
{

constexpr UINT kDialogProcessEntriesMessage = WM_APP + 3;

struct TraceNodeData
{
    bool is_value = false;
    std::wstring key_path;
    std::wstring value_name;
    size_t loaded = 0;
    HTREEITEM last_child = TVI_FIRST;
};

struct TraceDialogState
{
    HWND dialog = nullptr;
    HWND status = nullptr;
    HWND tree = nullptr;
    HTREEITEM last_root = TVI_FIRST;
    std::wstring title;
    trace::Selection* out = nullptr;
    bool loading_done = false;
    TraceDialogReadyCallback on_ready = nullptr;
    void* on_ready_context = nullptr;
    bool updating_checks = false;
    size_t pending_index = 0;

    std::unordered_map<std::wstring, HTREEITEM> key_nodes;
    std::unordered_map<std::wstring, std::vector<HTREEITEM>> keys;
    std::unordered_map<std::wstring, trace::KeyValues> values_by_key;
    std::deque<TraceNodeData> node_storage;
    std::deque<std::vector<KeyValueDialogEntry>> pending_entries;
    size_t value_count = 0;
};

TraceNodeData* GetNodeData(HWND tree, HTREEITEM item)
{
    LPARAM data = 0;
    return win32ui::TreeItemData(tree, item, &data) ? reinterpret_cast<TraceNodeData*>(data) : nullptr;
}

HTREEITEM InsertNode(TraceDialogState* state, HTREEITEM parent, wchar_t* label, TraceNodeData data)
{
    TraceNodeData* branch = parent == TVI_ROOT ? nullptr : GetNodeData(state->tree, parent);
    if (parent != TVI_ROOT && !branch)
    {
        return nullptr;
    }
    HTREEITEM& last = branch ? branch->last_child : state->last_root;
    auto& node = state->node_storage.emplace_back(std::move(data));
    TVINSERTSTRUCTW insert = {};
    insert.hParent = parent;
    insert.hInsertAfter = last;
    insert.item.mask = TVIF_TEXT | TVIF_PARAM;
    insert.item.pszText = label;
    insert.item.lParam = reinterpret_cast<LPARAM>(&node);
    HTREEITEM item = TreeView_InsertItem(state->tree, &insert);
    if (!item)
    {
        state->node_storage.pop_back();
        return nullptr;
    }
    last = item;
    if (branch && TreeView_GetCheckState(state->tree, parent) && (node.is_value || IsDlgButtonChecked(state->dialog, IDC_TRACE_RECURSIVE) == BST_CHECKED))
    {
        const bool prior = state->updating_checks;
        state->updating_checks = true;
        TreeView_SetCheckState(state->tree, item, TRUE);
        state->updating_checks = prior;
    }
    return item;
}

void UpdateStatus(TraceDialogState* state)
{
    if (!state || !state->status)
    {
        return;
    }
    std::wstring text = util::TrLabel(L"Keys", std::to_wstring(state->keys.size()));
    text.append(L", ").append(util::TrLabel(L"Values", std::to_wstring(state->value_count)));
    const bool ready = state->loading_done && state->pending_entries.empty();
    if (!ready)
    {
        text.append(L" (").append(util::Tr(L"loading...")).append(L")");
    }
    EnableWindow(GetDlgItem(state->dialog, IDOK), ready);
    SetWindowTextW(state->status, text.c_str());
}

HTREEITEM EnsureKeyNode(TraceDialogState* state, const std::wstring& key_path, const std::wstring& display_path)
{
    std::vector<std::wstring> tree_parts = registry_path::Split(display_path.empty() ? key_path : display_path);
    if (tree_parts.empty())
    {
        return nullptr;
    }
    std::vector<std::wstring> key_parts = registry_path::Split(key_path);
    const auto [tree_end, key_end] = std::mismatch(tree_parts.rbegin(), tree_parts.rend(), key_parts.rbegin(), key_parts.rend(), win32ui::EqualsInsensitive);
    const size_t align_start_tree = static_cast<size_t>(tree_end.base() - tree_parts.begin());
    const size_t align_start_key = static_cast<size_t>(key_end.base() - key_parts.begin());

    std::wstring current_tree;
    HTREEITEM parent = TVI_ROOT;
    for (size_t i = 0; i < tree_parts.size(); ++i)
    {
        if (!current_tree.empty())
        {
            current_tree.append(L"\\");
        }
        current_tree.append(tree_parts[i]);
        std::wstring tree_lower = win32ui::ToLower(current_tree);
        auto it = state->key_nodes.find(tree_lower);
        if (it != state->key_nodes.end())
        {
            parent = it->second;
            continue;
        }

        std::wstring node_key_path;
        if (i + 1 == tree_parts.size())
        {
            node_key_path = key_path;
        }
        else if (i >= align_start_tree)
        {
            node_key_path = registry_path::JoinPrefix(key_parts, align_start_key + (i - align_start_tree) + 1);
        }
        else if (i || !win32ui::EqualsInsensitive(current_tree, L"REGISTRY"))
        {
            node_key_path = trace::NormalizeKeyPathBasic(current_tree);
        }
        HTREEITEM item = InsertNode(state, parent, tree_parts[i].data(), {false, std::move(node_key_path), {}});
        if (!item)
        {
            return nullptr;
        }
        state->key_nodes.emplace(std::move(tree_lower), item);
        parent = item;
    }
    return parent == TVI_ROOT ? nullptr : parent;
}

bool EnsureValueNodes(TraceDialogState* state, HTREEITEM key_item, TraceNodeData* key, const std::vector<std::wstring>& names)
{
    while (key->loaded < names.size())
    {
        const auto& name = names[key->loaded];
        std::wstring display = name.empty() ? util::Tr(L"(Default)") : registry_path::DisplayName(name);
        if (!InsertNode(state, key_item, display.data(), {true, key->key_path, name}))
        {
            return false;
        }
        ++key->loaded;
    }
    return true;
}

bool AddEntry(TraceDialogState* state, const KeyValueDialogEntry& entry)
{
    if (!state->tree || entry.key_path.empty())
    {
        return false;
    }
    HTREEITEM key_item = EnsureKeyNode(state, entry.key_path, entry.display_path);
    if (!key_item)
    {
        return false;
    }
    const auto key_lower = win32ui::ToLower(entry.key_path);
    auto& items = state->keys[key_lower];
    const bool new_item = std::ranges::find(items, key_item) == items.end();
    if (new_item)
    {
        auto* key = GetNodeData(state->tree, key_item);
        if (!key)
        {
            return false;
        }
        key->key_path = entry.key_path;
        items.push_back(key_item);
    }
    bool new_value = false;
    if (entry.has_value)
    {
        auto& values = state->values_by_key[key_lower];
        new_value = values.values_lower.insert(win32ui::ToLower(entry.value_name)).second;
        if (new_value)
        {
            values.values_display.push_back(entry.value_name);
            ++state->value_count;
        }
    }
    const auto values = state->values_by_key.find(key_lower);
    if (values == state->values_by_key.end() || (!new_item && !new_value))
    {
        return true;
    }
    const auto& names = values->second.values_display;
    for (HTREEITEM item : items)
    {
        if (!new_value && item != key_item)
        {
            continue;
        }
        auto* key = GetNodeData(state->tree, item);
        if (!key)
        {
            return false;
        }
        if (key->loaded || (TreeView_GetItemState(state->tree, item, TVIS_EXPANDED) & TVIS_EXPANDED))
        {
            if (!EnsureValueNodes(state, item, key, names))
            {
                return false;
            }
        }
        else if ((new_item && item == key_item) || names.size() == 1)
        {
            TVITEMW hint = {};
            hint.mask = TVIF_CHILDREN;
            hint.hItem = item;
            hint.cChildren = 1;
            if (!TreeView_SetItem(state->tree, &hint))
            {
                return false;
            }
        }
    }
    return true;
}

void AppendCheckedNodes(HWND tree, HTREEITEM item, trace::Selection* selection, std::unordered_set<std::wstring>& seen_keys)
{
    while (item)
    {
        TraceNodeData* data = GetNodeData(tree, item);
        if (data && TreeView_GetCheckState(tree, item))
        {
            const std::wstring key_lower = win32ui::ToLower(data->key_path);
            if (data->is_value)
            {
                selection->values_by_key[key_lower].insert(win32ui::ToLower(data->value_name));
            }
            else
            {
                if (!key_lower.empty() && seen_keys.insert(key_lower).second)
                {
                    selection->key_paths.push_back(data->key_path);
                }
                for (HTREEITEM child = TreeView_GetChild(tree, item); child;
                     child = TreeView_GetNextSibling(tree, child))
                {
                    TraceNodeData* child_data = GetNodeData(tree, child);
                    if (child_data && child_data->is_value)
                    {
                        selection->values_by_key[key_lower];
                        break;
                    }
                }
            }
        }
        else if (data && !data->is_value && selection->recursive)
        {
            const auto parent = TreeView_GetParent(tree, item);
            if (parent && TreeView_GetCheckState(tree, parent))
            {
                selection->excluded_keys.insert(win32ui::ToLower(data->key_path));
            }
        }
        HTREEITEM child = TreeView_GetChild(tree, item);
        if (child)
        {
            AppendCheckedNodes(tree, child, selection, seen_keys);
        }
        item = TreeView_GetNextSibling(tree, item);
    }
}

void ProcessPendingEntries(HWND hwnd, TraceDialogState* state)
{
    constexpr size_t kBatchSize = 128;
    constexpr DWORD kBatchMs = 8;
    const uint64_t start_tick = GetTickCount64();
    for (size_t processed = 0; processed < kBatchSize && !state->pending_entries.empty(); ++processed)
    {
        const auto& batch = state->pending_entries.front();
        if (!AddEntry(state, batch[state->pending_index]))
        {
            win32ui::EndDialogWindow(hwnd, IDABORT);
            return;
        }
        if (++state->pending_index == batch.size())
        {
            state->pending_entries.pop_front();
            state->pending_index = 0;
        }
        if (GetTickCount64() - start_tick >= kBatchMs)
        {
            break;
        }
    }
    if (!state->pending_entries.empty() && !PostMessageW(hwnd, kDialogProcessEntriesMessage, 0, 0))
    {
        win32ui::EndDialogWindow(hwnd, IDABORT);
        return;
    }
    UpdateStatus(state);
}

void AcceptSelection(HWND hwnd, TraceDialogState* state, bool select_all)
{
    if (!state || !state->out)
    {
        return;
    }
    bool recursive = IsDlgButtonChecked(hwnd, IDC_TRACE_RECURSIVE) == BST_CHECKED;
    if (select_all)
    {
        *state->out = {};
        state->out->select_all = true;
        state->out->recursive = recursive;
        win32ui::EndDialogWindow(hwnd, IDOK);
        return;
    }

    trace::Selection selection = {};
    selection.select_all = false;
    selection.recursive = recursive;
    std::unordered_set<std::wstring> seen_keys;
    AppendCheckedNodes(state->tree, TreeView_GetRoot(state->tree), &selection, seen_keys);
    if (selection.key_paths.empty() && selection.values_by_key.empty())
    {
        ui::ShowWarning(hwnd, util::Tr(L"Select at least one key or value."));
        return;
    }
    selection.Prepare();
    *state->out = std::move(selection);
    win32ui::EndDialogWindow(hwnd, IDOK);
}

INT_PTR CALLBACK TraceDialogProc(HWND hwnd, UINT msg, WPARAM wparam, LPARAM lparam)
{
    auto* state = reinterpret_cast<TraceDialogState*>(GetWindowLongPtrW(hwnd, DWLP_USER));
    if (msg == WM_INITDIALOG)
    {
        state = reinterpret_cast<TraceDialogState*>(lparam);
        SetWindowLongPtrW(hwnd, DWLP_USER, reinterpret_cast<LONG_PTR>(state));
        state->dialog = hwnd;
        state->status = GetDlgItem(hwnd, IDC_TRACE_STATUS);
        state->tree = GetDlgItem(hwnd, IDC_TRACE_TREE);
        // set after creation so the tree builds check box state images before adding items
        SetWindowLongPtrW(state->tree, GWL_STYLE, GetWindowLongPtrW(state->tree, GWL_STYLE) | TVS_CHECKBOXES);
        SendMessageW(state->tree, TVM_SETEXTENDEDSTYLE, TVS_EX_DOUBLEBUFFER, TVS_EX_DOUBLEBUFFER);
        CheckDlgButton(hwnd, IDC_TRACE_RECURSIVE, BST_CHECKED);
        SetWindowTextW(hwnd, state->title.c_str());
        UpdateStatus(state);
        SetFocus(state->tree);
        state->on_ready(hwnd, state->on_ready_context);
        return FALSE;
    }
    if (!state)
    {
        return FALSE;
    }
    switch (msg)
    {
    case WM_DESTROY:
        {
            const win32ui::UniqueImageList checks(TreeView_SetImageList(state->tree, nullptr, TVSIL_STATE));
            return TRUE;
        }
    case WM_COMMAND:
        switch (LOWORD(wparam))
        {
        case IDC_TRACE_SELECT_ALL:
        case IDOK:
            AcceptSelection(hwnd, state, LOWORD(wparam) == IDC_TRACE_SELECT_ALL);
            return TRUE;
        case IDCANCEL:
            win32ui::EndDialogWindow(hwnd, IDCANCEL);
            return TRUE;
        default:
            break;
        }
        break;
    case WM_NOTIFY:
        {
            auto* header = reinterpret_cast<NMHDR*>(lparam);
            if (header && header->code == TVN_ITEMEXPANDINGW)
            {
                auto* info = reinterpret_cast<NMTREEVIEWW*>(lparam);
                if (info->action == TVE_EXPAND)
                {
                    TraceNodeData* data = GetNodeData(state->tree, info->itemNew.hItem);
                    if (data && !data->is_value)
                    {
                        const auto key = win32ui::ToLower(data->key_path);
                        const auto values = state->values_by_key.find(key);
                        if (values == state->values_by_key.end())
                        {
                            break;
                        }
                        const auto items = state->keys.find(key);
                        const HTREEITEM item = info->itemNew.hItem;
                        if (items == state->keys.end() || std::ranges::find(items->second, item) == items->second.end())
                        {
                            break;
                        }
                        if (!EnsureValueNodes(state, item, data, values->second.values_display))
                        {
                            win32ui::EndDialogWindow(hwnd, IDABORT);
                        }
                    }
                }
            }
            if (header && header->code == TVN_ITEMCHANGEDW)
            {
                auto* change = reinterpret_cast<NMTVITEMCHANGE*>(lparam);
                if (change && (change->uChanged & TVIF_STATE) &&
                    ((change->uStateNew ^ change->uStateOld) & TVIS_STATEIMAGEMASK))
                {
                    if (!state->updating_checks)
                    {
                        TraceNodeData* data = GetNodeData(state->tree, change->hItem);
                        if (data && !data->is_value)
                        {
                            bool checked = TreeView_GetCheckState(state->tree, change->hItem) != FALSE;
                            state->updating_checks = true;
                            if (IsDlgButtonChecked(hwnd, IDC_TRACE_RECURSIVE) == BST_CHECKED)
                            {
                                win32ui::SetTreeChecksBelow(state->tree, change->hItem, checked);
                            }
                            else
                            {
                                for (HTREEITEM child = TreeView_GetChild(state->tree, change->hItem); child; child = TreeView_GetNextSibling(state->tree, child))
                                {
                                    const auto* node = GetNodeData(state->tree, child);
                                    if (node && node->is_value)
                                    {
                                        TreeView_SetCheckState(state->tree, child, checked);
                                    }
                                }
                            }
                            state->updating_checks = false;
                        }
                    }
                }
            }
            break;
        }
    case kDialogProcessEntriesMessage:
        ProcessPendingEntries(hwnd, state);
        return TRUE;
    default:
        break;
    }
    return FALSE;
}

}

INT_PTR ShowTraceDialog(HWND owner, std::wstring title, trace::Selection* selection, TraceDialogReadyCallback on_ready, void* context)
{
    TraceDialogState state;
    state.out = selection;
    state.title = std::move(title);
    state.on_ready = on_ready;
    state.on_ready_context = context;
    if (!selection)
    {
        return IDCANCEL;
    }
    return win32ui::RunProcDialog(owner, MAKEINTRESOURCEW(IDD_TRACE_SELECT), TraceDialogProc, reinterpret_cast<LPARAM>(&state));
}

void TraceDialogPostEntries(HWND dialog, std::vector<KeyValueDialogEntry> entries)
{
    auto* state = reinterpret_cast<TraceDialogState*>(GetWindowLongPtrW(dialog, DWLP_USER));
    if (!state || entries.empty())
    {
        return;
    }
    if (state->pending_entries.empty() && !PostMessageW(dialog, kDialogProcessEntriesMessage, 0, 0))
    {
        win32ui::EndDialogWindow(dialog, IDABORT);
        return;
    }
    state->pending_entries.push_back(std::move(entries));
}

void TraceDialogPostDone(HWND dialog)
{
    auto* state = reinterpret_cast<TraceDialogState*>(GetWindowLongPtrW(dialog, DWLP_USER));
    if (state)
    {
        state->loading_done = true;
        UpdateStatus(state);
    }
}

}
