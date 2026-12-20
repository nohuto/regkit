// Copyright (C) 2026 nohuto
// SPDX-License-Identifier: AGPL-3.0-or-later

#include "frame/window_impl.h"

#include "frame/detail/control_detail.h"
#include "frame/detail/draw_detail.h"
#include "registry/registry_path.h"

#include <win32ui/system/strings.h>
#include <win32ui/window_metrics.h>
#include <win32ui/window_placement.h>

#include <climits>

namespace regkit
{
using namespace window_detail;

namespace
{

bool IsAncestorItem(HWND tree, HTREEITEM candidate, HTREEITEM item)
{
    for (HTREEITEM parent = TreeView_GetParent(tree, item); parent; parent = TreeView_GetParent(tree, parent))
    {
        if (parent == candidate)
        {
            return true;
        }
    }
    return false;
}

std::wstring KernelName(const RegistryNode& node)
{
    KeyDetails details;
    return RegistryStore::QueryKeyDetails(node, &details) ? details.native.native_name : std::wstring();
}

std::wstring NativePath(const RegistryNode& node)
{
    return node.view ? std::wstring() : registry_path::BuildNative(node);
}

} // namespace

void MainWindow::Impl::RefreshMatchingTreeNodes(HTREEITEM selected)
{
    HWND tree = browse_.tree().hwnd();
    if (tree && !selected)
    {
        selected = TreeView_GetSelection(tree);
    }
    const RegistryNode* target = selected ? browse_.tree().NodeFromItem(selected) : nullptr;
    if (!target)
    {
        return;
    }
    const std::wstring native = NativePath(*target);
    const std::wstring kernel = KernelName(*target);
    if (native.empty() && kernel.empty())
    {
        return;
    }
    const std::wstring wanted = win32ui::TreeItemText(tree, selected);
    if (wanted.empty())
    {
        return;
    }

    std::vector<std::pair<int, HTREEITEM>> matches;
    std::vector<std::pair<int, HTREEITEM>> pending;
    if (HTREEITEM root = TreeView_GetRoot(tree))
    {
        pending.emplace_back(0, root);
    }
    while (!pending.empty())
    {
        const int depth = pending.back().first;
        HTREEITEM item = pending.back().second;
        pending.pop_back();
        for (HTREEITEM child = TreeView_GetChild(tree, item); child; child = TreeView_GetNextSibling(tree, child))
        {
            pending.emplace_back(depth + 1, child);
        }
        const RegistryNode* node = browse_.tree().NodeFromItem(item);
        if (item == selected || !node || !node->children_loaded || IsAncestorItem(tree, item, selected))
        {
            continue;
        }
        const std::wstring path = NativePath(*node);
        if ((!path.empty() && (win32ui::EqualsInsensitive(path, native) || win32ui::EqualsInsensitive(path, kernel))) ||
            (!kernel.empty() && win32ui::EqualsInsensitive(win32ui::TreeItemText(tree, item), wanted) && win32ui::EqualsInsensitive(KernelName(*node), kernel)))
        {
            matches.emplace_back(depth, item);
        }
    }

    if (matches.empty())
    {
        return;
    }
    std::sort(matches.begin(), matches.end(), [](const std::pair<int, HTREEITEM>& left, const std::pair<int, HTREEITEM>& right) {
        return left.first > right.first;
    });
    HTREEITEM first_visible = TreeView_GetFirstVisible(tree);
    browse_.tree().SuspendRedraw();
    for (const auto& match : matches)
    {
        RefreshTreeItem(match.second);
    }
    if (first_visible)
    {
        TreeView_SelectSetFirstVisible(tree, first_visible);
    }
    browse_.tree().ResumeRedraw();
}

void MainWindow::Impl::RefreshTreeSelection()
{
    // other tab trees resync when shown
    RegistryStore::NoteKeyChange();
    if (!browse_.tree().hwnd())
    {
        return;
    }
    HTREEITEM selected = TreeView_GetSelection(browse_.tree().hwnd());
    RefreshTreeItem(selected);
    RefreshMatchingTreeNodes(selected);
}

void MainWindow::Impl::RefreshTreeItem(HTREEITEM item)
{
    if (!browse_.tree().hwnd() || !item)
    {
        return;
    }
    browse_.tree().SuspendRedraw();
    browse_.tree().Resync(item);
    browse_.tree().ResumeRedraw();
    MarkTreeStateDirty();
}

void MainWindow::Impl::RefreshWholeTree()
{
    if (browse_.tree().hwnd())
    {
        // sample before resync so changes during it mark the tree stale
        const uint64_t revision = RegistryStore::KeyRevision();
        RefreshTreeItem(TreeView_GetRoot(browse_.tree().hwnd()));
        browse_.tree().synced_revision = revision;
    }
}

void MainWindow::Impl::UpdateSimulatedChain(HTREEITEM item)
{
    if (!browse_.tree().hwnd() || !item)
    {
        return;
    }
    while (item)
    {
        RegistryNode* node = browse_.tree().NodeFromItem(item);
        if (node && node->simulated)
        {
            KeyInfo info = {};
            if (RegistryStore::QueryKeyInfo(*node, &info))
            {
                node->simulated = false;
                int icon = KeyIconIndex(*node);
                TVITEMW tvi = {};
                tvi.mask = TVIF_IMAGE | TVIF_SELECTEDIMAGE;
                tvi.hItem = item;
                tvi.iImage = icon;
                tvi.iSelectedImage = icon;
                TreeView_SetItem(browse_.tree().hwnd(), &tvi);
            }
        }
        item = TreeView_GetParent(browse_.tree().hwnd(), item);
    }
}

void MainWindow::Impl::CaptureTreeState(const RegistryTree& tree, std::wstring* selected_path, std::vector<std::wstring>* expanded_paths)
{
    selected_path->clear();
    if (expanded_paths)
    {
        expanded_paths->clear();
    }
    const HWND hwnd = tree.hwnd();
    if (!hwnd)
    {
        return;
    }
    RegistryNode* node = tree.current_node();
    if (!node)
    {
        node = tree.NodeFromItem(TreeView_GetSelection(hwnd));
    }
    if (node)
    {
        *selected_path = registry_path::Build(*node);
    }
    if (!expanded_paths)
    {
        return;
    }
    std::function<void(HTREEITEM)> walk = [&](HTREEITEM item) {
        for (; item; item = TreeView_GetNextSibling(hwnd, item))
        {
            TVITEMW tvi = {};
            tvi.hItem = item;
            tvi.mask = TVIF_STATE | TVIF_PARAM;
            tvi.stateMask = TVIS_EXPANDED;
            if (!TreeView_GetItem(hwnd, &tvi) || !(tvi.state & TVIS_EXPANDED))
            {
                continue;
            }
            if (const auto* node = reinterpret_cast<const RegistryNode*>(tvi.lParam))
            {
                expanded_paths->push_back(registry_path::Build(*node));
            }
            walk(TreeView_GetChild(hwnd, item));
        }
    };
    walk(TreeView_GetRoot(hwnd));
}

// global state belongs to the plain local tab opened without saved tabs
void MainWindow::Impl::RestoreTreeState(workspace::TreeState state)
{
    const int local = FindLocalRegistryTabIndex();
    if (local < 0 || !browse_.tree().hwnd())
    {
        return;
    }
    TabEntry& entry = tabs_[static_cast<size_t>(local)];
    if (!entry.selected_path.empty() || !entry.expanded_paths.empty())
    {
        return;
    }
    state.Normalize();
    if (local != TabCtrl_GetCurSel(tab_))
    {
        entry.selected_path = std::move(state.selected_path);
        entry.expanded_paths = std::move(state.expanded_paths);
        return;
    }
    ExpandTreePaths(state.expanded_paths);
    if (!state.selected_path.empty())
    {
        SelectTreePath(state.selected_path);
    }
}

void MainWindow::Impl::ApplySavedWindowPlacement()
{
    const UINT dpi = win32ui::DpiForWindow(hwnd_);
    const UINT saved_dpi = static_cast<UINT>(std::max(settings_.window_dpi, 0));
    const int width = std::max(settings_.window_width, win32ui::Scale(640, saved_dpi));
    const int height = std::max(settings_.window_height, win32ui::Scale(480, saved_dpi));
    if (saved_dpi == 0 || settings_.window_width <= 0 || settings_.window_height <= 0 || settings_.window_x > INT_MAX - width || settings_.window_y > INT_MAX - height)
    {
        SetWindowPos(hwnd_, nullptr, 0, 0, win32ui::Scale(1200, dpi), win32ui::Scale(800, dpi), SWP_NOMOVE | SWP_NOZORDER | SWP_NOACTIVATE);
        return;
    }
    // saved in workspace coordinates, as GetWindowPlacement reports them
    const RECT saved = {settings_.window_x, settings_.window_y, settings_.window_x + width, settings_.window_y + height};
    win32ui::RestoreNormalRect(hwnd_, &saved, saved_dpi, {1200, 800});
}

HTREEITEM MainWindow::Impl::FindTreeItem(const std::wstring& path, bool refresh_missing, const std::wstring* raw_subkey)
{
    HWND tree = browse_.tree().hwnd();
    if (!tree)
    {
        return nullptr;
    }
    std::vector<std::wstring> parts = BuildVisibleTreePathParts(path);
    if (parts.empty())
    {
        return nullptr;
    }
    HTREEITEM current = TreeView_GetRoot(tree);
    for (const auto& part : parts)
    {
        TreeView_Expand(tree, current, TVE_EXPAND);
        auto find_child = [&] {
            if (!raw_subkey || part.find(registry_path::kNullSymbol) == std::wstring::npos || !browse_.tree().NodeFromItem(current))
            {
                return FindChildByText(tree, current, part);
            }
            for (auto child = TreeView_GetChild(tree, current); child; child = TreeView_GetNextSibling(tree, child))
            {
                const auto* node = browse_.tree().NodeFromItem(child);
                if (node && registry_path::HasComponentPrefix(*raw_subkey, node->subkey))
                {
                    return child;
                }
            }
            return HTREEITEM{};
        };
        HTREEITEM child = find_child();
        if (!child && refresh_missing)
        {
            RefreshTreeItem(current);
            child = find_child();
        }
        if (!child)
        {
            return nullptr;
        }
        current = child;
    }
    return current;
}

void MainWindow::Impl::ExpandTreePaths(const std::vector<std::wstring>& paths)
{
    HWND tree = browse_.tree().hwnd();
    if (!tree || paths.empty())
    {
        return;
    }
    std::unordered_set<std::wstring> wanted;
    wanted.reserve(paths.size());
    for (const auto& path : paths)
    {
        std::wstring lower = win32ui::ToLower(path);
        while (!lower.empty() && wanted.insert(lower).second)
        {
            const size_t separator = lower.rfind(L'\\');
            if (separator == std::wstring::npos)
            {
                break;
            }
            lower.resize(separator);
        }
    }
    if (wanted.empty())
    {
        return;
    }
    std::vector<HTREEITEM> pending;
    if (HTREEITEM root = TreeView_GetRoot(tree))
    {
        pending.push_back(root);
    }
    while (!pending.empty())
    {
        HTREEITEM item = pending.back();
        pending.pop_back();
        RegistryNode* node = browse_.tree().NodeFromItem(item);
        if (node && wanted.find(win32ui::ToLower(registry_path::Build(*node))) == wanted.end())
        {
            continue;
        }
        TreeView_Expand(tree, item, TVE_EXPAND);
        for (HTREEITEM child = TreeView_GetChild(tree, item); child; child = TreeView_GetNextSibling(tree, child))
        {
            pending.push_back(child);
        }
    }
}

void MainWindow::Impl::MarkTreeStateDirty()
{
    if (!settings_.save_tree_state || !hwnd_ || !browse_.tree().hwnd() || !IsWindow(browse_.tree().hwnd()))
    {
        return;
    }
    SetTimer(hwnd_, kTreeStateTimerId, 400, nullptr);
}

void MainWindow::Impl::CaptureTreeStateNow()
{
    workspace::TreeState state;
    if (CaptureLocalTreeState(&state, true))
    {
        tree_state_saver_.Submit(std::move(state));
    }
}

// shown_only skips hidden local tabs because their state cannot change
bool MainWindow::Impl::CaptureLocalTreeState(workspace::TreeState* state, bool shown_only) const
{
    const int local = FindLocalRegistryTabIndex();
    if (!settings_.save_tree_state || startup_tree_restore_pending_ || local < 0 || (shown_only && local != TabCtrl_GetCurSel(tab_)))
    {
        return false;
    }
    const TabEntry& entry = tabs_[static_cast<size_t>(local)];
    if (entry.tree && IsWindow(entry.tree->hwnd()))
    {
        CaptureTreeState(*entry.tree, &state->selected_path, &state->expanded_paths);
        return true;
    }
    state->selected_path = entry.selected_path;
    state->expanded_paths = entry.expanded_paths;
    return true;
}

} // namespace regkit
