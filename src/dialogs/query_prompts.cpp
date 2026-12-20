// Copyright (C) 2026 nohuto
// SPDX-License-Identifier: AGPL-3.0-or-later

#include "dialogs/query_prompts.h"

#include "browse/key_tree.h"
#include "registry/registry_path.h"
#include "registry/registry_store.h"
#include "registry/value_format.h"
#include "resource.h"
#include "ui/feedback.h"
#include "win32/translation.h"

#include <win32ui/dialog/check_list.h>
#include <win32ui/dialog/dialog_layout.h>
#include <win32ui/dialog/dialog_metrics.h>
#include <win32ui/dialog/dialog_window.h>
#include <win32ui/window_metrics.h>

#include <commctrl.h>

#include <algorithm>
#include <utility>
#include <vector>

namespace regkit::query_prompts
{

namespace
{

bool RequireOneType(HWND dialog, const std::vector<size_t>& checked)
{
    if (checked.empty())
    {
        ui::ShowWarning(dialog, util::Tr(L"Select at least one data type."));
        return false;
    }
    return true;
}

} // namespace

bool ShowDataTypes(HWND owner, std::vector<DWORD>* types)
{
    if (!types)
    {
        return false;
    }
    constexpr DWORD kFlags[] = {0, 0x20000, 0x40000};
    const auto base_types = value_format::TypeLabels();
    std::vector<DWORD> items;
    std::vector<std::wstring> labels;
    std::vector<size_t> checked;
    for (const DWORD flag : kFlags)
    {
        for (const auto& entry : base_types)
        {
            const DWORD type = flag | entry.type;
            if (std::ranges::find(*types, type) != types->end())
            {
                checked.push_back(items.size());
            }
            items.push_back(type);
            labels.push_back(value_format::TypeName(type));
        }
    }
    if (types->empty())
    {
        checked.push_back(items.size());
    }
    labels.emplace_back(util::Tr(L"Any type (including unlisted types)"));
    if (!ui::ReportUnlessCancelled(owner, win32ui::PickChecks(owner, {.title = util::Tr(L"Data Types"), .labels = labels, .accept = RequireOneType}, &checked)))
    {
        return false;
    }
    types->clear();
    if (std::ranges::find(checked, items.size()) != checked.end())
    {
        return true;
    }
    for (const size_t index : checked)
    {
        types->push_back(items[index]);
    }
    return true;
}

namespace
{

struct BrowseKeyState
{
    RegistryTree tree;
    RegistryNode selected;
};

void LayoutBrowseKey(HWND dialog, int width, int height, const win32ui::FontSet& fonts)
{
    const auto px = [&fonts](int dip) { return win32ui::Scale(dip, fonts.dpi()); };
    const int margin = px(win32ui::metrics::kDialogContentMargin);
    const int button_h = px(fonts.Grow(win32ui::metrics::kButtonHeight));
    const int right_margin = px(win32ui::metrics::kDialogButtonRightMargin);
    const int bottom_y = height - px(win32ui::metrics::kDialogButtonBottomMargin) - button_h;
    win32ui::Place(GetDlgItem(dialog, IDC_BROWSE_KEY_TREE), margin, margin, width - margin * 2, std::max(0, bottom_y - px(win32ui::metrics::kBlockGap) - margin));
    const int buttons_w = win32ui::PlaceButtonRow({GetDlgItem(dialog, IDOK), GetDlgItem(dialog, IDCANCEL)}, width - right_margin, bottom_y, px(win32ui::metrics::kButtonMinWidth), button_h, px(win32ui::metrics::kButtonGap));
    win32ui::GrowDialogWidth(dialog, margin + buttons_w + right_margin);
}

INT_PTR CALLBACK BrowseKeyProc(HWND dialog, UINT message, WPARAM wparam, LPARAM lparam)
{
    auto* state = reinterpret_cast<BrowseKeyState*>(GetWindowLongPtrW(dialog, DWLP_USER));
    if (message == WM_INITDIALOG)
    {
        state = reinterpret_cast<BrowseKeyState*>(lparam);
        SetWindowLongPtrW(dialog, DWLP_USER, lparam);
        const int size = win32ui::Scale(420, win32ui::WindowDpi(dialog));
        SetWindowPos(dialog, nullptr, 0, 0, size, size, SWP_NOMOVE | SWP_NOZORDER | SWP_NOACTIVATE);
        state->tree.Create(dialog, GetModuleHandleW(nullptr), IDC_BROWSE_KEY_TREE, false);
        state->tree.PopulateRoots(state->tree.roots());
        // tree precedes template buttons in tab order
        HWND tree = state->tree.hwnd();
        SetWindowLongPtrW(tree, GWL_STYLE, GetWindowLongPtrW(tree, GWL_STYLE) | WS_TABSTOP);
        SetWindowPos(tree, HWND_TOP, 0, 0, 0, 0, SWP_NOMOVE | SWP_NOSIZE | SWP_NOACTIVATE);
        ShowWindow(tree, SW_SHOW);
        return TRUE;
    }
    if (!state)
    {
        return FALSE;
    }
    if (message == WM_COMMAND && LOWORD(wparam) == IDOK)
    {
        if (!state->selected.root)
        {
            ui::ShowWarning(dialog, util::Tr(L"Select a key."));
        }
        else
        {
            win32ui::EndDialogWindow(dialog, IDOK);
        }
        return TRUE;
    }
    if (message != WM_NOTIFY)
    {
        return FALSE;
    }
    const auto* header = reinterpret_cast<NMHDR*>(lparam);
    if (header->hwndFrom != state->tree.hwnd())
    {
        return FALSE;
    }
    switch (header->code)
    {
    case TVN_ITEMEXPANDINGW:
        state->tree.OnItemExpanding(reinterpret_cast<NMTREEVIEWW*>(lparam));
        return TRUE;
    case TVN_GETDISPINFOW:
        state->tree.OnGetDispInfo(reinterpret_cast<NMTVDISPINFOW*>(lparam));
        return TRUE;
    case TVN_SELCHANGEDW:
        {
            const RegistryNode* node = state->tree.OnSelectionChanged(reinterpret_cast<NMTREEVIEWW*>(lparam));
            state->selected = node ? *node : RegistryNode{};
            return TRUE;
        }
    default:
        return FALSE;
    }
}

} // namespace

bool ShowRegistryKey(HWND owner, std::wstring* selected_path)
{
    RegistryNode selected;
    if (!selected_path || !ShowRegistryKey(owner, &selected, RegistryStore::DefaultRoots()))
    {
        return false;
    }
    *selected_path = registry_path::Build(selected);
    return true;
}

bool ShowRegistryKey(HWND owner, RegistryNode* selected, const std::vector<RegistryRootEntry>& roots)
{
    BrowseKeyState state;
    state.tree.roots() = roots;
    if (win32ui::RunProcDialog(owner, MAKEINTRESOURCEW(IDD_BROWSE_KEY), BrowseKeyProc, reinterpret_cast<LPARAM>(&state), LayoutBrowseKey) != IDOK)
    {
        return false;
    }
    *selected = std::move(state.selected);
    return true;
}

} // namespace regkit::query_prompts
