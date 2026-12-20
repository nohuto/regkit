// Copyright (C) 2026 nohuto
// SPDX-License-Identifier: AGPL-3.0-or-later

#pragma once

#include "browse/value_table.h"
#include "frame/commands/command_ids.h"
#include "frame/detail/control_detail.h"
#include "frame/detail/file_detail.h"
#include "frame/window/shortcut_bindings.h"
#include "registry/registry_store.h"
#include "registry/registry_value.h"
#include "win32/translation.h"
#include "workspace/favorites.h"
#include "workspace/settings.h"

#include <win32ui/list_view/list_view.h>

#include <windows.h>
#include <commctrl.h>

#include <string>
#include <vector>

namespace regkit::command_detail
{

using window_detail::ChildNode;
using window_detail::FindChildByText;
using window_detail::kIconSetClassic;
using window_detail::kIconSetCustom;
using window_detail::kIconSetPhosphor;
using window_detail::LeafName;
using window_detail::MakeValueListRow;
using workspace::FavoritesStore;

constexpr wchar_t kHelpUrl[] = L"https://noverse.dev/docs/regkit/overview/";
constexpr wchar_t kDiscordUrl[] = L"https://discord.noverse.dev";

struct PaneToggle
{
    int command;
    bool workspace::Settings::* shown;
};

constexpr PaneToggle kPaneToggles[] = {
    {cmd::kViewToolbar, &workspace::Settings::show_toolbar},
    {cmd::kViewAddressBar, &workspace::Settings::show_address_bar},
    {cmd::kViewFilterBar, &workspace::Settings::show_filter_bar},
    {cmd::kViewTabControl, &workspace::Settings::show_tab_control},
    {cmd::kViewKeyTree, &workspace::Settings::show_tree},
    {cmd::kViewHistory, &workspace::Settings::show_history},
    {cmd::kViewStatusBar, &workspace::Settings::show_status_bar},
};

inline bool AppendSubmenu(HMENU menu, HMENU submenu, const wchar_t* text, UINT flags = 0)
{
    if (!submenu)
    {
        return false;
    }
    if (!AppendMenuW(menu, MF_POPUP | flags, reinterpret_cast<UINT_PTR>(submenu), text))
    {
        DestroyMenu(submenu);
        return false;
    }
    return true;
}

inline HMENU BuildCopyKeyPathMenu(bool powershell_drive)
{
    HMENU menu = CreatePopupMenu();
    AppendMenuW(menu, MF_STRING, cmd::kEditCopyKeyPathAbbrev, util::Tr(L"&Abbreviated (HKLM)"));
    AppendMenuW(menu, MF_STRING, cmd::kEditCopyKeyPathRegEdit, util::Tr(L"RegEdit Address &Bar"));
    AppendMenuW(menu, MF_STRING, cmd::kEditCopyKeyPathRegFile, util::Tr(L".reg &File Header"));
    AppendMenuW(menu, MF_STRING | (powershell_drive ? 0 : MF_GRAYED), cmd::kEditCopyKeyPathPowerShell, util::Tr(L"PowerShell &Drive"));
    AppendMenuW(menu, MF_STRING, cmd::kEditCopyKeyPathPowerShellProvider, util::Tr(L"&PowerShell Provider"));
    AppendMenuW(menu, MF_STRING, cmd::kEditCopyKeyPathEscaped, util::Tr(L"&Escaped Backslashes"));
    AppendMenuW(menu, MF_STRING, cmd::kEditCopyKeyPathNative, util::Tr(L"&Native"));
    AppendMenuW(menu, MF_STRING, cmd::kEditCopyKeyPathNativeResolved, util::Tr(L"Native (&Resolved)"));
    return menu;
}

inline HMENU BuildNewMenu(bool values_only = false)
{
    HMENU menu = CreatePopupMenu();
    if (!values_only)
    {
        frame::AppendCommand(menu, MF_STRING, cmd::kNewKey, util::Tr(L"&Key"));
        AppendMenuW(menu, MF_STRING, cmd::kNewVolatileKey, util::Tr(L"&Volatile Key"));
        AppendMenuW(menu, MF_SEPARATOR, 0, nullptr);
    }
    AppendMenuW(menu, MF_STRING, cmd::kNewString, util::Tr(L"&String Value"));
    AppendMenuW(menu, MF_STRING, cmd::kNewBinary, util::Tr(L"&Binary Value"));
    AppendMenuW(menu, MF_STRING, cmd::kNewDword, util::Tr(L"&DWORD (32-bit) Value"));
    AppendMenuW(menu, MF_STRING, cmd::kNewQword, util::Tr(L"&QWORD (64-bit) Value"));
    AppendMenuW(menu, MF_STRING, cmd::kNewMultiString, util::Tr(L"&Multi-String Value"));
    AppendMenuW(menu, MF_STRING, cmd::kNewExpandString, util::Tr(L"&Expandable String Value"));
    if (!values_only)
    {
        AppendMenuW(menu, MF_SEPARATOR, 0, nullptr);
        AppendMenuW(menu, MF_STRING, cmd::kNewSymbolicLink, util::Tr(L"Symbolic &Link"));
    }
    return menu;
}

inline const ListRow* SelectedValueRow(const ValueList& list)
{
    if (!list.hwnd())
    {
        return nullptr;
    }
    return list.RowAt(ListView_GetNextItem(list.hwnd(), -1, LVNI_SELECTED));
}

// valid until the list rows change, a modal loop can reload them
inline std::vector<const ListRow*> SelectedListRows(const ValueList& list)
{
    const std::vector<int> indices = win32ui::SelectedListItems(list.hwnd());
    std::vector<const ListRow*> rows;
    rows.reserve(indices.size());
    for (const int index : indices)
    {
        if (const ListRow* row = list.RowAt(index))
        {
            rows.push_back(row);
        }
    }
    return rows;
}

// absent tells a missing value from a failed read, an unset default reads as an empty REG_SZ
inline bool GetValueEntry(const RegistryNode& node, const std::wstring& name, RegistryValue* out, bool* absent = nullptr)
{
    bool missing = false;
    if (RegistryStore::QueryValue(node, name, out, &missing))
    {
        return true;
    }
    if (!missing)
    {
        return false;
    }
    if (absent)
    {
        *absent = true;
    }
    if (!out || !name.empty())
    {
        return false;
    }
    out->name.clear();
    out->type = REG_SZ;
    out->data.clear();
    return true;
}

} // namespace regkit::command_detail
