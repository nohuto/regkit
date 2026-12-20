// Copyright (C) 2026 nohuto
// SPDX-License-Identifier: AGPL-3.0-or-later

#include "frame/window_impl.h"

#include "frame/commands/command_ids.h"
#include "frame/detail/control_detail.h"
#include "frame/detail/draw_detail.h"
#include "frame/detail/file_detail.h"
#include "resource.h"
#include "ui/presets.h"
#include "win32/shell_paths.h"

#include <win32ui/dialog/autocomplete.h>
#include <win32ui/dialog/edit.h>
#include <win32ui/gdi/fonts.h>
#include <win32ui/gdi/gdi_cache.h>
#include <win32ui/gdi/icon_loader.h>
#include <win32ui/list_view/list_view.h>
#include <win32ui/system/paths.h>
#include <win32ui/system/strings.h>
#include <win32ui/tab_strip/tab_strip.h>
#include <win32ui/theme/palette.h>
#include <win32ui/theme/theme.h>
#include <win32ui/theme/theme_presets.h>
#include <win32ui/toolbar/toolbar.h>
#include <win32ui/window.h>
#include <win32ui/window_metrics.h>

#include <uxtheme.h>

#include <algorithm>
#include <initializer_list>
#include <iterator>
#include <string_view>
#include <utility>

namespace regkit
{
using namespace window_detail;

namespace
{

std::wstring FindIconsBelow(std::wstring base, int levels)
{
    for (int i = 0; i < levels && !base.empty(); ++i)
    {
        std::wstring candidate = win32ui::JoinPath(base, L"assets\\icons");
        if (win32ui::IsDirectory(candidate.c_str()))
        {
            return candidate;
        }
        std::wstring parent = win32ui::ParentDirectory(base);
        if (parent == base)
        {
            break;
        }
        base = std::move(parent);
    }
    return L"";
}

std::wstring FindAssetsIconsRoot()
{
    std::wstring found = FindIconsBelow(win32ui::ModuleDirectory(), 6);
    return found.empty() ? FindIconsBelow(win32ui::FullPath(L"."), 3) : found;
}

std::wstring AssetsIconsRoot()
{
    static const std::wstring cached = FindAssetsIconsRoot();
    return cached;
}

std::wstring ResolveIconDir(std::wstring_view icon_set, bool use_light)
{
    if (win32ui::EqualsInsensitive(icon_set, kIconSetCustom))
    {
        // an empty folder would resolve icons against the current directory
        const std::wstring folder = util::GetAppDataFolder();
        if (folder.empty())
        {
            return L"";
        }
        std::wstring root = win32ui::JoinPath(folder, L"icons");
        std::wstring dark_dir = win32ui::JoinPath(root, L"dark");
        std::wstring light_dir = win32ui::JoinPath(root, L"light");
        if (win32ui::IsDirectory(dark_dir.c_str()) && win32ui::IsDirectory(light_dir.c_str()))
        {
            return use_light ? light_dir : dark_dir;
        }
        return win32ui::IsDirectory(root.c_str()) ? root : L"";
    }
    const std::wstring base = AssetsIconsRoot();
    if (!win32ui::EqualsInsensitive(icon_set, kIconSetClassic) || base.empty())
    {
        return L"";
    }
    const std::wstring dir = win32ui::JoinPath(base, kIconSetClassic);
    return win32ui::IsDirectory(dir.c_str()) ? dir : L"";
}

} // namespace

void MainWindow::Impl::ApplyThemeToChildren()
{
    menu_bar_.ApplyTheme();
    win32ui::ReapplyTheme(hwnd_);

    if (browse_.address())
    {
        win32ui::SetEditPadding(browse_.address());
    }
    if (browse_.filter())
    {
        win32ui::SetEditPadding(browse_.filter());
    }
    if (tree_header_)
    {
        SetWindowTheme(tree_header_, L"", L"");
    }
    win32ui::ApplyAutoCompleteTheme();
    DrawMenuBar(hwnd_);
}

void MainWindow::Impl::ApplySystemTheme()
{
    if (applying_theme_)
    {
        return;
    }
    applying_theme_ = true;
    ApplyThemeToChildren();
    ReloadThemeIcons();
    if (hwnd_)
    {
        InvalidateRect(hwnd_, nullptr, TRUE);
    }
    applying_theme_ = false;
}

void MainWindow::Impl::LoadThemePresets()
{
    std::wstring load_error;
    auto active = settings_.theme_preset;
    const win32ui::ThemePresetLoad load = ui::ThemePresetStore::Load(&theme_presets_, &active, &load_error);
    if (!load_error.empty())
    {
        theme_presets_.clear();
        ReportFileError(ui::ThemePresetStore::Path(), load_error);
        return;
    }
    settings_.theme_preset = std::move(active);
    if (load.save_needed)
    {
        SaveThemePresets(theme_presets_);
    }
}

bool MainWindow::Impl::SaveThemePresets(const std::vector<win32ui::ThemePreset>& presets)
{
    std::wstring error;
    if (!ui::ThemePresetStore::ExportToFile(ui::ThemePresetStore::Path(), presets, &error))
    {
        ReportFileError(ui::ThemePresetStore::Path(), L"", error.c_str());
        return false;
    }
    return true;
}

bool MainWindow::Impl::ApplyThemePresetByName(const std::wstring& name, bool persist)
{
    if (theme_presets_.empty())
    {
        LoadThemePresets();
    }
    const win32ui::ThemePreset* it = win32ui::FindThemePreset(theme_presets_, name);
    if (!it)
    {
        return false;
    }
    theme_mode_ = win32ui::ThemeMode::kCustom;
    settings_.theme_preset = it->name;
    win32ui::SetThemeMode(theme_mode_, &it->colors);
    ApplySystemTheme();
    if (persist)
    {
        SaveSettings();
    }
    return true;
}

bool MainWindow::Impl::UpdateThemePresets(const std::vector<win32ui::ThemePreset>& presets, const std::wstring& active_name)
{
    if (!SaveThemePresets(presets))
    {
        return false;
    }
    theme_presets_ = presets;
    ApplyThemePresetByName(active_name, true);
    return true;
}

void MainWindow::Impl::ApplyAlwaysOnTop()
{
    if (!hwnd_)
    {
        return;
    }
    SetWindowPos(hwnd_, settings_.always_on_top ? HWND_TOPMOST : HWND_NOTOPMOST, 0, 0, 0, 0, SWP_NOMOVE | SWP_NOSIZE);
}

void MainWindow::Impl::UpdateUIFont()
{
    win32ui::SetCustomFont(settings_.use_custom_font ? &custom_font_ : nullptr);
    const LOGFONTW lf = win32ui::UIFontLogFont(win32ui::DpiForWindow(hwnd_));
    win32ui::UniqueFont previous = std::move(owned_font_);
    owned_font_.reset(CreateFontIndirectW(&lf));
    ui_font_ = owned_font_ ? owned_font_.get() : static_cast<HFONT>(GetStockObject(DEFAULT_GUI_FONT));
    ApplyUIFontToControls();
}

void MainWindow::Impl::ApplyUIFontToControls()
{
    if (!ui_font_)
    {
        return;
    }
    ApplyFont(toolbar_, ui_font_);
    ApplyFont(browse_.address(), ui_font_);
    ApplyFont(browse_.go_button(), ui_font_);
    ApplyFont(browse_.filter(), ui_font_);
    ApplyFont(tab_, ui_font_);
    ApplyFont(tree_header_, ui_font_);
    ApplyFont(tree_close_btn_, ui_font_);
    for (const auto& tree : browse_.trees())
    {
        ApplyFont(tree->hwnd(), ui_font_);
    }
    ApplyFont(browse_.values().hwnd(), ui_font_);
    ApplyFont(history_close_btn_, ui_font_);
    ApplyFont(history_label_, ui_font_);
    ApplyFont(history_list_, ui_font_);
    ApplyFont(status_bar_, ui_font_);
    ApplyFont(search_results_list_, ui_font_);
    if (tab_)
    {
        win32ui::RefreshTabStrip(tab_);
        tab_height_ = win32ui::TabStripRowHeight(tab_);
    }
    win32ui::RefreshStatusBar(status_bar_);
    menu_bar_.ApplyTheme();
    InvalidateRect(hwnd_, nullptr, TRUE);
    if (hwnd_)
    {
        RECT rect = {};
        GetClientRect(hwnd_, &rect);
        LayoutControls(rect.right, rect.bottom);
    }
}

HICON MainWindow::Impl::ToolbarIconFor(int command, UINT dpi) const
{
    struct IconFile
    {
        int command;
        const wchar_t* file;
        int resource_id;
    };

    static constexpr IconFile kIcons[] = {
        {cmd::kRegistryLocal, L"local-registry.ico", IDI_ICON_LOCAL_REGISTRY},
        {cmd::kRegistryNetwork, L"remote-registry.ico", IDI_ICON_REMOTE_REGISTRY},
        {cmd::kRegistryOffline, L"offline-registry.ico", IDI_ICON_OFFLINE_REGISTRY},
        {cmd::kEditFind, L"search.ico", IDI_ICON_SEARCH},
        {cmd::kEditReplace, L"replace.ico", IDI_ICON_REPLACE},
        {cmd::kEditUndo, L"undo.ico", IDI_ICON_UNDO},
        {cmd::kEditRedo, L"redo.ico", IDI_ICON_REDO},
        {cmd::kEditCopy, L"copy.ico", IDI_ICON_COPY},
        {cmd::kEditPaste, L"paste.ico", IDI_ICON_PASTE},
        {cmd::kEditDelete, L"delete.ico", IDI_ICON_DELETE},
        {cmd::kViewRefresh, L"refresh.ico", IDI_ICON_REFRESH},
        {cmd::kNavBack, L"back.ico", IDI_ICON_BACK},
        {cmd::kNavForward, L"forward.ico", IDI_ICON_FORWARD},
        {cmd::kNavUp, L"up.ico", IDI_ICON_UP},
    };
    const auto found = std::ranges::find(kIcons, command, &IconFile::command);
    if (found == std::end(kIcons))
    {
        return nullptr;
    }
    const std::wstring path = icon_dir_.empty() ? std::wstring() : win32ui::JoinPath(icon_dir_, found->file);
    HICON icon = win32ui::LoadIconFromFile(path.c_str(), dpi);
    return icon ? icon : win32ui::LoadIconResource(found->resource_id + (win32ui::ThemeLightGlyphs() ? IDI_ICON_LIGHT_OFFSET : 0), dpi);
}

void MainWindow::Impl::ReloadThemeIcons()
{
    bool use_light = win32ui::ThemeLightGlyphs();
    icon_dir_ = ResolveIconDir(settings_.icon_set, use_light);
    const win32ui::RedrawScope values_redraw(browse_.values().hwnd(), RDW_INVALIDATE | RDW_ERASE);
    const win32ui::RedrawScope results_redraw(search_results_list_, RDW_INVALIDATE | RDW_ERASE);
    const win32ui::RedrawScope go_redraw(browse_.go_button(), RDW_INVALIDATE | RDW_ERASE);

    win32ui::RefreshToolbar(toolbar_);

    const UINT dpi = win32ui::DpiForWindow(hwnd_);
    const int size = win32ui::Scale(win32ui::kIconDip, dpi);
    bool complete = true;
    auto strip = [dpi, size, &complete](std::initializer_list<int> resource_ids) {
        return win32ui::CreateIconStrip(size, static_cast<int>(resource_ids.size()), [&](int index) {
            HICON icon = win32ui::LoadIconResource(resource_ids.begin()[index], dpi);
            if (!icon)
            {
                complete = false;
            }
            return icon;
        });
    };

    // replacing the image list makes even hidden trees remeasure their items
    int width = 0;
    int height = 0;
    if (!tree_images_ || !tree_images_complete_ || !ImageList_GetIconSize(tree_images_.get(), &width, &height) || width != size || height != size)
    {
        const win32ui::RedrawScope tree_redraw(browse_.tree().hwnd(), RDW_INVALIDATE | RDW_ERASE);
        auto images = strip({IDI_ICON_FOLDER, IDI_ICON_SYMLINK, IDI_ICON_DATABASE, IDI_ICON_FOLDER_SIM, IDI_ICON_FOLDER_DENIED, IDI_ICON_DATABASE_DENIED, IDI_ICON_FOLDER_VOLATILE, IDI_ICON_ROOT_KEYS, IDI_APPICON, IDI_ICON_TREE_LOCAL_REGISTRY, IDI_ICON_TREE_REMOTE_REGISTRY, IDI_ICON_TREE_OFFLINE_REGISTRY});
        for (const auto& tree : browse_.trees())
        {
            tree->SetImageList(images.get());
        }
        tree_images_ = std::move(images);
        tree_images_complete_ = complete;
    }

    auto images = strip({IDI_ICON_FOLDER, IDI_ICON_SYMLINK, IDI_ICON_DATABASE, IDI_ICON_FOLDER_SIM, IDI_ICON_FOLDER_DENIED, IDI_ICON_DATABASE_DENIED, IDI_ICON_FOLDER_VOLATILE, IDI_ICON_TEXT, IDI_ICON_BINARY, IDI_ICON_TRACE});
    if (browse_.values().hwnd())
    {
        browse_.values().SetImageList(images.get());
    }
    if (search_results_list_)
    {
        ListView_SetImageList(search_results_list_, images.get(), LVSIL_SMALL);
    }
    list_images_ = std::move(images);

    address_go_icon_.reset(win32ui::LoadIconResource(use_light ? IDI_ICON_LIGHT_GO : IDI_ICON_DARK_GO, dpi));
    for (HWND list : {browse_.values().hwnd(), history_list_, search_results_list_})
    {
        if (list)
        {
            win32ui::RefreshListView(list);
        }
    }
}

LRESULT CALLBACK MainWindow::Impl::CloseButtonProc(HWND hwnd, UINT message, WPARAM wparam, LPARAM lparam, UINT_PTR, DWORD_PTR ref_data)
{
    auto* self = reinterpret_cast<MainWindow::Impl*>(ref_data);
    if (message == WM_MOUSEMOVE && self->hot_close_button_ != hwnd)
    {
        self->hot_close_button_ = hwnd;
        TRACKMOUSEEVENT track = {sizeof(track), TME_LEAVE, hwnd, 0};
        TrackMouseEvent(&track);
        InvalidateRect(hwnd, nullptr, FALSE);
    }
    else if (message == WM_MOUSELEAVE && self->hot_close_button_ == hwnd)
    {
        self->hot_close_button_ = nullptr;
        InvalidateRect(hwnd, nullptr, FALSE);
    }
    return DefSubclassProc(hwnd, message, wparam, lparam);
}

void MainWindow::Impl::DrawPanelButton(const DRAWITEMSTRUCT* info)
{
    const win32ui::ThemeColors& colors = win32ui::CurrentThemeColors();
    HDC hdc = info->hDC;
    const RECT& rect = info->rcItem;
    const bool header = info->CtlID == kTreeHeaderCloseId || info->CtlID == kHistoryHeaderCloseId;
    const bool pressed = (info->itemState & ODS_SELECTED) != 0;
    const bool glyph = info->CtlID != kAddressGoId;
    COLORREF fill = header ? colors.header : colors.surface;
    COLORREF mark = colors.muted_text;
    if (pressed)
    {
        fill = glyph ? colors.selection : colors.hover;
        mark = colors.selection_text;
    }
    else if (glyph && info->hwndItem == hot_close_button_)
    {
        fill = colors.hover;
        mark = colors.text;
    }
    FillRect(hdc, &rect, win32ui::CachedBrush(fill));
    const UINT dpi = win32ui::DpiForWindow(info->hwndItem);
    if (!header)
    {
        HPEN old_pen = reinterpret_cast<HPEN>(SelectObject(hdc, win32ui::CachedPen(colors.border)));
        const POINT border[] = {{rect.left, rect.top + 3}, {rect.left, rect.bottom - 3}};
        Polyline(hdc, border, 2);
        SelectObject(hdc, old_pen);
    }
    if (glyph)
    {
        win32ui::DrawCloseGlyph(hdc, rect, mark, dpi);
        return;
    }
    const int icon_size = win32ui::Scale(win32ui::kIconDip, dpi);
    const int icon_x = rect.left + (rect.right - rect.left - icon_size) / 2;
    const int icon_y = rect.top + (rect.bottom - rect.top - icon_size) / 2;
    if (info->itemState & ODS_DISABLED)
    {
        DrawState(hdc, nullptr, nullptr, reinterpret_cast<LPARAM>(address_go_icon_.get()), 0, icon_x, icon_y, icon_size, icon_size, DST_ICON | DSS_DISABLED);
    }
    else
    {
        DrawIconEx(hdc, icon_x, icon_y, address_go_icon_.get(), icon_size, icon_size, 0, nullptr, DI_NORMAL);
    }
}

} // namespace regkit
