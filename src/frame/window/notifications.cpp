// Copyright (C) 2026 nohuto
// SPDX-License-Identifier: AGPL-3.0-or-later

#include "frame/window_impl.h"

#include "frame/commands/command_ids.h"
#include "frame/detail/control_detail.h"
#include "frame/detail/draw_detail.h"
#include "registry/key_algorithms.h"
#include "registry/registry_path.h"
#include "registry/value_format.h"
#include "ui/feedback.h"
#include "win32/translation.h"

#include <win32ui/dialog/edit.h>
#include <win32ui/dialog/tooltip.h>
#include <win32ui/system/strings.h>
#include <win32ui/theme/palette.h>
#include <win32ui/theme/theme.h>
#include <win32ui/window.h>
#include <win32ui/window_metrics.h>

#include <strsafe.h>

#include <utility>

namespace regkit
{
using namespace window_detail;

namespace
{

bool KeyNameExists(const RegistryNode& parent, const std::wstring& name)
{
    KeyInfo info = {};
    return RegistryStore::QueryKeyInfo(ChildNode(parent, name), &info);
}

std::wstring DecodeEditName(const wchar_t* text)
{
    std::wstring name;
    for (const wchar_t* ch = text; *ch; ++ch)
    {
        if (*ch == registry_path::kNullSymbol && (ch[1] == L'0' || ch[1] == registry_path::kNullSymbol))
        {
            ++ch;
            name += *ch == L'0' ? L'\0' : *ch;
        }
        else
        {
            name += *ch;
        }
    }
    return name;
}

void ReportNameTaken(HWND owner, const wchar_t* message, const wchar_t* title, const std::wstring& name)
{
    ui::PromptKeyChoice(owner, message, registry_path::DisplayName(name), title, L"", L"", util::Tr(L"OK"));
}

std::wstring HistoryActionText(const HistoryEntry& entry)
{
    return entry.backup_mode ? entry.action + L" (" + util::Tr(L"Backup/restore mode") + L")" : entry.action;
}

void CopyCell(wchar_t* buffer, int capacity, const std::wstring& text)
{
    const HRESULT result = StringCchCopyW(buffer, capacity, text.c_str());
    if (FAILED(result) && result != STRSAFE_E_INSUFFICIENT_BUFFER)
    {
        buffer[0] = L'\0';
    }
}

} // namespace

LRESULT MainWindow::Impl::HandleNotification(LPARAM lparam)
{
    auto* header = reinterpret_cast<NMHDR*>(lparam);
    if (!header)
    {
        return 0;
    }
    if (header->code == NM_SETFOCUS)
    {
        UpdateToolbarStates();
    }
    if (LRESULT toolbar_result = 0; win32ui::ToolbarNotify(header, &toolbar_result))
    {
        return toolbar_result;
    }
    if (header->code == TTN_SHOW)
    {
        return HandleTooltipNotification(header);
    }
    if (header->hwndFrom == tab_)
    {
        return HandleTabNotification(header);
    }
    if (header->hwndFrom == browse_.tree().hwnd() || header->hwndFrom == regedit_compat_tree_.hwnd())
    {
        return HandleTreeNotification(header, lparam);
    }
    if (header->code == NM_CUSTOMDRAW && (header->hwndFrom == browse_.values().hwnd() || header->hwndFrom == history_list_))
    {
        auto* draw = reinterpret_cast<NMLVCUSTOMDRAW*>(lparam);
        const DWORD stage = draw->nmcd.dwDrawStage;
        if (stage == CDDS_ITEMPREPAINT)
        {
            draw->nmcd.uItemState &= ~CDIS_FOCUS;
        }
        return win32ui::DrawListGrid(header->hwndFrom, draw, stage == CDDS_PREPAINT ? CDRF_NOTIFYITEMDRAW : CDRF_DODEFAULT);
    }
    if (header->hwndFrom == browse_.values().hwnd())
    {
        return HandleValueNotification(header, lparam);
    }
    if (header->hwndFrom == history_list_)
    {
        return HandleHistoryNotification(header, lparam);
    }
    if (header->hwndFrom == search_results_list_)
    {
        return HandleSearchNotification(header, lparam);
    }
    return 0;
}

namespace
{

std::wstring SearchCellFieldText(const search::Result& result, int subitem)
{
    switch (subitem)
    {
    case 0:
        return result.key_path;
    case 1:
        return registry_path::DisplayName(search::DisplayName(result));
    case 2:
        return search::TypeText(result);
    case 3:
        return result.data_state == search::DataState::kNotLoaded ? util::Tr(L"Unknown") : result.data_text;
    case 4:
        return search::IsKeyRow(result) || result.kind == search::ResultKind::kTraceValue
                   ? std::wstring()
                   : std::to_wstring(result.data_size);
    case 5:
        return FormatFileTime(result.modified);
    default:
        return std::wstring();
    }
}

} // namespace

std::wstring MainWindow::Impl::ListCellFieldText(HWND list, int item, int subitem)
{
    if (list == browse_.values().hwnd())
    {
        const ListRow* row = browse_.values().RowAt(item);
        return row ? ValueRowFieldText(*row, subitem) : std::wstring();
    }
    if (list == search_results_list_)
    {
        const SearchTab* tab = ShownSearchTab();
        if (tab && tab->is_compare)
        {
            if (item < 0 || static_cast<size_t>(item) >= tab->compare_rows.size())
            {
                return std::wstring();
            }
            const search::compare::Row& row = tab->compare_rows[static_cast<size_t>(item)];
            switch (subitem)
            {
            case 0:
                return row.key_path;
            case 1:
                return row.is_key ? std::wstring(util::Tr(L"(Key)"))
                                  : (row.value_name.empty() ? std::wstring(util::Tr(L"(Default)")) : registry_path::DisplayName(row.value_name));
            case 2:
                return row.first_text;
            case 3:
                return row.second_text;
            case 4:
                return row.matches ? std::wstring(util::Tr(L"Same")) : std::wstring(util::Tr(L"Different"));
            default:
                return std::wstring();
            }
        }
        if (!tab || item < 0 || static_cast<size_t>(item) >= tab->results.size())
        {
            return std::wstring();
        }
        const search::Result& result = tab->results[static_cast<size_t>(item)];
        return subitem == 6 ? search::SourceText(result, tab->sources) : SearchCellFieldText(result, subitem);
    }
    if (list == history_list_)
    {
        const auto& entries = change_history_.entries();
        if (item < 0 || static_cast<size_t>(item) >= entries.size())
        {
            return std::wstring();
        }
        const HistoryEntry& entry = entries[static_cast<size_t>(item)];
        switch (subitem)
        {
        case 0:
            return entry.time_text;
        case 1:
            return HistoryActionText(entry);
        case 2:
            return entry.old_data;
        case 3:
            return entry.new_data;
        default:
            return std::wstring();
        }
    }
    return std::wstring();
}

LRESULT MainWindow::Impl::HandleTooltipNotification(NMHDR* header)
{
    if (header->code == TTN_SHOW && header->hwndFrom == value_tooltip_)
    {
        return win32ui::PlaceTipNearCursor(value_tooltip_, win32ui::WindowDpi(hwnd_)) ? TRUE : 0;
    }
    return 0;
}

bool MainWindow::Impl::OpenSearchResultRow(int item, bool new_tab)
{
    const int index = SearchIndexFromTab(TabCtrl_GetCurSel(tab_));
    if (item < 0 || index < 0 || static_cast<size_t>(item) >= SearchRowCount(index) ||
        ListView_GetSelectedCount(search_results_list_) != 1 || !ListView_GetItemState(search_results_list_, item, LVIS_SELECTED))
    {
        return false;
    }
    const std::wstring path = SearchRowKeyPath(index, item);
    const search::Result* row = SearchResultAt(item);
    const auto raw_subkey = row ? row->raw_subkey : nullptr;
    const bool value_row = row && !search::IsKeyRow(*row);
    const std::wstring value_name = value_row ? row->value_name : std::wstring();
    const SearchTab& search_tab = search_tabs_[static_cast<size_t>(index)];
    const search::Source source = row && row->source < search_tab.sources.size() ? search_tab.sources[row->source] : search::Source{};
    if (!SearchUserMatches(source, path))
    {
        ui::ShowError(hwnd_, util::TrDetail(L"The source key couldn't be opened.", path));
        return true;
    }
    bool opened = false;
    if (source.kind != search::Source::Kind::kLocal || source.view)
    {
        const auto* owner = !new_tab && source.kind == search::Source::Kind::kOffline ? SearchSourceTab(search_tab, row->source) : nullptr;
        search::Source target = source;
        if (!new_tab && !owner && source.kind == search::Source::Kind::kOffline)
        {
            // the producing tab is gone, any tab of that file or a fresh one will do
            target.instance.clear();
        }
        const bool create = new_tab || (!owner && target.instance.empty() && FindSourceTab(target) < 0);
        opened = OpenSourceEntry(target, path, value_name, create, value_row, true, raw_subkey.get(), owner);
    }
    else
    {
        if (new_tab)
        {
            if (!OpenLocalRegistryTab())
            {
                return true;
            }
        }
        else if (!ActivateLocalRegistryTab())
        {
            return true;
        }
        ApplyViewVisibility();
        UpdateStatus();
        RegistryNode node;
        opened = (raw_subkey || KeyPathExists(path, &node)) && SelectTreePath(path, raw_subkey.get());
        if (opened && value_row)
        {
            SelectValueWhenReady(value_name);
        }
    }
    if (!opened)
    {
        ui::ShowError(hwnd_, util::TrDetail(L"The source key couldn't be opened.", path));
    }
    return true;
}

bool MainWindow::Impl::OpenSelectedSearchResult()
{
    if (!search_results_list_ || GetFocus() != search_results_list_ || IsCompareTabSelected())
    {
        return false;
    }
    return OpenSearchResultRow(ListView_GetNextItem(search_results_list_, -1, LVNI_SELECTED), true);
}

LRESULT MainWindow::Impl::HandleTabNotification(NMHDR* header)
{
    if (header->code == TCN_SELCHANGING)
    {
        CaptureRegistryTabState(TabCtrl_GetCurSel(tab_), false);
        return 0;
    }
    if (header->code == TCN_SELCHANGE)
    {
        ApplyTabSelection(TabCtrl_GetCurSel(tab_));
        ApplyViewVisibility();
        UpdateSearchResultsView();
        UpdateStatus();
    }
    return 0;
}

LRESULT MainWindow::Impl::HandleTreeNotification(NMHDR* header, LPARAM lparam)
{
    const bool compat = header->hwndFrom == regedit_compat_tree_.hwnd();
    auto& tree = compat ? regedit_compat_tree_ : browse_.tree();
    if (header->code == TVN_ITEMEXPANDINGW)
    {
        if (!compat)
        {
            // suppress the explorer theme animation below expanding keys
            SuspendTreeRedraw();
        }
        tree.OnItemExpanding(reinterpret_cast<NMTREEVIEWW*>(lparam));
        return 0;
    }
    if (header->code == TVN_GETDISPINFOW)
    {
        tree.OnGetDispInfo(reinterpret_cast<NMTVDISPINFOW*>(lparam));
        return 0;
    }
    if (compat)
    {
        if (header->code == TVN_SELCHANGEDW)
        {
            RegistryNode* node = tree.OnSelectionChanged(reinterpret_cast<NMTREEVIEWW*>(lparam));
            if (node)
            {
                QueueCompatJump(*node);
            }
        }
    }
    else
    {
        if (header->code == TVN_ITEMEXPANDEDW)
        {
            if (!jump_ui_batch_active_)
            {
                MarkTreeStateDirty();
            }
            return 0;
        }
        if (header->code == TVN_BEGINLABELEDITW)
        {
            if (settings_.read_only || Replacing(session_))
            {
                return TRUE;
            }
            auto* disp = reinterpret_cast<NMTVDISPINFOW*>(lparam);
            if (!disp)
            {
                return TRUE;
            }
            RegistryNode* node = browse_.tree().NodeFromItem(disp->item.hItem);
            if (!node || node->subkey.empty())
            {
                return TRUE;
            }
            HWND edit = TreeView_GetEditControl(browse_.tree().hwnd());
            if (edit)
            {
                SendMessageW(edit, EM_SETLIMITTEXT, 2 * registry_backend::kMaxKeyNameLength, 0);
                SetWindowTextW(edit, ValueEditName(LeafName(*node)).c_str());
                win32ui::ApplyThemeToWindow(edit);
                win32ui::AddSelectAllShortcut(edit);
            }
            return FALSE;
        }
        if (header->code == TVN_ENDLABELEDITW)
        {
            if (settings_.read_only || Replacing(session_))
            {
                return FALSE;
            }
            auto* disp = reinterpret_cast<NMTVDISPINFOW*>(lparam);
            if (!disp || !disp->item.pszText)
            {
                return FALSE;
            }
            RegistryNode* node = browse_.tree().NodeFromItem(disp->item.hItem);
            if (!node || node->subkey.empty())
            {
                return FALSE;
            }
            // escaped key names can exceed the label notification buffers
            const auto text = win32ui::WindowText(TreeView_GetEditControl(header->hwndFrom));
            const std::wstring new_name = DecodeEditName(text.c_str());
            std::wstring old_name = LeafName(*node);
            if (new_name.empty() || new_name == old_name || new_name.find(L'\\') != std::wstring::npos)
            {
                return FALSE;
            }
            RegistryNode rename_parent = *node;
            rename_parent.subkey = registry_path::Parent(node->subkey);
            if (!win32ui::EqualsInsensitive(new_name, old_name) && KeyNameExists(rename_parent, new_name))
            {
                ReportNameTaken(hwnd_, util::Tr(L"A key with this name already exists:"), util::Tr(L"Rename Key"), new_name);
                retry_rename_key_ = *node;
                RetryRename(browse_.tree().hwnd(), text.c_str());
                return FALSE;
            }
            if (!CommitKeyRename(*node, new_name))
            {
                return FALSE;
            }
            UpdateLeafName(node, new_name);
            if (browse_.current_node() && SameNode(*browse_.current_node(), *node))
            {
                UpdateAddressBar(browse_.current_node());
            }
            std::wstring label = registry_path::DisplayName(new_name);
            TVITEMW item = {};
            item.mask = TVIF_TEXT;
            item.hItem = disp->item.hItem;
            item.pszText = label.data();
            TreeView_SetItem(browse_.tree().hwnd(), &item);
            AppendHistoryEntry(L"Rename key", registry_path::DisplayName(old_name), label);
            MarkOfflineDirty();
            changes::UndoOperation op;
            op.type = changes::UndoOperation::Type::kRenameKey;
            op.node = rename_parent;
            op.name = old_name;
            op.new_name = new_name;
            PushUndo(std::move(op));
            RefreshTreeSelection();
            RefreshMatchingTreeNodes(TreeView_GetParent(browse_.tree().hwnd(), disp->item.hItem));
            UpdateValueListForNode(browse_.current_node());
            return FALSE;
        }
        if (header->code == TVN_SELCHANGEDW)
        {
            auto* info = reinterpret_cast<NMTREEVIEWW*>(lparam);
            RegistryNode* previous_node = browse_.current_node();
            RegistryNode* node = browse_.tree().OnSelectionChanged(info);
            startup_tree_restore_pending_ = false;
            browse_.set_current_node(node);
            if (previous_node && node && SameNode(*previous_node, *node))
            {
                return 0;
            }
            pending_value_list_name_.clear();
            pending_value_.reset();
            if (!jump_ui_batch_active_)
            {
                ApplyTreeSelectionEffects(node);
            }
            return 0;
        }
        if (header->code == NM_CUSTOMDRAW)
        {
            LRESULT result = CDRF_DODEFAULT;
            win32ui::ThemeCustomDraw(header, &result);
            return result;
        }
    }
    return 0;
}

std::wstring MainWindow::Impl::ValueEditName(std::wstring_view name)
{
    std::wstring text;
    for (wchar_t ch : name)
    {
        if (!ch || ch == registry_path::kNullSymbol)
        {
            text += registry_path::kNullSymbol;
            ch = ch ? registry_path::kNullSymbol : L'0';
        }
        text += ch;
    }
    return text;
}

bool MainWindow::Impl::CommitKeyRename(const RegistryNode& node, const std::wstring& new_name)
{
    std::wstring temporary;
    const LONG status = RegistryStore::RenameKey(node, new_name, &temporary);
    if (status == ERROR_SUCCESS)
    {
        return true;
    }
    std::wstring message = util::TrError(L"Failed to rename key.", status);
    if (!temporary.empty())
    {
        message += L"\n" + util::TrLabel(L"Temporary name", temporary);
        MarkOfflineDirty();
        RefreshWholeTree();
        UpdateValueListForNode(browse_.current_node());
    }
    ui::ShowError(hwnd_, message);
    return false;
}

bool MainWindow::Impl::CommitValueRename(const ValueTarget& target, const wchar_t* text, int index)
{
    const auto owner = target.session.lock();
    if (!text || !owner || !ValueCommandEnabled(cmd::kEditRename, &target) || !EnsureSameTarget(target))
    {
        return false;
    }
    const auto& old_name = target.values.front().name;
    if (!*text)
    {
        return false;
    }
    const std::wstring new_name = DecodeEditName(text);
    if (new_name == old_name)
    {
        return false;
    }
    const auto& node = target.node;
    bool both_names_left = false;
    std::wstring temporary;
    const LONG status = RegistryStore::RenameValue(node, old_name, new_name, &both_names_left, &temporary);
    if (status == ERROR_ALREADY_EXISTS && temporary.empty() && !both_names_left)
    {
        const std::wstring attempted(text);
        ReportNameTaken(hwnd_, util::Tr(L"A value with this name already exists:"), util::Tr(L"Rename Value"), new_name);
        value_rename_ = target;
        RetryRename(target.tab_id ? browse_.values().hwnd() : search_results_list_, attempted.c_str());
        return false;
    }
    const bool partial = both_names_left || !temporary.empty();
    if (status == ERROR_SUCCESS || partial)
    {
        RefreshRenamedValue(target, temporary.empty() ? new_name : temporary, both_names_left);
    }
    if (status != ERROR_SUCCESS)
    {
        if (partial)
        {
            MarkSessionDirty(*owner);
            RefreshValueTarget(target);
        }
        if (both_names_left && temporary.empty())
        {
            ui::ShowError(hwnd_, util::TrError(L"The value was copied to the new name but the old name couldn't be removed. Both names now exist.", status));
        }
        else
        {
            ui::ShowError(hwnd_, util::TrError(L"Failed to rename value.", status));
        }
        return false;
    }
    AppendHistoryEntry(ValueHistoryEntry(L"Rename value " + old_name, old_name, new_name, node, new_name), &target.source);
    MarkSessionDirty(*owner);
    changes::UndoOperation op;
    op.type = changes::UndoOperation::Type::kRenameValue;
    op.node = node;
    op.name = old_name;
    op.new_name = new_name;
    PushUndo(std::move(op), &target);
    if (!target.tab_id)
    {
        RefreshValueTarget(target);
    }
    else if (win32ui::EqualsInsensitive(old_name, appended_value_name_))
    {
        if (ListRow* updated = browse_.values().MutableRowAt(index))
        {
            updated->name = registry_path::DisplayName(new_name);
            updated->extra = new_name;
            browse_.values().InvalidateFilterCache(updated);
            browse_.values().RefreshFilter();
            ListView_RedrawItems(browse_.values().hwnd(), index, index);
            browse_.SelectValue(new_name);
        }
        appended_value_name_.clear();
    }
    else
    {
        UpdateValueListForNode(browse_.current_node());
        retained_value_name_ = new_name;
        retained_value_link_ = false;
        retained_value_key_path_ = registry_path::Build(node);
    }
    return true;
}

LRESULT MainWindow::Impl::HandleValueNotification(NMHDR* header, LPARAM lparam)
{
    if (header->code == LVN_ODCACHEHINT)
    {
        auto* hint = reinterpret_cast<NMLVCACHEHINT*>(lparam);
        if (hint)
        {
            QueueValuePreviews(hint->iFrom, hint->iTo);
        }
        return 0;
    }
    if (header->code == LVN_GETDISPINFOW)
    {
        auto* disp = reinterpret_cast<NMLVDISPINFOW*>(lparam);
        ListRow* mutable_row = browse_.values().MutableRowAt(disp->item.iItem);
        const ListRow* row = mutable_row;
        if (!row)
        {
            if (disp->item.mask & LVIF_TEXT)
            {
                if (disp->item.pszText && disp->item.cchTextMax > 0)
                {
                    disp->item.pszText[0] = L'\0';
                }
            }
            if (disp->item.mask & LVIF_IMAGE)
            {
                disp->item.iImage = 0;
            }
            return 0;
        }
        if (disp->item.mask & LVIF_TEXT)
        {
            const int subitem = disp->item.iSubItem;
            if (subitem == kValueColData && mutable_row && !mutable_row->data_ready && !value_preview_request_posted_)
            {
                value_preview_request_posted_ = true;
                if (!PostMessageW(hwnd_, frame::message_id::kValuePreviewRequest, static_cast<WPARAM>(disp->item.iItem), 0))
                {
                    value_preview_request_posted_ = false;
                }
            }
            const std::wstring& text = ValueRowFieldText(*row, subitem);
            if (text.size() > kCellTextDrawLimit && disp->item.pszText && disp->item.cchTextMax > 0)
            {
                CopyCell(disp->item.pszText, disp->item.cchTextMax, text);
            }
            else
            {
                disp->item.pszText = const_cast<wchar_t*>(text.c_str());
            }
        }
        if (disp->item.mask & LVIF_IMAGE)
        {
            disp->item.iImage = row->image_index;
        }
        return 0;
    }
    if (header->code == LVN_BEGINLABELEDITW)
    {
        const bool find = header->hwndFrom == search_results_list_;
        if (settings_.read_only || Replacing(find && value_rename_ ? value_rename_->session.lock() : session_))
        {
            return TRUE;
        }
        auto* disp = reinterpret_cast<NMLVDISPINFOW*>(lparam);
        if (!disp)
        {
            return TRUE;
        }
        HWND edit = ListView_GetEditControl(header->hwndFrom);
        if (find)
        {
            const auto* hit = SearchResultAt(disp->item.iItem);
            if (!value_rename_ || !hit || value_rename_->generation != ShownSearchTab()->generation || hit->row_id != value_rename_->values.front().row_id)
            {
                return TRUE;
            }
        }
        else
        {
            const ListRow* row = browse_.values().RowAt(disp->item.iItem);
            if (!row || row->extra.empty() || (row->kind != rowkind::kValue && row->kind != rowkind::kKey))
            {
                return TRUE;
            }
            if (row->kind == rowkind::kKey)
            {
                SendMessageW(edit, EM_SETLIMITTEXT, 2 * registry_backend::kMaxKeyNameLength, 0);
            }
            if (row->name.find(registry_path::kNullSymbol) != std::wstring::npos)
            {
                SetWindowTextW(edit, ValueEditName(row->extra).c_str());
            }
        }
        if (edit)
        {
            win32ui::ApplyThemeToWindow(edit);
            win32ui::AddSelectAllShortcut(edit);
        }
        return FALSE;
    }
    if (header->code == LVN_ENDLABELEDITW)
    {
        auto* disp = reinterpret_cast<NMLVDISPINFOW*>(lparam);
        if (header->hwndFrom == search_results_list_)
        {
            auto target = std::exchange(value_rename_, {});
            const auto* tab = ShownSearchTab();
            if (target && tab && tab->generation == target->generation)
            {
                CommitValueRename(*target, disp->item.pszText, disp->item.iItem);
            }
            PostMessageW(hwnd_, frame::message_id::kStatusUpdate, 0, 0);
            return FALSE;
        }
        if (settings_.read_only || Replacing(session_) || !disp->item.pszText || !browse_.current_node())
        {
            return FALSE;
        }
        const ListRow* row = browse_.values().RowAt(disp->item.iItem);
        if (!row || row->extra.empty())
        {
            return FALSE;
        }
        if (row->kind == rowkind::kValue)
        {
            const auto target = MainValueTarget();
            return target && target->values.size() == 1 && target->values.front().name == row->extra &&
                   CommitValueRename(*target, disp->item.pszText, disp->item.iItem);
        }
        const auto text = win32ui::WindowText(ListView_GetEditControl(header->hwndFrom));
        const std::wstring new_name = DecodeEditName(text.c_str());
        const std::wstring old_name = row->extra;
        if (new_name.empty() || new_name == old_name || new_name.find(L'\\') != std::wstring::npos)
        {
            return FALSE;
        }
        if (!win32ui::EqualsInsensitive(new_name, old_name) && KeyNameExists(*browse_.current_node(), new_name))
        {
            const auto* tree = &browse_.tree();
            const RegistryNode parent = *browse_.current_node();
            ReportNameTaken(hwnd_, util::Tr(L"A key with this name already exists:"), util::Tr(L"Rename Key"), new_name);
            if (!IsSearchTabSelected() && tree == &browse_.tree() && browse_.current_node() && SameNode(parent, *browse_.current_node()))
            {
                ScheduleValueListRename(rowkind::kKey, old_name);
                RetryRename(browse_.values().hwnd(), text.c_str());
            }
            return FALSE;
        }
        if (!CommitKeyRename(ChildNode(*browse_.current_node(), old_name), new_name))
        {
            return FALSE;
        }
        AppendHistoryEntry(L"Rename key " + registry_path::DisplayName(old_name), registry_path::DisplayName(old_name), registry_path::DisplayName(new_name));
        MarkOfflineDirty();
        changes::UndoOperation op;
        op.type = changes::UndoOperation::Type::kRenameKey;
        op.node = *browse_.current_node();
        op.name = old_name;
        op.new_name = new_name;
        PushUndo(std::move(op));
        RefreshTreeSelection();
        UpdateValueListForNode(browse_.current_node());
        return TRUE;
    }
    if (header->code == LVN_ITEMCHANGED || header->code == LVN_ODSTATECHANGED)
    {
        const auto changed = [](const auto* info) { return (info->uOldState ^ info->uNewState) & LVIS_SELECTED; };
        const bool selected = header->code == LVN_ITEMCHANGED ? changed(reinterpret_cast<NMLISTVIEW*>(lparam)) != 0
                                                              : changed(reinterpret_cast<NMLVODSTATECHANGE*>(lparam)) != 0;
        if ((header->hwndFrom == search_results_list_ || !updating_value_list_) && selected && !status_update_pending_ &&
            PostMessageW(hwnd_, frame::message_id::kStatusUpdate, 0, 0))
        {
            status_update_pending_ = true;
        }
        return 0;
    }
    if (header->code == LVN_COLUMNCLICK)
    {
        auto* info = reinterpret_cast<NMLISTVIEW*>(lparam);
        if (info)
        {
            SortValueList(info->iSubItem);
        }
        return 0;
    }
    if (header->code == NM_DBLCLK || header->code == LVN_ITEMACTIVATE)
    {
        const auto* activate = reinterpret_cast<NMITEMACTIVATE*>(lparam);
        int item = activate->iItem;
        int column = activate->iSubItem;
        if (header->code == NM_DBLCLK)
        {
            LVHITTESTINFO hit = {};
            hit.pt = activate->ptAction;
            item = ListView_SubItemHitTest(header->hwndFrom, &hit);
            column = hit.iSubItem;
        }
        else if (!std::exchange(value_activate_from_key_, false))
        {
            return 0;
        }
        if (item >= 0 && browse_.current_node())
        {
            const ListRow* row = browse_.values().RowAt(item);
            if (row && row->kind == rowkind::kKey)
            {
                std::wstring path = registry_path::Build(*browse_.current_node());
                if (!row->extra.empty())
                {
                    path.append(L"\\");
                    path.append(row->extra);
                }
                SelectTreePath(path);
            }
            else if (row && row->kind == rowkind::kValue)
            {
                HandleMenuCommand(column == kValueColComment ? cmd::kEditModifyComment : cmd::kEditModify);
            }
        }
        return 0;
    }

    return 0;
}

search::Result* MainWindow::Impl::SearchResultAt(int item)
{
    SearchTab* tab = ShownSearchTab();
    if (!tab || tab->is_compare || item < 0 || static_cast<size_t>(item) >= tab->results.size())
    {
        return nullptr;
    }
    return &tab->results[static_cast<size_t>(item)];
}

std::wstring MainWindow::Impl::SearchRowKeyPath(int tab_index, int item) const
{
    if (item < 0 || tab_index < 0 || static_cast<size_t>(tab_index) >= search_tabs_.size())
    {
        return std::wstring();
    }
    const SearchTab& tab = search_tabs_[static_cast<size_t>(tab_index)];
    const size_t row = static_cast<size_t>(item);
    if (tab.is_compare)
    {
        return row < tab.compare_rows.size() ? tab.compare_rows[row].key_path : std::wstring();
    }
    return row < tab.results.size() ? tab.results[row].key_path : std::wstring();
}

size_t MainWindow::Impl::SearchRowCount(int tab_index) const
{
    if (tab_index < 0 || static_cast<size_t>(tab_index) >= search_tabs_.size())
    {
        return 0;
    }
    const SearchTab& tab = search_tabs_[static_cast<size_t>(tab_index)];
    return tab.is_compare ? tab.compare_rows.size() : tab.results.size();
}

LRESULT MainWindow::Impl::HandleSearchListCustomDraw(NMLVCUSTOMDRAW* draw)
{
    if (!draw || !search_results_list_)
    {
        return CDRF_DODEFAULT;
    }
    const int item = static_cast<int>(draw->nmcd.dwItemSpec);
    switch (draw->nmcd.dwDrawStage)
    {
    case CDDS_PREPAINT:
        return win32ui::DrawListGrid(search_results_list_, draw, CDRF_NOTIFYITEMDRAW);
    case CDDS_ITEMPREPAINT:
        {
            draw->nmcd.uItemState &= ~CDIS_FOCUS;
            LRESULT stage = CDRF_DODEFAULT;
            const search::Result* result = SearchResultAt(item);
            const auto& colors = win32ui::CurrentThemeColors();
            if (result && result->match_length > 0 && (colors.focus != colors.selection || !(draw->nmcd.uItemState & CDIS_SELECTED)))
            {
                stage |= CDRF_NOTIFYSUBITEMDRAW;
            }
            return win32ui::DrawListGrid(search_results_list_, draw, stage);
        }
    case CDDS_ITEMPOSTPAINT:
    case CDDS_POSTPAINT:
        return win32ui::DrawListGrid(search_results_list_, draw, CDRF_DODEFAULT);
    case CDDS_ITEMPREPAINT | CDDS_SUBITEM:
        {
            search::Result* result = SearchResultAt(item);
            if (!result || SearchMatchSubItem(*result) != draw->iSubItem)
            {
                return CDRF_DODEFAULT;
            }
            return CDRF_NOTIFYPOSTPAINT;
        }
    case CDDS_ITEMPOSTPAINT | CDDS_SUBITEM:
        {
            const search::Result* result = SearchResultAt(item);
            const int subitem = draw->iSubItem;
            if (!result || SearchMatchSubItem(*result) != subitem)
            {
                return CDRF_DODEFAULT;
            }
            const UINT dpi = win32ui::WindowDpi(search_results_list_);
            const int padding = win32ui::Scale(kCellTextPadding, dpi);
            RECT cell = {};
            if (draw->iSubItem == 0)
            {
                RECT row = {};
                if (!ListView_GetItemRect(search_results_list_, item, &cell, LVIR_LABEL) ||
                    !ListView_GetItemRect(search_results_list_, item, &row, LVIR_BOUNDS))
                {
                    return CDRF_DODEFAULT;
                }
                cell.right = row.left + ListView_GetColumnWidth(search_results_list_, 0);
                cell.left += win32ui::Scale(kLabelTextInset, dpi);
            }
            else
            {
                cell.top = draw->iSubItem;
                cell.left = LVIR_BOUNDS;
                if (!SendMessageW(search_results_list_, LVM_GETSUBITEMRECT, item, reinterpret_cast<LPARAM>(&cell)))
                {
                    return CDRF_DODEFAULT;
                }
                cell.left += padding;
            }
            cell.right -= padding;
            if (cell.left >= cell.right)
            {
                return CDRF_DODEFAULT;
            }
            std::wstring_view cell_text;
            std::wstring name_text;
            switch (subitem)
            {
            case 0:
                cell_text = result->key_path;
                break;
            case 1:
                name_text = registry_path::DisplayName(search::DisplayName(*result));
                cell_text = name_text;
                break;
            case 3:
                cell_text = result->data_text;
                break;
            default:
                return CDRF_DODEFAULT;
            }
            HFONT font = reinterpret_cast<HFONT>(SendMessageW(search_results_list_, WM_GETFONT, 0, 0));
            HFONT old_font = font ? reinterpret_cast<HFONT>(SelectObject(draw->nmcd.hdc, font)) : nullptr;
            win32ui::DrawCellTextMatch(draw->nmcd.hdc, cell, cell_text, static_cast<int>(result->match_start), static_cast<int>(result->match_length), win32ui::CurrentThemeColors().focus);
            if (old_font)
            {
                SelectObject(draw->nmcd.hdc, old_font);
            }
            return CDRF_DODEFAULT;
        }
    default:
        return CDRF_DODEFAULT;
    }
}

LRESULT MainWindow::Impl::HandleHistoryNotification(NMHDR* header, LPARAM lparam)
{
    if (header->code == LVN_ITEMACTIVATE)
    {
        const int row = reinterpret_cast<NMITEMACTIVATE*>(lparam)->iItem;
        if (row >= 0 && static_cast<size_t>(row) < change_history_.entries().size() &&
            ListView_GetSelectedCount(history_list_) == 1 && ListView_GetItemState(history_list_, row, LVIS_SELECTED))
        {
            OpenHistoryEntry(change_history_.entries()[static_cast<size_t>(row)]);
        }
        return 0;
    }
    if (header->code == LVN_GETDISPINFOW)
    {
        auto* disp = reinterpret_cast<NMLVDISPINFOW*>(lparam);
        const auto& entries = change_history_.entries();
        if (!disp || disp->item.iItem < 0 || static_cast<size_t>(disp->item.iItem) >= entries.size())
        {
            if (disp && (disp->item.mask & LVIF_TEXT) && disp->item.pszText && disp->item.cchTextMax > 0)
            {
                disp->item.pszText[0] = L'\0';
            }
            return 0;
        }
        if (disp->item.mask & LVIF_TEXT)
        {
            const auto& entry = entries[static_cast<size_t>(disp->item.iItem)];
            const std::wstring* text = &entry.time_text;
            std::wstring marked;
            switch (disp->item.iSubItem)
            {
            case 1:
                if (entry.backup_mode)
                {
                    marked = HistoryActionText(entry);
                    text = &marked;
                }
                else
                {
                    text = &entry.action;
                }
                break;
            case 2:
                text = &entry.old_data;
                break;
            case 3:
                text = &entry.new_data;
                break;
            default:
                break;
            }
            const bool has_buffer = disp->item.pszText && disp->item.cchTextMax > 0;
            if (has_buffer && (text == &marked || text->size() > kCellTextDrawLimit))
            {
                CopyCell(disp->item.pszText, disp->item.cchTextMax, *text);
            }
            else if (text != &marked)
            {
                disp->item.pszText = const_cast<wchar_t*>(text->c_str());
            }
        }
        return 0;
    }
    if (header->code == LVN_COLUMNCLICK)
    {
        auto* info = reinterpret_cast<NMLISTVIEW*>(lparam);
        if (info)
        {
            SortHistoryList(info->iSubItem);
        }
        return 0;
    }
    return 0;
}

LRESULT MainWindow::Impl::HandleSearchNotification(NMHDR* header, LPARAM lparam)
{
    if (header->code == LVN_BEGINLABELEDITW || header->code == LVN_ENDLABELEDITW || header->code == LVN_ITEMCHANGED || header->code == LVN_ODSTATECHANGED)
    {
        return HandleValueNotification(header, lparam);
    }
    if (header->code == LVN_ODCACHEHINT)
    {
        auto* hint = reinterpret_cast<NMLVCACHEHINT*>(lparam);
        if (hint)
        {
            QueueSearchPreviews(hint->iFrom, hint->iTo);
        }
        return 0;
    }
    if (header->code == LVN_GETDISPINFOW)
    {
        auto* disp = reinterpret_cast<NMLVDISPINFOW*>(lparam);
        SearchTab* tab = ShownSearchTab();
        wchar_t* buffer = (disp->item.mask & LVIF_TEXT) ? disp->item.pszText : nullptr;
        const int capacity = disp->item.cchTextMax;
        if (buffer && capacity > 0)
        {
            buffer[0] = L'\0';
        }
        const size_t row_index = static_cast<size_t>(disp->item.iItem);
        if (!tab || row_index >= (tab->is_compare ? tab->compare_rows.size() : tab->results.size()))
        {
            if (disp->item.mask & LVIF_IMAGE)
            {
                disp->item.iImage = 0;
            }
            return 0;
        }
        const int subitem = disp->item.iSubItem;
        auto set_text = [&](const std::wstring& text) {
            if (subitem == 1 && text.find(L'\0') != std::wstring::npos)
            {
                if (buffer && capacity > 0)
                {
                    CopyCell(buffer, capacity, registry_path::DisplayName(text));
                }
            }
            else if (text.size() > kCellTextDrawLimit && buffer && capacity > 0)
            {
                CopyCell(buffer, capacity, text);
            }
            else
            {
                disp->item.pszText = const_cast<wchar_t*>(text.c_str());
            }
        };
        if (tab->is_compare)
        {
            const search::compare::Row& row = tab->compare_rows[row_index];
            if (disp->item.mask & LVIF_TEXT)
            {
                switch (subitem)
                {
                case 0:
                    set_text(row.key_path);
                    break;
                case 1:
                    if (row.is_key)
                    {
                        disp->item.pszText = const_cast<wchar_t*>(util::Tr(L"(Key)"));
                    }
                    else if (row.value_name.empty())
                    {
                        disp->item.pszText = const_cast<wchar_t*>(util::Tr(L"(Default)"));
                    }
                    else
                    {
                        set_text(row.value_name);
                    }
                    break;
                case 2:
                    set_text(row.first_text);
                    break;
                case 3:
                    set_text(row.second_text);
                    break;
                case 4:
                    disp->item.pszText = const_cast<wchar_t*>(row.matches ? util::Tr(L"Same") : util::Tr(L"Different"));
                    break;
                default:
                    break;
                }
            }
            if (disp->item.mask & LVIF_IMAGE)
            {
                disp->item.iImage = row.is_key ? kFolderIconIndex : kValueIconIndex;
            }
            return 0;
        }

        search::Result& result = tab->results[row_index];

        if (subitem == 3 && result.data_state == search::DataState::kNotLoaded && !search_preview_request_posted_)
        {
            search_preview_request_posted_ = true;
            if (!PostMessageW(hwnd_, frame::message_id::kSearchPreviewRequest, 0, 0))
            {
                search_preview_request_posted_ = false;
            }
        }
        if (disp->item.mask & LVIF_TEXT)
        {
            switch (subitem)
            {
            case 0:
                set_text(result.key_path);
                break;
            case 1:
                if (search::IsKeyRow(result))
                {
                    disp->item.pszText = const_cast<wchar_t*>(L"");
                }
                else if (result.value_name.empty())
                {
                    disp->item.pszText = const_cast<wchar_t*>(util::Tr(L"(Default)"));
                }
                else
                {
                    set_text(result.value_name);
                }
                break;
            case 2:
                if (search::IsKeyRow(result))
                {
                    disp->item.pszText = const_cast<wchar_t*>(util::Tr(L"Key"));
                }
                else if (result.kind == search::ResultKind::kTraceValue)
                {
                    disp->item.pszText = const_cast<wchar_t*>(L"TRACE");
                }
                else if (buffer && capacity > 0)
                {
                    CopyCell(buffer, capacity, value_format::TypeName(result.type));
                }
                break;
            case 3:
                set_text(result.data_text);
                break;
            case 4:
                if (buffer && capacity > 0 && !search::IsKeyRow(result) &&
                    result.kind != search::ResultKind::kTraceValue)
                {
                    swprintf_s(buffer, static_cast<size_t>(capacity), L"%lu", static_cast<unsigned long>(result.data_size));
                }
                break;
            case 5:
                if (buffer && capacity > 0)
                {
                    CopyCell(buffer, capacity, FormatFileTime(result.modified));
                }
                break;
            case 6:
                if (buffer && capacity > 0 && result.source < tab->sources.size())
                {
                    CopyCell(buffer, capacity, search::SourceText(result, tab->sources));
                }
                break;
            default:
                break;
            }
        }
        if (disp->item.mask & LVIF_IMAGE)
        {
            if (search::IsKeyRow(result))
            {
                disp->item.iImage = kFolderIconIndex;
            }
            else if (result.kind == search::ResultKind::kTraceValue)
            {
                disp->item.iImage = kTraceIconIndex;
            }
            else if (UseBinaryValueIcon(result.type))
            {
                disp->item.iImage = kBinaryIconIndex;
            }
            else
            {
                disp->item.iImage = kValueIconIndex;
            }
        }
        return 0;
    }
    if (header->code == LVN_COLUMNCLICK)
    {
        auto* info = reinterpret_cast<NMLISTVIEW*>(lparam);
        if (info)
        {
            SortSearchResults(info->iSubItem);
        }
        return 0;
    }
    if (header->code == NM_DBLCLK || header->code == LVN_ITEMACTIVATE)
    {
        if (IsCompareTabSelected())
        {
            return 0;
        }
        auto* activate = reinterpret_cast<NMITEMACTIVATE*>(lparam);
        if (activate && activate->iItem >= 0)
        {
            OpenSearchResultRow(activate->iItem, SearchResultOpensInNewTab());
        }
        return 0;
    }
    if (header->code == NM_CUSTOMDRAW)
    {
        return HandleSearchListCustomDraw(reinterpret_cast<NMLVCUSTOMDRAW*>(lparam));
    }
    return 0;
}

} // namespace regkit
