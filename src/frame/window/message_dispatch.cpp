// Copyright (C) 2026 nohuto
// SPDX-License-Identifier: AGPL-3.0-or-later

#include "frame/window/message_dispatch.h"

#include "frame/window/message_ids.h"

namespace regkit::frame
{

MessageArea ClassifyMessage(UINT message) noexcept
{
    switch (message)
    {
    case message_id::kSearchResults:
    case message_id::kSearchFailed:
    case message_id::kSearchProgress:
    case message_id::kSearchPreviewRequest:
    case message_id::kSearchPreviewReady:
    case message_id::kSearchSortReady:
    case message_id::kSearchTabLoadReady:
    case message_id::kUpdateCheckReady:
    case message_id::kLoadTraces:
    case message_id::kTraceLoadReady:
    case message_id::kLoadDefaults:
    case message_id::kDefaultLoadReady:
    case message_id::kValueListReady:
    case message_id::kValuePreviewReady:
    case message_id::kValuePreviewRequest:
    case message_id::kTraceParseBatch:
    case message_id::kDefaultParseBatch:
    case message_id::kRegFileLoadReady:
    case message_id::kDeferredStartup:
    case message_id::kStartupCacheReady:
    case message_id::kReplaceReady:
    case message_id::kCompareReady:
    case message_id::kShowFileErrors:
        return MessageArea::kWorker;
    case message_id::kAddressEnter:
    case message_id::kFocusAddressBar:
    case message_id::kRetryRename:
    case WM_DROPFILES:
    case WM_TIMER:
    case message_id::kRegistryChanged:
    case message_id::kTreeRedraw:
    case message_id::kStatusUpdate:
    case message_id::kExternalHandoff:
    case WM_COPYDATA:
    case WM_SETFOCUS:
        return MessageArea::kExternal;
    case WM_CREATE:
    case WM_DESTROY:
    case WM_NCDESTROY:
    case WM_NCPAINT:
    case WM_NCACTIVATE:
    case WM_GETMINMAXINFO:
    case WM_SIZE:
    case message_id::kDpiChanged:
    case message_id::kDpiChangedAfterParent:
    case WM_ACTIVATE:
    case WM_CLOSE:
    case WM_ENDSESSION:
        return MessageArea::kLifecycle;
    case WM_SETCURSOR:
        return MessageArea::kLayoutInput;
    case WM_ERASEBKGND:
    case WM_PAINT:
    case WM_PRINTCLIENT:
    case WM_SETTINGCHANGE:
    case WM_SYSCOLORCHANGE:
    case WM_THEMECHANGED:
    case WM_CTLCOLORSTATIC:
    case WM_CTLCOLOREDIT:
    case WM_INITMENUPOPUP:
    case WM_DRAWITEM:
    case WM_MEASUREITEM:
        return MessageArea::kAppearance;
    case WM_COMMAND:
    case WM_CONTEXTMENU:
    case WM_NOTIFY:
        return MessageArea::kBrowse;
    default:
        return MessageArea::kUnknown;
    }
}

}
