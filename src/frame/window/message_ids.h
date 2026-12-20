// Copyright (C) 2026 nohuto
// SPDX-License-Identifier: AGPL-3.0-or-later

#pragma once

#include <windows.h>

namespace regkit::frame::message_id
{

constexpr UINT kFocusAddressBar = WM_APP + 11;
constexpr UINT kSearchResults = WM_APP + 20;
constexpr UINT kSearchFailed = WM_APP + 22;
constexpr UINT kSearchProgress = WM_APP + 23;
constexpr UINT kLoadTraces = WM_APP + 24;
constexpr UINT kTraceLoadReady = WM_APP + 25;
constexpr UINT kLoadDefaults = WM_APP + 26;
constexpr UINT kDefaultLoadReady = WM_APP + 27;
constexpr UINT kValueListReady = WM_APP + 30;
constexpr UINT kTraceParseBatch = WM_APP + 31;
constexpr UINT kDefaultParseBatch = WM_APP + 32;
constexpr UINT kRegFileLoadReady = WM_APP + 33;
constexpr UINT kDeferredStartup = WM_APP + 34;
constexpr UINT kStartupCacheReady = WM_APP + 35;
constexpr UINT kReplaceReady = WM_APP + 36;
constexpr UINT kValuePreviewReady = WM_APP + 37;
constexpr UINT kValuePreviewRequest = WM_APP + 38;
constexpr UINT kSearchPreviewRequest = WM_APP + 39;
constexpr UINT kSearchPreviewReady = WM_APP + 40;
constexpr UINT kSearchSortReady = WM_APP + 41;
constexpr UINT kSearchTabLoadReady = WM_APP + 42;
constexpr UINT kUpdateCheckReady = WM_APP + 43;
constexpr UINT kExternalHandoff = WM_APP + 44;
constexpr UINT kRegistryChanged = WM_APP + 45;
constexpr UINT kTreeRedraw = WM_APP + 46;
constexpr UINT kStatusUpdate = WM_APP + 47;
constexpr UINT kCompareReady = WM_APP + 48;
constexpr UINT kShowFileErrors = WM_APP + 49;
constexpr UINT kRetryRename = WM_APP + 50;
// the vista target hides this message
constexpr UINT kDpiChanged = 0x02E0;
constexpr ULONG_PTR kExternalJumpCopyDataId = 0x52474A54;
constexpr ULONG_PTR kEditRegFileCopyDataId = 0x5247464F;
constexpr DWORD kExternalMessageMaxBytes = 64u * 1024u;

constexpr UINT kPayloadMessages[] = {
    kTraceLoadReady,
    kDefaultLoadReady,
    kStartupCacheReady,
    kRegFileLoadReady,
    kTraceParseBatch,
    kDefaultParseBatch,
    kValueListReady,
    kReplaceReady,
    kCompareReady,
    kValuePreviewReady,
    kSearchPreviewReady,
    kSearchSortReady,
    kSearchTabLoadReady,
    kUpdateCheckReady,
    kExternalHandoff,
};

} // namespace regkit::frame::message_id
