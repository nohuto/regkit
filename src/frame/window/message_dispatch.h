// Copyright (C) 2026 nohuto
// SPDX-License-Identifier: AGPL-3.0-or-later

#pragma once

#include "frame/window/message_ids.h"

namespace regkit::frame::message_id
{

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

}
