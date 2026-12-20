// Copyright (C) 2026 nohuto
// SPDX-License-Identifier: AGPL-3.0-or-later

#include "frame/detail/draw_detail.h"

#include "search/search.h"

namespace regkit::window_detail
{

int SearchMatchSubItem(const search::Result& result)
{
    if (result.match_length == 0)
    {
        return -1;
    }
    switch (result.match_field)
    {
    case search::MatchField::kPath:
        return 0;
    case search::MatchField::kName:
        return 1;
    case search::MatchField::kData:
        return 3;
    default:
        return -1;
    }
}

} // namespace regkit::window_detail
