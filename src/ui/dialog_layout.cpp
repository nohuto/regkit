// Copyright (C) 2026 nohuto
// SPDX-License-Identifier: AGPL-3.0-or-later

#include "ui/dialog_layout.h"

#include <win32ui/theme/theme.h>

namespace regkit::appearance
{

const win32ui::DialogTheme* DialogThemeHooks()
{
    // template edits are ES_MULTILINE for their vertical centring, so they are kept to one line
    return win32ui::ThemeDialogHooks(true);
}

} // namespace regkit::appearance
