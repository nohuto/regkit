// Copyright (C) 2026 nohuto
// SPDX-License-Identifier: AGPL-3.0-or-later

#include "defaults/default_data.h"

#include <win32ui/system/strings.h>

#include <mutex>
#include <utility>

namespace regkit::defaults
{

void Merge(Data* data, std::span<Entry> entries, AliasPath alias, std::unordered_set<std::wstring>* affected_keys)
{
    if (!data || entries.empty())
    {
        return;
    }
    std::vector<std::wstring> aliases(entries.size());
    for (size_t index = 0; alias && index < entries.size(); ++index)
    {
        if (entries[index].has_value && !entries[index].key_path.empty())
        {
            aliases[index] = win32ui::ToLower(alias(entries[index].key_path));
        }
    }
    std::unique_lock<std::shared_mutex> lock(*data->mutex);
    for (size_t index = 0; index < entries.size(); ++index)
    {
        Entry& entry = entries[index];
        if (entry.key_path.empty())
        {
            continue;
        }
        const std::wstring key = win32ui::ToLower(entry.key_path);
        if (affected_keys)
        {
            affected_keys->insert(key);
        }
        auto& values = data->values_by_key[key].values;
        if (!entry.has_value)
        {
            continue;
        }
        const std::wstring name = win32ui::ToLower(entry.value_name);
        Value& value = values[name];
        value = {entry.type, std::move(entry.data), std::move(entry.raw)};
        if (!aliases[index].empty())
        {
            auto [mapped, inserted] = data->values_by_key[aliases[index]].values.try_emplace(name);
            if (inserted || mapped->second.alias)
            {
                mapped->second = value;
                mapped->second.alias = true;
            }
            if (affected_keys)
            {
                affected_keys->insert(aliases[index]);
            }
        }
    }
}

} // namespace regkit::defaults
