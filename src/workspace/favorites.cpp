// Copyright (C) 2026 nohuto
// SPDX-License-Identifier: AGPL-3.0-or-later

#include "workspace/favorites.h"

#include "registry/key_algorithms.h"
#include "registry/registry_value.h"
#include "win32/file_text.h"
#include "win32/shell_paths.h"
#include "win32/translation.h"
#include "workspace/state_file.h"

#include <win32ui/system/error_text.h>
#include <win32ui/system/file_io.h>
#include <win32ui/system/paths.h>
#include <win32ui/system/strings.h>

#include <algorithm>
#include <cwchar>
#include <utility>

namespace regkit::workspace
{

namespace
{

bool LoadFromFile(const std::wstring& path, std::vector<std::wstring>* favorites)
{
    std::wstring content;
    const bool loaded = !path.empty() && win32ui::ReadTextFile(path.c_str(), &content, util::kMaxStateFileBytes) == ERROR_SUCCESS;
    favorites->clear();
    for (const auto line : win32ui::LineViews(content))
    {
        if (!line.empty())
        {
            favorites->emplace_back(line);
        }
    }
    return loaded;
}

bool SaveToFile(const std::wstring& path, const std::vector<std::wstring>& favorites)
{
    std::wstring content;
    for (const std::wstring& favorite : favorites)
    {
        if (favorite.find_first_of(L"\r\n") == std::wstring::npos)
        {
            content.append(favorite).push_back(L'\n');
        }
    }
    return WriteStateFile(path, content) == ERROR_SUCCESS;
}

size_t MergeUnique(std::vector<std::wstring>* favorites, const std::vector<std::wstring>& additions)
{
    const size_t before = favorites->size();
    for (const std::wstring& entry : additions)
    {
        const bool present = std::any_of(favorites->begin(), favorites->end(), [&](const std::wstring& existing) {
            return win32ui::EqualsInsensitive(existing, entry);
        });
        if (!entry.empty() && !present)
        {
            favorites->push_back(entry);
        }
    }
    return favorites->size() - before;
}

}

std::wstring FavoritesStore::FavoritesPath()
{
    return util::GetAppDataFolder(L"favorites.txt");
}

bool FavoritesStore::Load(std::vector<std::wstring>* favorites)
{
    const std::wstring path = FavoritesPath();
    return LoadFromFile(path, favorites) || (!path.empty() && win32ui::IsMissing(path.c_str()));
}

bool FavoritesStore::Save(const std::vector<std::wstring>& original, const std::vector<std::wstring>& updated)
{
    const StateLock lock(util::GetAppDataFolder(), L"Favorites");
    std::vector<std::wstring> current;
    if (!lock.owned() || !Load(&current))
    {
        return false;
    }
    auto merged = updated;
    const auto contains = [](const auto& entries, const auto& name) {
        return std::any_of(entries.begin(), entries.end(), [&](const auto& entry) { return win32ui::EqualsInsensitive(entry, name); });
    };
    std::erase_if(merged, [&](const auto& name) { return contains(original, name) && !contains(current, name); });
    std::erase_if(current, [&](const auto& name) { return contains(original, name); });
    MergeUnique(&merged, current);
    return SaveToFile(FavoritesPath(), merged);
}

bool FavoritesStore::Add(const std::wstring& path)
{
    std::vector<std::wstring> favorites;
    const StateLock lock(util::GetAppDataFolder(), L"Favorites");
    return lock.owned() && !path.empty() && Load(&favorites) && (MergeUnique(&favorites, {path}) == 0 || SaveToFile(FavoritesPath(), favorites));
}

bool FavoritesStore::Remove(const std::wstring& path)
{
    std::vector<std::wstring> favorites;
    const StateLock lock(util::GetAppDataFolder(), L"Favorites");
    if (!lock.owned() || path.empty() || !Load(&favorites))
    {
        return false;
    }
    const size_t removed =
        std::erase_if(favorites, [&](const std::wstring& entry) { return win32ui::EqualsInsensitive(entry, path); });
    return removed == 0 || SaveToFile(FavoritesPath(), favorites);
}

bool FavoritesStore::ImportFromFile(const std::wstring& path, size_t* imported_count)
{
    std::vector<std::wstring> imported;
    std::vector<std::wstring> favorites;
    const StateLock lock(util::GetAppDataFolder(), L"Favorites");
    if (!lock.owned() || !LoadFromFile(path, &imported) || !Load(&favorites))
    {
        return false;
    }
    *imported_count = MergeUnique(&favorites, imported);
    return *imported_count == 0 || SaveToFile(FavoritesPath(), favorites);
}

bool FavoritesStore::ExportToFile(const std::wstring& path)
{
    std::vector<std::wstring> favorites;
    return Load(&favorites) && SaveToFile(path, favorites);
}

bool FavoritesStore::ImportFromRegEdit(size_t* imported_count, std::wstring* error)
{
    if (imported_count)
    {
        *imported_count = 0;
    }
    std::vector<NamedFavorite> named;
    if (!LoadRegEdit(&named, error))
    {
        return false;
    }
    std::vector<std::wstring> imported;
    imported.reserve(named.size());
    for (auto& favorite : named)
    {
        imported.push_back(std::move(favorite.path));
    }
    std::vector<std::wstring> favorites;
    const StateLock lock(util::GetAppDataFolder(), L"Favorites");
    if (!lock.owned() || !Load(&favorites))
    {
        if (error)
        {
            *error = util::Tr(L"Failed to import RegEdit favorites.");
        }
        return false;
    }
    const size_t added = MergeUnique(&favorites, imported);
    if (added != 0 && !SaveToFile(FavoritesPath(), favorites))
    {
        if (error)
        {
            *error = util::Tr(L"Failed to save favorites.");
        }
        return false;
    }
    if (imported_count)
    {
        *imported_count = added;
    }
    return true;
}

bool FavoritesStore::LoadRegEdit(std::vector<NamedFavorite>* favorites, std::wstring* error)
{
    favorites->clear();
    if (error)
    {
        error->clear();
    }
    registry_backend::KeyContents contents;
    const LONG result = registry_backend::ReadKeyContents(HKEY_CURRENT_USER, L"Software\\Microsoft\\Windows\\CurrentVersion\\Applets\\RegEdit\\Favorites", 0, true, &contents);
    if (result == ERROR_FILE_NOT_FOUND || result == ERROR_PATH_NOT_FOUND)
    {
        return true;
    }
    if (result != ERROR_SUCCESS)
    {
        if (error)
        {
            *error = win32ui::FormatWin32Error(result);
        }
        return false;
    }
    for (const RegistryValue& entry : contents.values)
    {
        if (entry.type != REG_SZ && entry.type != REG_EXPAND_SZ)
        {
            continue;
        }
        std::wstring value(reinterpret_cast<const wchar_t*>(entry.data.data()), entry.data.size() / sizeof(wchar_t));
        value.resize(wcsnlen_s(value.c_str(), value.size()));
        if (entry.type == REG_EXPAND_SZ)
        {
            std::wstring expanded = win32ui::ExpandEnvironment(value.c_str());
            if (!expanded.empty())
            {
                value = std::move(expanded);
            }
        }
        if (!value.empty())
        {
            favorites->push_back({entry.name, std::move(value)});
        }
    }
    return true;
}

}
