// Copyright (C) 2026 nohuto
// SPDX-License-Identifier: AGPL-3.0-or-later

#include "workspace/favorites.h"

#include "registry/key_algorithms.h"
#include "registry/registry_path.h"
#include "registry/registry_value.h"
#include "registry/value_format.h"
#include "win32/file_text.h"
#include "win32/registry_view.h"
#include "win32/shell_paths.h"
#include "workspace/state_file.h"

#include <win32ui/system/error_text.h>
#include <win32ui/system/file_io.h>
#include <win32ui/system/strings.h>

#include <algorithm>
#include <utility>

namespace regkit::workspace
{

bool Favorite::operator==(const Favorite& other) const
{
    return view == other.view && win32ui::EqualsInsensitive(path, other.path);
}

std::wstring Favorite::Line() const
{
    if (!view && label.empty())
    {
        return path;
    }
    return (view ? L"@32\t" : L"@default\t") + label + L'\t' + path;
}

namespace
{

bool Canonicalize(Favorite* favorite)
{
    std::wstring_view path = favorite->path;
    constexpr std::wstring_view kComputer = L"Computer\\";
    if (win32ui::StartsWithInsensitive(path, kComputer))
    {
        path.remove_prefix(kComputer.size());
    }
    if (registry_path::HasComponentPrefix(path, L"\\REGISTRY"))
    {
        path.remove_prefix(1);
    }
    const auto root = path.substr(0, path.find(L'\\'));
    std::wstring name;
    if (const HKEY key = registry_path::RootFromName(root))
    {
        name = registry_path::RootName(key);
    }
    else if (win32ui::EqualsInsensitive(root, L"REGISTRY") || win32ui::EqualsInsensitive(root, L"MACHINE") ||
             win32ui::EqualsInsensitive(root, L"USER") || win32ui::EqualsInsensitive(root, L"USERS"))
    {
        name = registry_path::Normalize(root);
    }
    else
    {
        return false;
    }
    path.remove_prefix(root.size());
    favorite->path.replace(0, favorite->path.size() - path.size(), name);
    return true;
}

bool Valid(const Favorite& favorite)
{
    return !favorite.path.empty() && favorite.path.find_first_of(L"\r\n\0", 0, 3) == std::wstring::npos &&
           favorite.label.find_first_of(L"\t\r\n\0", 0, 4) == std::wstring::npos &&
           (!favorite.view || favorite.view == win32::kAlternateRegistryView);
}

bool ParseFavorites(std::wstring_view content, std::vector<Favorite>* favorites, std::wstring* error, FavoriteImport* imported = nullptr)
{
    size_t number = 0;
    for (const auto line : win32ui::LineViews(content))
    {
        ++number;
        if (line.empty())
        {
            continue;
        }
        Favorite favorite;
        if (line.front() != L'@')
        {
            favorite.path = line;
        }
        else
        {
            const size_t first = line.find(L'\t');
            const auto tag = line.substr(0, first);
            const size_t second = first == line.npos ? line.npos : line.find(L'\t', first + 1);
            if ((tag == L"@default" || tag == L"@32") && second != line.npos)
            {
                favorite.view = tag == L"@32" ? win32::kAlternateRegistryView : 0;
                favorite.label = line.substr(first + 1, second - first - 1);
                favorite.path = line.substr(second + 1);
            }
        }
        if (!Valid(favorite))
        {
            *error = util::BadLineReason(number);
            favorites->clear();
            return false;
        }
        if (!Canonicalize(&favorite) && imported)
        {
            ++imported->unsupported;
            continue;
        }
        favorites->push_back(std::move(favorite));
    }
    return true;
}

bool SaveToFile(const std::wstring& path, const std::vector<Favorite>& favorites, std::wstring* error)
{
    std::wstring content;
    for (const Favorite& favorite : favorites)
    {
        content.append(favorite.Line()).push_back(L'\n');
    }
    const DWORD result = WriteStateFile(path, content);
    if (result != ERROR_SUCCESS)
    {
        *error = win32ui::FormatWin32Error(result);
        return false;
    }
    return true;
}

bool LoadLocked(const StateLock& lock, std::vector<Favorite>* favorites, std::wstring* error)
{
    if (!lock.owned())
    {
        *error = win32ui::FormatWin32Error(ERROR_LOCK_VIOLATION);
        return false;
    }
    return FavoritesStore::Load(favorites, error);
}

size_t MergeUnique(std::vector<Favorite>* favorites, const std::vector<Favorite>& additions)
{
    const size_t before = favorites->size();
    for (const Favorite& entry : additions)
    {
        if (std::ranges::find(*favorites, entry) == favorites->end())
        {
            favorites->push_back(entry);
        }
    }
    return favorites->size() - before;
}

bool Import(const std::vector<Favorite>& additions, FavoriteImport* imported, std::wstring* error)
{
    const StateLock lock(util::GetAppDataFolder(), L"Favorites");
    std::vector<Favorite> favorites;
    if (!LoadLocked(lock, &favorites, error))
    {
        return false;
    }
    const size_t added = MergeUnique(&favorites, additions);
    if (added && !SaveToFile(FavoritesStore::FavoritesPath(), favorites, error))
    {
        return false;
    }
    imported->added = added;
    imported->duplicate = additions.size() - added;
    return true;
}

bool ImportRegEditValues(const std::vector<RegistryValue>& values, FavoriteImport* imported, std::wstring* error)
{
    std::vector<Favorite> additions;
    for (const RegistryValue& entry : values)
    {
        if (entry.type != REG_SZ && entry.type != REG_EXPAND_SZ)
        {
            ++imported->unsupported;
            continue;
        }
        Favorite favorite;
        favorite.label = entry.name;
        if (!value_format::DecodeString(entry.data, &favorite.path))
        {
            *error = win32ui::FormatWin32Error(ERROR_INVALID_DATA);
            return false;
        }
        if (entry.type == REG_EXPAND_SZ)
        {
            std::wstring expanded = win32ui::ExpandEnvironment(favorite.path.c_str());
            if (!expanded.empty())
            {
                favorite.path = std::move(expanded);
            }
        }
        if (!Canonicalize(&favorite))
        {
            ++imported->unsupported;
            continue;
        }
        if (!Valid(favorite))
        {
            *error = win32ui::FormatWin32Error(ERROR_INVALID_DATA);
            return false;
        }
        additions.push_back(std::move(favorite));
    }
    return Import(additions, imported, error);
}

}

std::wstring FavoritesStore::FavoritesPath()
{
    return util::GetAppDataFolder(L"favorites.txt");
}

bool FavoritesStore::Load(std::vector<Favorite>* favorites, std::wstring* error)
{
    favorites->clear();
    std::wstring content;
    return util::ReadStateFile(FavoritesPath(), &content, error) && ParseFavorites(content, favorites, error);
}

bool FavoritesStore::Save(const std::vector<Favorite>& original, std::wstring_view content, std::wstring* error)
{
    std::vector<Favorite> merged;
    if (!ParseFavorites(content, &merged, error))
    {
        return false;
    }
    const StateLock lock(util::GetAppDataFolder(), L"Favorites");
    std::vector<Favorite> current;
    if (!LoadLocked(lock, &current, error))
    {
        return false;
    }
    const auto in_original = [&](const Favorite& entry) { return std::ranges::find(original, entry) != original.end(); };
    std::erase_if(merged, [&](const Favorite& entry) { return in_original(entry) && std::ranges::find(current, entry) == current.end(); });
    std::erase_if(current, in_original);
    MergeUnique(&merged, current);
    return SaveToFile(FavoritesPath(), merged, error);
}

bool FavoritesStore::Add(Favorite favorite, std::wstring* error)
{
    if (!Valid(favorite) || !Canonicalize(&favorite))
    {
        *error = win32ui::FormatWin32Error(ERROR_INVALID_DATA);
        return false;
    }
    FavoriteImport imported;
    return Import({favorite}, &imported, error);
}

bool FavoritesStore::Remove(Favorite favorite, std::wstring* error)
{
    if (!Valid(favorite) || !Canonicalize(&favorite))
    {
        *error = win32ui::FormatWin32Error(ERROR_INVALID_DATA);
        return false;
    }
    const StateLock lock(util::GetAppDataFolder(), L"Favorites");
    std::vector<Favorite> favorites;
    if (!LoadLocked(lock, &favorites, error))
    {
        return false;
    }
    return std::erase(favorites, favorite) == 0 || SaveToFile(FavoritesPath(), favorites, error);
}

bool FavoritesStore::ImportFromFile(const std::wstring& path, FavoriteImport* imported, std::wstring* error)
{
    *imported = {};
    std::wstring content;
    const DWORD result = win32ui::ReadTextFile(path.c_str(), &content, util::kMaxStateFileBytes);
    if (result != ERROR_SUCCESS)
    {
        *error = win32ui::FileReadErrorText(result);
        return false;
    }
    std::vector<Favorite> additions;
    return ParseFavorites(content, &additions, error, imported) && Import(additions, imported, error);
}

bool FavoritesStore::ExportToFile(const std::wstring& path, std::wstring* error)
{
    const StateLock lock(util::GetAppDataFolder(), L"Favorites");
    std::vector<Favorite> favorites;
    return LoadLocked(lock, &favorites, error) && SaveToFile(path, favorites, error);
}

bool FavoritesStore::ImportFromRegEdit(FavoriteImport* imported, std::wstring* error)
{
    *imported = {};
    registry_backend::KeyContents contents;
    const LONG result = registry_backend::ReadKeyContents(HKEY_CURRENT_USER, L"Software\\Microsoft\\Windows\\CurrentVersion\\Applets\\RegEdit\\Favorites", 0, true, &contents);
    if (result == ERROR_FILE_NOT_FOUND || result == ERROR_PATH_NOT_FOUND)
    {
        return true;
    }
    if (result != ERROR_SUCCESS)
    {
        *error = win32ui::FormatWin32Error(result);
        return false;
    }
    return ImportRegEditValues(contents.values, imported, error);
}

}
