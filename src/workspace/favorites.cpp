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
#include <map>
#include <set>
#include <utility>

namespace regkit::workspace
{

bool Favorite::operator==(const Favorite& other) const
{
    return view == other.view && win32ui::EqualsInsensitive(path, other.path);
}

std::wstring Favorite::Line() const
{
    if (!view && label.empty() && !path.starts_with(L'@') && !path.starts_with(L'\ufeff'))
    {
        return path;
    }
    return (view ? L"@32\t" : L"@default\t") + label + L'\t' + path;
}

namespace
{

std::wstring FavoritesPath()
{
    return util::GetAppDataFolder(L"favorites.txt");
}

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

size_t LineBytes(const Favorite& favorite)
{
    if (favorite.path.empty() || favorite.path.find_first_of(L"\r\n\0", 0, 3) != std::wstring::npos ||
        favorite.label.find_first_of(L"\t\r\n\0", 0, 4) != std::wstring::npos ||
        (favorite.view && favorite.view != win32::kAlternateRegistryView))
    {
        return 0;
    }
    const auto line = favorite.Line();
    return WideCharToMultiByte(CP_UTF8, WC_ERR_INVALID_CHARS, line.data(), static_cast<int>(line.size()), nullptr, 0, nullptr, nullptr);
}

bool ParseFavorites(std::wstring_view content, std::vector<Favorite>* favorites, std::wstring* error, FavoriteImport* imported = nullptr)
{
    size_t number = 0;
    size_t bytes = 0;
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
        const bool supported = Canonicalize(&favorite);
        const size_t size = LineBytes(favorite);
        if (!size)
        {
            *error = util::BadLineReason(number);
            favorites->clear();
            return false;
        }
        if (!supported && imported)
        {
            ++imported->unsupported;
            continue;
        }
        bytes += size + (favorites->empty() ? 0 : 1);
        if (!imported && bytes > util::kMaxStateFileBytes)
        {
            *error = win32ui::FileReadErrorText(ERROR_FILE_TOO_LARGE);
            favorites->clear();
            return false;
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
    DWORD result = WriteStateFile(path, content);
    if (result == ERROR_FILE_TOO_LARGE && !content.empty())
    {
        content.pop_back();
        result = WriteStateFile(path, content);
    }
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

struct TargetLess
{
    bool operator()(const Favorite* left, const Favorite* right) const
    {
        return left->view != right->view ? left->view < right->view : win32ui::CompareInsensitive(left->path, right->path) < 0;
    }
};

bool Import(const StateLock& lock, const std::vector<Favorite>& additions, FavoriteImport* imported, std::wstring* error)
{
    std::vector<Favorite> favorites;
    if (!LoadLocked(lock, &favorites, error))
    {
        return false;
    }
    std::set<const Favorite*, TargetLess> pending;
    for (const auto& entry : additions)
    {
        pending.insert(&entry);
    }
    for (const auto& entry : favorites)
    {
        pending.erase(&entry);
    }
    const size_t added = pending.size();
    for (const auto& entry : additions)
    {
        if (pending.erase(&entry))
        {
            favorites.push_back(entry);
        }
    }
    if (added && !SaveToFile(FavoritesPath(), favorites, error))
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
        if (!LineBytes(favorite))
        {
            *error = win32ui::FormatWin32Error(ERROR_INVALID_DATA);
            return false;
        }
        additions.push_back(std::move(favorite));
    }
    const StateLock lock(util::GetAppDataFolder(), L"Favorites");
    return Import(lock, additions, imported, error);
}

}

bool FavoritesStore::Load(std::vector<Favorite>* favorites, std::wstring* error)
{
    favorites->clear();
    std::wstring content;
    return util::ReadStateFile(FavoritesPath(), &content, error) && ParseFavorites(content, favorites, error);
}

bool FavoritesStore::Save(const std::vector<Favorite>& original, std::wstring_view content, std::wstring* error)
{
    std::vector<Favorite> edited;
    if (!ParseFavorites(content, &edited, error))
    {
        return false;
    }
    const auto same = [](const Favorite& left, const Favorite& right) {
        return left.view == right.view && left.path == right.path && left.label == right.label;
    };
    if (std::ranges::equal(original, edited, same))
    {
        return true;
    }
    const StateLock lock(util::GetAppDataFolder(), L"Favorites");
    std::vector<Favorite> current;
    if (!LoadLocked(lock, &current, error))
    {
        return false;
    }
    if (std::ranges::equal(original, current, same))
    {
        return SaveToFile(FavoritesPath(), edited, error);
    }

    if (edited == original)
    {
        edited.swap(current);
    }
    const auto conflict = [&] {
        *error = win32ui::FormatWin32Error(ERROR_RETRY);
        return false;
    };
    struct Versions
    {
        const Favorite* before = nullptr;
        const Favorite* after = nullptr;
    };
    std::map<const Favorite*, Versions, TargetLess> changes;
    for (const auto& row : original)
    {
        if (!changes.emplace(&row, Versions{&row}).second)
        {
            return conflict();
        }
    }
    const Favorite* previous = nullptr;
    for (const auto& row : current)
    {
        auto& change = changes[&row];
        if (change.after || (change.before && previous && change.before < previous))
        {
            return conflict();
        }
        change.after = &row;
        if (change.before)
        {
            previous = change.before;
        }
    }
    for (auto& row : edited)
    {
        auto change = changes.extract(&row);
        if (!change)
        {
            continue;
        }
        const auto [before, after] = change.mapped();
        if (before && after && same(*before, *after))
        {
            continue;
        }
        if (!before || !same(*before, row))
        {
            return conflict();
        }
        row = after ? *after : Favorite{};
    }
    for (const auto& [target, change] : changes)
    {
        if (change.before && (!change.after || !same(*change.before, *change.after)))
        {
            return conflict();
        }
    }
    std::erase_if(edited, [](const Favorite& row) { return row.path.empty(); });
    for (const auto& row : current)
    {
        const auto it = changes.find(&row);
        if (it != changes.end() && !it->second.before)
        {
            edited.push_back(row);
        }
    }
    return SaveToFile(FavoritesPath(), edited, error);
}

bool FavoritesStore::Add(Favorite favorite, std::wstring* error)
{
    if (!LineBytes(favorite) || !Canonicalize(&favorite))
    {
        *error = win32ui::FormatWin32Error(ERROR_INVALID_DATA);
        return false;
    }
    FavoriteImport imported;
    const StateLock lock(util::GetAppDataFolder(), L"Favorites");
    return Import(lock, {favorite}, &imported, error);
}

bool FavoritesStore::Remove(Favorite favorite, std::wstring* error)
{
    if (!LineBytes(favorite) || !Canonicalize(&favorite))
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
    const StateLock lock(util::GetAppDataFolder(), L"Favorites");
    std::wstring content;
    const DWORD result = win32ui::ReadTextFile(path.c_str(), &content, util::kMaxStateFileBytes);
    if (result != ERROR_SUCCESS)
    {
        *error = win32ui::FileReadErrorText(result);
        return false;
    }
    std::vector<Favorite> additions;
    return ParseFavorites(content, &additions, error, imported) && Import(lock, additions, imported, error);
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
