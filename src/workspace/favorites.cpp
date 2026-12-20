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
#include "win32/translation.h"
#include "workspace/state_file.h"

#include <win32ui/system/error_text.h>
#include <win32ui/system/file_io.h>
#include <win32ui/system/strings.h>

#include <algorithm>
#include <map>
#include <set>
#include <string_view>
#include <utility>

namespace regkit::workspace
{

bool Favorite::SameTarget(const Favorite& other) const
{
    return view == other.view && win32ui::EqualsInsensitive(path, other.path);
}

const wchar_t* Favorite::TargetError() const
{
    const auto root = std::wstring_view(path).substr(0, path.find(L'\\'));
    const bool native = root == L"REGISTRY";
    if ((!native && !registry_path::RootFromName(root)) || path.find(registry_path::kNullSymbol) != path.npos ||
        path.ends_with(L'\\') || path.find(L"\\\\") != path.npos)
    {
        return util::Tr(L"Unsupported favorite");
    }
    if (native && view)
    {
        return util::Tr(L"The favorite is unavailable in this registry view.");
    }
    return nullptr;
}

namespace
{

std::wstring FavoritesPath()
{
    return util::GetAppDataFolder(L"favorites.txt");
}

void Canonicalize(Favorite* favorite)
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
        return;
    }
    path.remove_prefix(root.size());
    favorite->path.replace(0, favorite->path.size() - path.size(), name);
}

const wchar_t* FieldError(const Favorite& favorite)
{
    if (favorite.path.find_first_of(L"\r\n\0", 0, 3) != std::wstring::npos)
    {
        return util::Tr(L"Favorite paths cannot contain line breaks or null characters.");
    }
    if (favorite.label.find_first_of(L"\t\r\n\0", 0, 4) != std::wstring::npos)
    {
        return util::Tr(L"Favorite labels cannot contain tabs or line breaks.");
    }
    if (favorite.path.empty() || (favorite.view && favorite.view != win32::kAlternateRegistryView))
    {
        return util::Tr(L"Unsupported favorite");
    }
    return nullptr;
}

const wchar_t* RecordError(const Favorite& favorite)
{
    if (const auto* reason = FieldError(favorite))
    {
        return reason;
    }
    for (const auto* field : {&favorite.path, &favorite.label})
    {
        if (!field->empty() && !WideCharToMultiByte(CP_UTF8, WC_ERR_INVALID_CHARS, field->data(), static_cast<int>(field->size()), nullptr, 0, nullptr, nullptr))
        {
            return util::Tr(L"Unsupported favorite");
        }
    }
    return nullptr;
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
        const size_t first = line.find(L'\t');
        const auto tag = line.substr(0, first);
        if (tag == L"@default" || tag == L"@32")
        {
            const size_t second = first == line.npos ? line.npos : line.find(L'\t', first + 1);
            if (second != line.npos)
            {
                favorite.view = tag == L"@32" ? win32::kAlternateRegistryView : 0;
                favorite.label = line.substr(first + 1, second - first - 1);
                favorite.path = line.substr(second + 1);
            }
        }
        else
        {
            favorite.path = line;
        }
        Canonicalize(&favorite);
        if (RecordError(favorite))
        {
            *error = util::BadLineReason(number);
            favorites->clear();
            return false;
        }
        if (imported && favorite.TargetError())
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
        if (const auto* reason = FieldError(favorite))
        {
            *error = reason;
            return false;
        }
        if (favorite.view || !favorite.label.empty() || favorite.path.starts_with(L'@') || favorite.path.starts_with(L'\ufeff'))
        {
            content.append(favorite.view ? L"@32\t" : L"@default\t").append(favorite.label).push_back(L'\t');
        }
        content.append(favorite.path).push_back(L'\n');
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
        Canonicalize(&favorite);
        if (favorite.TargetError())
        {
            ++imported->unsupported;
            continue;
        }
        if (const auto* reason = RecordError(favorite))
        {
            *error = reason;
            return false;
        }
        additions.push_back(std::move(favorite));
    }
    const StateLock lock(util::GetAppDataFolder(), L"Favorites");
    return Import(lock, additions, imported, error);
}

bool Conflict(std::wstring* error)
{
    *error = util::Tr(L"Favorites changed in another window.");
    return false;
}

} // namespace

bool Favorite::Validate(std::wstring* error)
{
    if (const auto* reason = RecordError(*this))
    {
        *error = reason;
        return false;
    }
    Canonicalize(this);
    if (const auto* reason = TargetError())
    {
        *error = reason;
        return false;
    }
    return true;
}

bool FavoritesStore::Load(std::vector<Favorite>* favorites, std::wstring* error)
{
    favorites->clear();
    std::wstring content;
    return util::ReadStateFile(FavoritesPath(), &content, error) && ParseFavorites(content, favorites, error);
}

bool FavoritesStore::Save(const std::vector<Favorite>& original, const std::vector<Favorite>& edited, std::wstring* error)
{
    if (original == edited)
    {
        return true;
    }
    const StateLock lock(util::GetAppDataFolder(), L"Favorites");
    std::vector<Favorite> current;
    if (!LoadLocked(lock, &current, error))
    {
        return false;
    }
    if (edited == current)
    {
        return true;
    }
    if (original == current)
    {
        return SaveToFile(FavoritesPath(), edited, error);
    }

    struct Versions
    {
        const Favorite* before = nullptr;
        const Favorite* mine = nullptr;
        const Favorite* peer = nullptr;
    };

    std::map<const Favorite*, Versions, TargetLess> changes;
    std::vector<const Versions*> base, mine, peer;
    const auto index = [&](const std::vector<Favorite>& rows, const Favorite* Versions::* side, std::vector<const Versions*>* order) {
        for (const auto& row : rows)
        {
            auto& change = changes[&row];
            if (std::exchange(change.*side, &row))
            {
                return false;
            }
            order->push_back(&change);
        }
        return true;
    };
    if (!index(original, &Versions::before, &base) || !index(edited, &Versions::mine, &mine) || !index(current, &Versions::peer, &peer))
    {
        return Conflict(error);
    }
    for (const auto& [target, change] : changes)
    {
        const auto [before, left, right] = change;
        if (!before && left && right)
        {
            return Conflict(error);
        }
        if (before && (!left || *left != *before) && (!right || *right != *before))
        {
            return Conflict(error);
        }
    }

    // a retarget looks like a removal and an insertion, check for peer moves before dropping the original
    const auto existing = [](const Versions* row) { return row->before != nullptr; };
    const auto moved_retarget = [&](const auto& edits, const auto& other, const Favorite* Versions::* side) {
        if (std::ranges::all_of(edits, existing))
        {
            return false;
        }
        const Favorite* furthest = original.data();
        const Favorite* removed = original.data();
        for (const auto* row : other)
        {
            if (!row->before)
            {
                continue;
            }
            if (row->before < removed || (!(row->*side) && row->before < furthest))
            {
                return true;
            }
            furthest = std::max(furthest, row->before);
            if (!(row->*side))
            {
                removed = row->before;
            }
        }
        return false;
    };
    if (moved_retarget(mine, peer, &Versions::mine) || moved_retarget(peer, mine, &Versions::peer))
    {
        return Conflict(error);
    }

    // shared rows anchor insertions from either window, deleted rows have no position
    for (auto* order : {&base, &mine, &peer})
    {
        std::erase_if(*order, [](const Versions* row) { return row->before && (!row->mine || !row->peer); });
    }
    // additions outside the original block leave its order to the other window
    if (const auto block = std::ranges::search(mine, base); !block.empty())
    {
        std::ranges::copy_if(peer, block.begin(), existing);
    }
    else if (const auto unchanged = std::ranges::search(peer, base); !unchanged.empty())
    {
        std::ranges::copy_if(mine, unchanged.begin(), existing);
    }
    std::vector<Favorite> merged;
    auto next = peer.begin();
    for (const auto* row : mine)
    {
        if (!row->before)
        {
            merged.push_back(*row->mine);
            continue;
        }
        while (next != peer.end() && !(*next)->before)
        {
            merged.push_back(*(*next)->peer);
            ++next;
        }
        if (*next != row)
        {
            return Conflict(error);
        }
        ++next;
        merged.push_back(*row->mine == *row->before ? *row->peer : *row->mine);
    }
    for (; next != peer.end(); ++next)
    {
        merged.push_back(*(*next)->peer);
    }
    return SaveToFile(FavoritesPath(), merged, error);
}

bool FavoritesStore::Add(Favorite favorite, const Favorite* original, std::wstring* error)
{
    if (!favorite.Validate(error))
    {
        return false;
    }
    const StateLock lock(util::GetAppDataFolder(), L"Favorites");
    std::vector<Favorite> favorites;
    if (!LoadLocked(lock, &favorites, error))
    {
        return false;
    }
    const auto found = std::ranges::find_if(favorites, [&](const Favorite& row) { return row.SameTarget(favorite); });
    if (found == favorites.end())
    {
        if (original)
        {
            return Conflict(error);
        }
        favorites.push_back(std::move(favorite));
    }
    else
    {
        if (!original || *found != *original)
        {
            return Conflict(error);
        }
        if (found->label == favorite.label)
        {
            return true;
        }
        found->label = std::move(favorite.label);
    }
    return SaveToFile(FavoritesPath(), favorites, error);
}

bool FavoritesStore::Remove(Favorite favorite, std::wstring* error)
{
    if (!favorite.Validate(error))
    {
        return false;
    }
    const StateLock lock(util::GetAppDataFolder(), L"Favorites");
    std::vector<Favorite> favorites;
    if (!LoadLocked(lock, &favorites, error))
    {
        return false;
    }
    const auto removed = std::erase_if(favorites, [&](const Favorite& row) { return row.SameTarget(favorite); });
    return !removed || SaveToFile(FavoritesPath(), favorites, error);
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

} // namespace regkit::workspace
