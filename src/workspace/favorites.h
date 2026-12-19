// Copyright (C) 2026 nohuto
// SPDX-License-Identifier: AGPL-3.0-or-later

#pragma once

#include <windows.h>

#include <string>
#include <string_view>
#include <vector>

namespace regkit::workspace
{

struct Favorite
{
    std::wstring path;
    std::wstring label;
    REGSAM view = 0;

    bool operator==(const Favorite& other) const;
    std::wstring Line() const;
};

struct FavoriteImport
{
    size_t added = 0;
    size_t duplicate = 0;
    size_t unsupported = 0;
};

class FavoritesStore
{
  public:
    static std::wstring FavoritesPath();
    static bool Load(std::vector<Favorite>* favorites, std::wstring* error);
    static bool Save(const std::vector<Favorite>& original, std::wstring_view content, std::wstring* error);
    static bool Add(Favorite favorite, std::wstring* error);
    static bool Remove(Favorite favorite, std::wstring* error);
    static bool ImportFromFile(const std::wstring& path, FavoriteImport* imported, std::wstring* error);
    static bool ExportToFile(const std::wstring& path, std::wstring* error);
    static bool ImportFromRegEdit(FavoriteImport* imported, std::wstring* error);
};

}
