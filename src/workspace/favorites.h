// Copyright (C) 2026 nohuto
// SPDX-License-Identifier: AGPL-3.0-or-later

#pragma once

#include <windows.h>

#include <string>
#include <vector>

namespace regkit::workspace
{

struct Favorite
{
    std::wstring path;
    std::wstring label;
    REGSAM view = 0;

    bool operator==(const Favorite&) const = default;
    bool SameTarget(const Favorite& other) const;
    const wchar_t* TargetError() const;
    bool Validate(std::wstring* error);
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
    static bool Load(std::vector<Favorite>* favorites, std::wstring* error);
    static bool Save(const std::vector<Favorite>& original, const std::vector<Favorite>& edited, std::wstring* error);
    static bool Add(Favorite favorite, const Favorite* original, std::wstring* error);
    static bool Remove(Favorite favorite, std::wstring* error);
    static bool ImportFromFile(const std::wstring& path, FavoriteImport* imported, std::wstring* error);
    static bool ExportToFile(const std::wstring& path, std::wstring* error);
    static bool ImportFromRegEdit(FavoriteImport* imported, std::wstring* error);
};

} // namespace regkit::workspace
