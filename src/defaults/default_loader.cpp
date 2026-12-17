// Copyright (C) 2026 nohuto
// SPDX-License-Identifier: AGPL-3.0-or-later

#include "defaults/default_loader.h"

#include "regfile/reg_file.h"
#include "registry/value_format.h"
#include "win32/text_transform.h"
#include "win32/translation.h"

#include <cwctype>
#include <string_view>
#include <utility>

namespace regkit::defaults
{

bool Load(const std::wstring& path, const NormalizePath& normalize, Data* data, std::vector<Entry>* entries, std::wstring* error, const std::atomic_bool* cancel)
{
    if ((!data && !entries) || !normalize)
    {
        return false;
    }
    regfile::Document document;
    bool cancelled = false;
    if (!regfile::Load(path, &document, error, cancel, &cancelled))
    {
        return false;
    }

    Data loaded;
    bool saw_key = false;
    std::vector<Entry> parsed_entries;
    if (entries)
    {
        parsed_entries.reserve(document.key_order.size());
    }
    for (const auto& source_path : document.key_order)
    {
        if (cancel && cancel->load())
        {
            return false;
        }
        const auto& source = document.keys.at(util::ToLower(source_path));
        if (source.removed && !source.recreated)
        {
            continue;
        }
        std::wstring key_path = normalize(source_path);
        if (key_path.empty())
        {
            key_path = source_path;
        }
        if (key_path.empty())
        {
            continue;
        }
        saw_key = true;
        Key* target = nullptr;
        if (data)
        {
            target = &loaded.values_by_key[util::ToLower(key_path)];
            target->values.reserve(source.values.size());
        }
        if (entries)
        {
            // include empty keys so they remain selectable
            Entry key_entry;
            key_entry.source_path = source_path;
            key_entry.key_path = key_path;
            parsed_entries.push_back(std::move(key_entry));
        }
        for (const auto& pair : source.values)
        {
            if (cancel && cancel->load())
            {
                return false;
            }
            const auto& value = pair.second;
            std::wstring display = value_format::DisplayData(
                value.type,
                value.data.empty() ? nullptr : value.data.data(),
                static_cast<DWORD>(value.data.size())
            );
            if (target)
            {
                target->values[util::ToLower(value.name)] = {
                    value.type,
                    entries ? display : std::move(display),
                    value.data
                };
            }
            if (entries)
            {
                parsed_entries.push_back({source_path, key_path, true, value.name, value.type, std::move(display), value.data});
            }
        }
    }

    if (!saw_key)
    {
        if (error)
        {
            *error = util::Tr(L"Default file contains no usable entries.");
        }
        return false;
    }
    if (data)
    {
        *data = std::move(loaded);
    }
    if (entries)
    {
        *entries = std::move(parsed_entries);
    }
    return true;
}

namespace
{

std::vector<std::wstring> SplitLabelWords(std::wstring_view text)
{
    constexpr std::wstring_view kSeparators = L"-_ ";
    std::vector<std::wstring> words;
    for (size_t start = text.find_first_not_of(kSeparators); start != std::wstring_view::npos;)
    {
        const size_t end = text.find_first_of(kSeparators, start);
        words.emplace_back(text.substr(start, end - start));
        start = text.find_first_not_of(kSeparators, end);
    }
    return words;
}

bool IsReleaseWord(const std::wstring& word)
{
    return word.size() == 4 && iswdigit(word[0]) && iswdigit(word[1]) && (word[2] == L'H' || word[2] == L'h') &&
           iswdigit(word[3]);
}

std::wstring ShortWindowsName(const std::wstring& folder)
{
    const std::vector<std::wstring> words = SplitLabelWords(folder);
    if (words.empty() || words[0].size() < 2 || (words[0][0] != L'W' && words[0][0] != L'w'))
    {
        return {};
    }
    std::wstring text = words[0];
    if (words.size() > 1 && IsReleaseWord(words[1]))
    {
        text.push_back(L' ');
        text.append(words[1]);
    }
    return text;
}

}

std::wstring ShortLabel(const std::wstring& label, const std::wstring& source_path)
{
    const size_t leaf = source_path.find_last_of(L"\\/");
    if (leaf != std::wstring::npos && leaf > 0)
    {
        const size_t parent = source_path.find_last_of(L"\\/", leaf - 1);
        const size_t start = parent == std::wstring::npos ? 0 : parent + 1;
        std::wstring folder = ShortWindowsName(source_path.substr(start, leaf - start));
        if (!folder.empty())
        {
            return folder;
        }
    }
    static const wchar_t* const kHiveWords[] = {L"HKLM", L"HKCU", L"HKU", L"HKCR", L"HKCC", L"HKEY", L"LOCAL", L"MACHINE", L"USER", L"USERS", L"CURRENT", L"SYSTEM", L"SOFTWARE", L"DEFAULT", L"CLASSES"};
    const std::vector<std::wstring> words = SplitLabelWords(label);
    size_t first = 0;
    while (first < words.size())
    {
        bool hive_word = false;
        for (const wchar_t* hive : kHiveWords)
        {
            if (util::EqualsInsensitive(words[first], hive))
            {
                hive_word = true;
                break;
            }
        }
        if (!hive_word)
        {
            break;
        }
        ++first;
    }
    if (first >= words.size())
    {
        return label;
    }
    std::wstring text = words[first];
    for (size_t i = first + 1; i < words.size(); ++i)
    {
        text.push_back(L' ');
        text.append(words[i]);
    }
    return text;
}

}
