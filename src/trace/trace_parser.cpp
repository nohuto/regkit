// Copyright (C) 2026 nohuto
// SPDX-License-Identifier: AGPL-3.0-or-later

#include "trace/trace_parser.h"

#include "registry/registry_path.h"
#include "registry/registry_store.h"
#include "win32/file_text.h"
#include "win32/text_transform.h"
#include "win32/translation.h"

#include <algorithm>
#include <cwctype>
#include <unordered_map>
#include <utility>

namespace regkit::trace
{

namespace
{

bool Cancelled(const std::atomic_bool* cancel)
{
    return cancel && cancel->load();
}

bool Decode(std::string_view buffer, std::wstring* content, std::wstring* error)
{
    if (!content)
    {
        return false;
    }
    if (buffer.empty())
    {
        if (error)
        {
            *error = util::Tr(L"Trace file is empty or too large to load.");
        }
        return false;
    }
    if (buffer.size() >= 3 && static_cast<unsigned char>(buffer[0]) == 0xEF &&
        static_cast<unsigned char>(buffer[1]) == 0xBB && static_cast<unsigned char>(buffer[2]) == 0xBF)
    {
        buffer.remove_prefix(3);
    }
    *content = win32ui::Utf8ToWide(buffer).value_or(std::wstring());
    if (content->empty())
    {
        if (error)
        {
            *error = util::Tr(L"Trace file has no readable entries.");
        }
        return false;
    }
    return true;
}

}

bool ParseEntries(std::string_view buffer, const Normalizers& normalizers, const EntryCallback& callback, std::wstring* error, const std::atomic_bool* cancel)
{
    if (!normalizers.key || !normalizers.display || !callback)
    {
        return false;
    }
    std::wstring content;
    if (!Decode(buffer, &content, error))
    {
        return false;
    }

    bool saw_entry = false;
    size_t line_number = 0;
    size_t start = 0;
    while (start < content.size())
    {
        ++line_number;
        if (Cancelled(cancel))
        {
            return false;
        }
        const size_t end = std::min(content.find(L'\n', start), content.size());
        std::wstring_view line = std::wstring_view(content).substr(start, end - start);
        start = end + 1;
        if (line.ends_with(L'\r'))
        {
            line.remove_suffix(1);
        }
        if (line.find(L':') == line.npos)
        {
            continue;
        }

        const std::wstring_view delimiter = line.find(L" : ") == line.npos ? L":" : L" : ";
        Entry entry;
        for (size_t pos = line.find(delimiter); pos != line.npos; pos = line.find(delimiter, pos + 1))
        {
            const std::wstring source = util::TrimWhitespace(line.substr(0, pos));
            std::wstring path = normalizers.key(source);
            RegistryNode node;
            if (!registry_path::ParseRoot(path, &node))
            {
                continue;
            }
            if (entry.has_value)
            {
                entry.has_value = false;
                break;
            }
            entry.key_path = std::move(path);
            entry.display_path = normalizers.display(source);
            // trailing spaces belong to the value name
            entry.value_name = line.substr(pos + delimiter.size());
            entry.has_value = true;
        }
        if (!entry.has_value || entry.display_path.empty())
        {
            if (error)
            {
                *error = util::TrDetail(L"Invalid or ambiguous trace entry.", util::BadLineReason(line_number));
            }
            return false;
        }
        if (util::EqualsInsensitive(entry.value_name, L"(Default)"))
        {
            entry.value_name.clear();
        }
        saw_entry = true;
        if (!callback(std::move(entry)))
        {
            return false;
        }
    }

    if (!saw_entry)
    {
        if (error)
        {
            *error = util::Tr(L"Trace file contains no usable entries.");
        }
        return false;
    }
    return true;
}

bool Parse(const std::wstring& label, const std::wstring& source, std::string_view buffer, const Normalizers& normalizers, Data* data, std::wstring* error, const std::atomic_bool* cancel)
{
    if (!data)
    {
        return false;
    }
    Data parsed;
    parsed.label = label;
    parsed.source_path = source;
    const bool ok = ParseEntries(
        buffer,
        normalizers,
        [&](Entry&& entry) {
            AddEntry(&parsed, entry);
            return !Cancelled(cancel);
        },
        error,
        cancel
    );
    if (!ok)
    {
        return false;
    }
    Sort(&parsed);
    *data = std::move(parsed);
    return true;
}
}
