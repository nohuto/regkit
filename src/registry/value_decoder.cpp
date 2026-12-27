// Copyright (C) 2026 nohuto
// SPDX-License-Identifier: AGPL-3.0-or-later

#include "registry/value_decoder.h"

#include "registry/registry_path.h"
#include "registry/value_format.h"
#include "win32/translation.h"

#include <win32ui/handle_owner.h>
#include <win32ui/system/date_time.h>
#include <win32ui/system/process_token.h>
#include <win32ui/system/strings.h>

#include <combaseapi.h>
#include <sddl.h>
#include <ws2tcpip.h>

#include <algorithm>
#include <climits>
#include <cstdint>
#include <cstring>
#include <iterator>
#include <utility>

namespace regkit::value_decoder
{

namespace
{

constexpr uint64_t kUnixEpochTicks = 116444736000000000ull;

bool HasTextForm(DWORD type, const std::vector<BYTE>& data)
{
    if (type == REG_SZ || type == REG_EXPAND_SZ)
    {
        return (data.size() % sizeof(wchar_t)) == 0;
    }
    if (type != REG_BINARY && type != REG_NONE)
    {
        return false;
    }
    for (const BYTE byte : data)
    {
        if (byte > 0x7F)
        {
            return false;
        }
    }
    return true;
}

bool SourceText(DWORD type, const std::vector<BYTE>& data, std::wstring* text, std::wstring* error)
{
    text->clear();
    if (type == REG_SZ || type == REG_EXPAND_SZ)
    {
        if ((data.size() % sizeof(wchar_t)) != 0)
        {
            *error = util::Tr(L"Text value has an odd byte count.");
            return false;
        }
        size_t count = data.size() / sizeof(wchar_t);
        std::wstring value(count, L'\0');
        if (count != 0)
        {
            std::memcpy(value.data(), data.data(), count * sizeof(wchar_t));
        }
        if (!value.empty() && value.back() == L'\0')
        {
            value.pop_back();
        }
        if (value.find(L'\0') != std::wstring::npos)
        {
            *error = util::Tr(L"Text value contains an embedded NUL.");
            return false;
        }
        *text = std::move(value);
        return true;
    }
    if (type == REG_BINARY || type == REG_NONE)
    {
        text->reserve(data.size());
        for (const BYTE byte : data)
        {
            if (byte > 0x7F)
            {
                *error = util::Tr(L"Binary value isn't ASCII text.");
                return false;
            }
            text->push_back(static_cast<wchar_t>(byte));
        }
        return true;
    }
    *error = util::Tr(L"This value type has no text form.");
    return false;
}

std::wstring AtOffset(const wchar_t* headline, size_t offset)
{
    return util::TrDetail(headline, util::TrLabel(L"Offset", std::to_wstring(offset)));
}

bool TransformHex(std::wstring_view text, std::vector<BYTE>* out, std::wstring* error)
{
    size_t at = 0;
    if (win32ui::ParseHexBytes(text, out, &at))
    {
        return true;
    }
    const wchar_t* headline = win32ui::HexDigitValue(text[at]) >= 0 ? util::TrNoop(L"Incomplete hex byte.") : util::TrNoop(L"Invalid hex character.");
    *error = AtOffset(headline, at);
    return false;
}

int Base64Index(wchar_t character)
{
    return character >= L'A' && character <= L'Z'   ? character - L'A'
           : character >= L'a' && character <= L'z' ? character - L'a' + 26
           : character >= L'0' && character <= L'9' ? character - L'0' + 52
           : character == L'+'                      ? 62
           : character == L'/'                      ? 63
                                                    : -1;
}

size_t PaddingOf(std::wstring_view text)
{
    size_t padding = 0;
    while (padding < 2 && padding < text.size() && text[text.size() - 1 - padding] == L'=')
    {
        ++padding;
    }
    return padding;
}

bool DecodeBase64Body(std::wstring_view unpadded, std::vector<BYTE>* out, std::wstring* error)
{
    out->reserve(unpadded.size() / 4 * 3 + 2);
    uint32_t bits = 0;
    int count = 0;
    for (size_t index = 0; index < unpadded.size(); ++index)
    {
        const int value = Base64Index(unpadded[index]);
        if (value < 0)
        {
            *error = AtOffset(util::TrNoop(L"Invalid Base64 character."), index);
            return false;
        }
        bits = bits << 6 | static_cast<uint32_t>(value);
        count += 6;
        if (count >= 8)
        {
            count -= 8;
            out->push_back(static_cast<BYTE>(bits >> count));
        }
    }
    if ((bits & ((1u << count) - 1)) != 0)
    {
        *error = util::Tr(L"Invalid Base64 padding bits.");
        return false;
    }
    return true;
}

bool TransformBase64(std::wstring_view text, std::vector<BYTE>* out, std::wstring* error)
{
    if (text.size() % 4 != 0)
    {
        *error = util::Tr(L"Base64 length isn't a multiple of four.");
        return false;
    }
    return DecodeBase64Body(text.substr(0, text.size() - PaddingOf(text)), out, error);
}

bool TransformBase64Url(std::wstring_view text, std::vector<BYTE>* out, std::wstring* error)
{
    std::wstring normalized;
    normalized.reserve(text.size());
    for (size_t index = 0; index < text.size(); ++index)
    {
        const wchar_t character = text[index];
        if (character == L'-' || character == L'_' || character == L'=' || (Base64Index(character) >= 0 && character != L'+' && character != L'/'))
        {
            normalized.push_back(character == L'-' ? L'+' : (character == L'_' ? L'/' : character));
            continue;
        }
        *error = AtOffset(util::TrNoop(L"Invalid Base64URL character."), index);
        return false;
    }
    const size_t padding = PaddingOf(normalized);
    if (const size_t first = normalized.find(L'='); first != std::wstring::npos && first != normalized.size() - padding)
    {
        *error = util::Tr(L"Base64URL padding isn't at the end.");
        return false;
    }
    const size_t remainder = normalized.size() % 4;
    if (remainder == 1)
    {
        *error = util::Tr(L"Base64URL length isn't valid.");
        return false;
    }
    if (remainder != 0 && padding != 0)
    {
        *error = util::Tr(L"Base64URL padding is incomplete.");
        return false;
    }
    normalized.resize(normalized.size() - padding);
    return DecodeBase64Body(normalized, out, error);
}

bool TransformPercent(std::wstring_view text, std::vector<BYTE>* out, std::wstring* error)
{
    out->reserve(text.size());
    for (size_t index = 0; index < text.size(); ++index)
    {
        const wchar_t character = text[index];
        if (character == L'%')
        {
            if (index + 2 >= text.size())
            {
                *error = AtOffset(util::TrNoop(L"Incomplete percent escape."), index);
                return false;
            }
            const int high = win32ui::HexDigitValue(text[index + 1]);
            const int low = win32ui::HexDigitValue(text[index + 2]);
            if (high < 0 || low < 0)
            {
                *error = AtOffset(util::TrNoop(L"Invalid percent escape."), index);
                return false;
            }
            out->push_back(static_cast<BYTE>((high << 4) | low));
            index += 2;
            continue;
        }
        if (character > 0x7F)
        {
            *error = util::Tr(L"Percent encoded text must be ASCII.");
            return false;
        }
        out->push_back(static_cast<BYTE>(character));
    }
    return true;
}

bool AppendTimeFields(uint64_t ticks, std::vector<Field>* fields)
{
    const FILETIME file_time = win32ui::FileTimeFromTicks(ticks);
    SYSTEMTIME utc = {};
    if (!FileTimeToSystemTime(&file_time, &utc))
    {
        return false;
    }
    fields->push_back({L"UTC", win32ui::FormatDateTime(utc)});
    SYSTEMTIME local = {};
    if (win32ui::FileTimeToLocal(file_time, &local))
    {
        fields->push_back({util::Tr(L"Local"), win32ui::FormatDateTime(local)});
    }
    return true;
}

Decoded Failure(std::wstring error)
{
    Decoded decoded;
    decoded.error = std::move(error);
    return decoded;
}

Decoded Success(Field first, Field second = {})
{
    // list and edit controls stop at the first nul
    std::replace(first.value.begin(), first.value.end(), L'\0', registry_path::kNullSymbol);
    Decoded decoded;
    decoded.ok = true;
    decoded.fields.push_back(std::move(first));
    if (!second.name.empty())
    {
        decoded.fields.push_back(std::move(second));
    }
    return decoded;
}

bool ValidSurrogates(std::wstring_view text)
{
    while (!text.empty())
    {
        size_t count = std::min(text.size(), static_cast<size_t>(INT_MAX / 3));
        if (count < text.size() && IS_HIGH_SURROGATE(text[count - 1]))
        {
            --count;
        }
        if (!WideCharToMultiByte(CP_UTF8, WC_ERR_INVALID_CHARS, text.data(), static_cast<int>(count), nullptr, 0, nullptr, nullptr))
        {
            return false;
        }
        text.remove_prefix(count);
    }
    return true;
}

Decoded DecodeUtf8(const BYTE* data, size_t size)
{
    if (size > static_cast<size_t>(INT_MAX))
    {
        return Failure(util::Tr(L"Input is too large to decode."));
    }
    if (size == 0)
    {
        return Success({util::Tr(L"Text"), L""}, {util::Tr(L"Bytes"), L"0"});
    }
    std::wstring text = win32ui::Utf8ToWide(std::string_view(reinterpret_cast<const char*>(data), size)).value_or(std::wstring());
    if (text.empty())
    {
        return Failure(util::Tr(L"Invalid UTF-8."));
    }
    return Success({util::Tr(L"Text"), std::move(text)}, {util::Tr(L"Bytes"), std::to_wstring(size)});
}

Decoded DecodeUtf16(const BYTE* data, size_t size, bool big_endian)
{
    if ((size % sizeof(wchar_t)) != 0)
    {
        return Failure(util::Tr(L"UTF-16 needs an even byte count."));
    }
    size_t units = size / sizeof(wchar_t);
    std::wstring text(units, L'\0');
    if (units != 0)
    {
        std::memcpy(text.data(), data, size);
    }
    if (big_endian)
    {
        for (wchar_t& unit : text)
        {
            unit = static_cast<wchar_t>((unit >> 8) | (unit << 8));
        }
    }
    if (!text.empty() && text.front() == 0xFEFF)
    {
        text.erase(text.begin());
        --units;
    }
    if (!ValidSurrogates(text))
    {
        return Failure(util::Tr(L"Invalid UTF-16 surrogate pair."));
    }
    return Success({util::Tr(L"Text"), std::move(text)}, {util::Tr(L"Code units"), std::to_wstring(units)});
}

Decoded DecodeAscii(const BYTE* data, size_t size)
{
    std::wstring text;
    text.reserve(size);
    for (size_t i = 0; i < size; ++i)
    {
        if (data[i] > 0x7F)
        {
            return Failure(util::TrDetail(L"A byte isn't ASCII.", util::TrLabel(L"Offset", std::to_wstring(i))));
        }
        text.push_back(static_cast<wchar_t>(data[i]));
    }
    return Success({util::Tr(L"Text"), std::move(text)}, {util::Tr(L"Bytes"), std::to_wstring(size)});
}

Decoded DecodeFileTime(const BYTE* data, size_t size)
{
    if (size != 8)
    {
        return Failure(util::Tr(L"A FILETIME needs exactly 8 bytes."));
    }
    const uint64_t ticks = value_format::ReadUnsigned({data, size}, size);
    Decoded decoded;
    decoded.fields.push_back({util::Tr(L"Raw ticks"), std::to_wstring(ticks)});
    if (!AppendTimeFields(ticks, &decoded.fields))
    {
        return Failure(util::Tr(L"Invalid FILETIME."));
    }
    decoded.ok = true;
    return decoded;
}

Decoded DecodeSystemTime(const BYTE* data, size_t size)
{
    if (size != sizeof(SYSTEMTIME))
    {
        return Failure(util::Tr(L"A SYSTEMTIME needs exactly 16 bytes."));
    }
    SYSTEMTIME time = {};
    std::memcpy(&time, data, sizeof(time));
    FILETIME probe = {};
    if (time.wMonth < 1 || time.wMonth > 12 || time.wDay < 1 || time.wDay > 31 || time.wHour > 23 ||
        time.wMinute > 59 || time.wSecond > 59 || time.wMilliseconds > 999 || time.wDayOfWeek > 6 ||
        !SystemTimeToFileTime(&time, &probe))
    {
        return Failure(util::Tr(L"Invalid SYSTEMTIME."));
    }
    Decoded decoded;
    decoded.ok = true;
    decoded.fields.push_back({util::Tr(L"Date and time"), win32ui::FormatDateTime(time)});
    decoded.fields.push_back({util::Tr(L"Year"), std::to_wstring(time.wYear)});
    decoded.fields.push_back({util::Tr(L"Month"), std::to_wstring(time.wMonth)});
    decoded.fields.push_back({util::Tr(L"Day"), std::to_wstring(time.wDay)});
    decoded.fields.push_back({util::Tr(L"Day of week"), std::to_wstring(time.wDayOfWeek)});
    decoded.fields.push_back({util::Tr(L"Hour"), std::to_wstring(time.wHour)});
    decoded.fields.push_back({util::Tr(L"Minute"), std::to_wstring(time.wMinute)});
    decoded.fields.push_back({util::Tr(L"Second"), std::to_wstring(time.wSecond)});
    decoded.fields.push_back({util::Tr(L"Milliseconds"), std::to_wstring(time.wMilliseconds)});
    return decoded;
}

Decoded DecodeUnix(const BYTE* data, size_t size, bool milliseconds)
{
    if (size != 4 && size != 8)
    {
        return Failure(util::Tr(L"Unix time needs exactly 4 or 8 bytes."));
    }
    const uint64_t value = value_format::ReadUnsigned({data, size}, size);
    const uint64_t scale = milliseconds ? 10000ull : 10000000ull;
    if (value > (0xFFFFFFFFFFFFFFFFull - kUnixEpochTicks) / scale)
    {
        return Failure(util::Tr(L"Unix time is out of range."));
    }
    Decoded decoded;
    decoded.fields.push_back({milliseconds ? util::Tr(L"Milliseconds") : util::Tr(L"Seconds"), std::to_wstring(value)});
    if (!AppendTimeFields(kUnixEpochTicks + value * scale, &decoded.fields))
    {
        return Failure(util::Tr(L"Unix time is out of range."));
    }
    decoded.ok = true;
    return decoded;
}

Decoded DecodeGuid(const BYTE* data, size_t size)
{
    if (size != sizeof(GUID))
    {
        return Failure(util::Tr(L"A GUID needs exactly 16 bytes."));
    }
    GUID guid = {};
    std::memcpy(&guid, data, sizeof(guid));
    wchar_t text[64] = {};
    if (StringFromGUID2(guid, text, static_cast<int>(std::size(text))) == 0)
    {
        return Failure(util::Tr(L"The GUID couldn't be formatted."));
    }
    return Success({L"GUID", text});
}

bool SidFits(const BYTE* data, size_t size)
{
    if (size < 8)
    {
        return false;
    }
    const size_t count = data[1];
    return size >= 8 + count * 4;
}

Decoded DecodeSid(const BYTE* data, size_t size)
{
    if (!SidFits(data, size))
    {
        return Failure(util::Tr(L"Truncated structure."));
    }
    std::vector<BYTE> copy(data, data + size);
    PSID sid = reinterpret_cast<PSID>(copy.data());
    if (!IsValidSid(sid))
    {
        return Failure(util::Tr(L"Invalid SID."));
    }
    win32ui::UniqueLocal<LPWSTR> text;
    if (!ConvertSidToStringSidW(sid, text.put()) || !text)
    {
        return Failure(util::Tr(L"Invalid SID."));
    }
    Decoded decoded;
    decoded.ok = true;
    decoded.fields.push_back({L"SID", text.get()});
    decoded.fields.push_back({util::Tr(L"Length"), std::to_wstring(GetLengthSid(sid))});

    if (const std::wstring account = win32ui::AccountName(text.get()); account != text.get())
    {
        decoded.fields.push_back({util::Tr(L"Account"), account});
    }
    return decoded;
}

bool AclFits(const BYTE* data, size_t size, DWORD offset)
{
    if (offset == 0)
    {
        return true;
    }
    if (offset > size || size - offset < sizeof(ACL))
    {
        return false;
    }
    ACL header = {};
    std::memcpy(&header, data + offset, sizeof(header));
    return header.AclSize <= size - offset;
}

bool SidAtFits(const BYTE* data, size_t size, DWORD offset)
{
    if (offset == 0)
    {
        return true;
    }
    return offset <= size && SidFits(data + offset, size - offset);
}

Decoded DecodeSecurityDescriptor(const BYTE* data, size_t size)
{
    if (size < sizeof(SECURITY_DESCRIPTOR_RELATIVE))
    {
        return Failure(util::Tr(L"Truncated structure."));
    }
    SECURITY_DESCRIPTOR_RELATIVE header = {};
    std::memcpy(&header, data, sizeof(header));
    if ((header.Control & SE_SELF_RELATIVE) == 0)
    {
        return Failure(util::Tr(L"Not a self relative security descriptor."));
    }
    if (!SidAtFits(data, size, header.Owner) || !SidAtFits(data, size, header.Group) ||
        !AclFits(data, size, header.Dacl) || !AclFits(data, size, header.Sacl))
    {
        return Failure(util::Tr(L"Truncated structure."));
    }
    std::vector<BYTE> copy(data, data + size);
    PSECURITY_DESCRIPTOR descriptor = reinterpret_cast<PSECURITY_DESCRIPTOR>(copy.data());
    if (!IsValidSecurityDescriptor(descriptor))
    {
        return Failure(util::Tr(L"Invalid security descriptor."));
    }
    const bool dacl = (header.Control & SE_DACL_PRESENT) != 0;
    const bool sacl = (header.Control & SE_SACL_PRESENT) != 0;
    const SECURITY_INFORMATION information = (header.Owner ? OWNER_SECURITY_INFORMATION : 0) | (header.Group ? GROUP_SECURITY_INFORMATION : 0) |
                                             (dacl ? DACL_SECURITY_INFORMATION : 0) | (sacl ? SACL_SECURITY_INFORMATION : 0);
    win32ui::UniqueLocal<LPWSTR> sddl;
    if (!ConvertSecurityDescriptorToStringSecurityDescriptorW(descriptor, SDDL_REVISION_1, information, sddl.put(), nullptr) ||
        !sddl)
    {
        return Failure(util::Tr(L"The security descriptor couldn't be converted."));
    }
    const auto presence = [](bool present, DWORD offset) {
        return !present ? util::Tr(L"absent") : offset ? util::Tr(L"present")
                                                       : L"NULL";
    };
    Decoded decoded;
    decoded.ok = true;
    decoded.fields.push_back({L"SDDL", sddl.get()});
    decoded.fields.push_back({util::Tr(L"Owner"), presence(header.Owner != 0, header.Owner)});
    decoded.fields.push_back({util::Tr(L"Group"), presence(header.Group != 0, header.Group)});
    decoded.fields.push_back({L"DACL", presence(dacl, header.Dacl)});
    decoded.fields.push_back({L"SACL", presence(sacl, header.Sacl)});
    return decoded;
}

Decoded DecodeAddress(const BYTE* data, size_t size, bool ipv6)
{
    const size_t expected = ipv6 ? sizeof(IN6_ADDR) : sizeof(IN_ADDR);
    if (size != expected)
    {
        return Failure(ipv6 ? util::Tr(L"An IPv6 address needs exactly 16 bytes.") : util::Tr(L"An IPv4 address needs exactly 4 bytes."));
    }
    IN6_ADDR address = {};
    std::memcpy(&address, data, size);
    wchar_t text[INET6_ADDRSTRLEN] = {};
    if (!InetNtopW(ipv6 ? AF_INET6 : AF_INET, &address, text, std::size(text)))
    {
        return Failure(util::Tr(L"The address couldn't be formatted."));
    }
    return Success({util::Tr(L"Address"), text});
}

struct PathRule
{
    const wchar_t* key_suffix;
    bool parent;
    const wchar_t* value_name;
    DWORD type;
    size_t size;
    DecoderId id;
};

// parent rules match the keys directly below the suffix
constexpr PathRule kPathRules[] = {
    {L"\\Control\\Windows", false, L"ShutdownTime", REG_BINARY, 8, DecoderId::kFileTime},
    {L"\\Windows NT\\CurrentVersion", false, L"InstallTime", REG_QWORD, 8, DecoderId::kFileTime},
    {L"\\Windows NT\\CurrentVersion", false, L"InstallDate", REG_DWORD, 4, DecoderId::kUnixSeconds},
    {L"\\NetworkList\\Profiles", true, L"DateCreated", REG_BINARY, 16, DecoderId::kSystemTime},
    {L"\\NetworkList\\Profiles", true, L"DateLastConnected", REG_BINARY, 16, DecoderId::kSystemTime},
};

} // namespace

std::vector<TransformEntry> AvailableTransforms(DWORD type, const std::vector<BYTE>& data)
{
    std::vector<TransformEntry> entries;
    entries.push_back({TransformId::kNone, util::Tr(L"None")});
    if (HasTextForm(type, data))
    {
        entries.push_back({TransformId::kBase64, L"Base64"});
        entries.push_back({TransformId::kBase64Url, L"Base64URL"});
        entries.push_back({TransformId::kHex, util::Tr(L"Hex bytes")});
        entries.push_back({TransformId::kPercent, util::Tr(L"URI percent encoding")});
    }
    return entries;
}

std::vector<DecoderEntry> AvailableDecoders(const BYTE* data, size_t size)
{
    std::vector<DecoderEntry> entries;
    entries.push_back({DecoderId::kRawBytes, util::Tr(L"Raw bytes")});
    entries.push_back({DecoderId::kUtf8, util::Tr(L"UTF-8 text")});
    if ((size % sizeof(wchar_t)) == 0)
    {
        entries.push_back({DecoderId::kUtf16Le, util::Tr(L"UTF-16 LE text")});
        entries.push_back({DecoderId::kUtf16Be, util::Tr(L"UTF-16 BE text")});
    }
    entries.push_back({DecoderId::kAscii, util::Tr(L"ASCII text")});
    if (size == 8)
    {
        entries.push_back({DecoderId::kFileTime, util::Tr(L"Windows FILETIME")});
    }
    if (size == sizeof(SYSTEMTIME))
    {
        entries.push_back({DecoderId::kSystemTime, util::Tr(L"Windows SYSTEMTIME")});
    }
    if (size == 4 || size == 8)
    {
        entries.push_back({DecoderId::kUnixSeconds, util::Tr(L"Unix time (seconds)")});
        entries.push_back({DecoderId::kUnixMilliseconds, util::Tr(L"Unix time (milliseconds)")});
    }
    if (size == sizeof(GUID))
    {
        entries.push_back({DecoderId::kGuid, L"GUID"});
    }
    if (SidFits(data, size))
    {
        entries.push_back({DecoderId::kSid, L"SID"});
    }
    if (size >= sizeof(SECURITY_DESCRIPTOR_RELATIVE))
    {
        entries.push_back({DecoderId::kSecurityDescriptor, util::Tr(L"Security descriptor")});
    }
    if (size == sizeof(IN_ADDR))
    {
        entries.push_back({DecoderId::kIpv4, util::Tr(L"IPv4 address")});
    }
    if (size == sizeof(IN6_ADDR))
    {
        entries.push_back({DecoderId::kIpv6, util::Tr(L"IPv6 address")});
    }
    return entries;
}

bool Transform(TransformId id, DWORD type, const std::vector<BYTE>& source, std::vector<BYTE>* out, std::wstring* error)
{
    out->clear();
    error->clear();
    if (id == TransformId::kNone)
    {
        return true;
    }
    std::wstring text;
    if (!SourceText(type, source, &text, error))
    {
        return false;
    }
    switch (id)
    {
    case TransformId::kBase64:
        return TransformBase64(text, out, error);
    case TransformId::kBase64Url:
        return TransformBase64Url(text, out, error);
    case TransformId::kHex:
        return TransformHex(text, out, error);
    case TransformId::kPercent:
        return TransformPercent(text, out, error);
    default:
        break;
    }
    *error = util::Tr(L"Unknown encoding.");
    return false;
}

Decoded Decode(DecoderId id, const BYTE* data, size_t size)
{
    switch (id)
    {
    case DecoderId::kRawBytes:
        return Success({util::Tr(L"Bytes"), std::to_wstring(size)});
    case DecoderId::kUtf8:
        return DecodeUtf8(data, size);
    case DecoderId::kUtf16Le:
        return DecodeUtf16(data, size, false);
    case DecoderId::kUtf16Be:
        return DecodeUtf16(data, size, true);
    case DecoderId::kAscii:
        return DecodeAscii(data, size);
    case DecoderId::kFileTime:
        return DecodeFileTime(data, size);
    case DecoderId::kSystemTime:
        return DecodeSystemTime(data, size);
    case DecoderId::kUnixSeconds:
        return DecodeUnix(data, size, false);
    case DecoderId::kUnixMilliseconds:
        return DecodeUnix(data, size, true);
    case DecoderId::kGuid:
        return DecodeGuid(data, size);
    case DecoderId::kSid:
        return DecodeSid(data, size);
    case DecoderId::kSecurityDescriptor:
        return DecodeSecurityDescriptor(data, size);
    case DecoderId::kIpv4:
        return DecodeAddress(data, size, false);
    case DecoderId::kIpv6:
        return DecodeAddress(data, size, true);
    }
    return Failure(util::Tr(L"Unknown interpretation."));
}

DecoderId Suggest(std::wstring_view key_path, std::wstring_view value_name, DWORD type, size_t size)
{
    const std::wstring parent = registry_path::Parent(key_path);
    for (const PathRule& rule : kPathRules)
    {
        if (type == rule.type && size == rule.size && win32ui::EqualsInsensitive(value_name, rule.value_name) &&
            win32ui::EndsWithInsensitive(rule.parent ? std::wstring_view(parent) : key_path, rule.key_suffix))
        {
            return rule.id;
        }
    }
    return DecoderId::kRawBytes;
}

} // namespace regkit::value_decoder
