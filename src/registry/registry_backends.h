// Copyright (C) 2026 nohuto
// SPDX-License-Identifier: AGPL-3.0-or-later

#pragma once

#include "registry/registry_store.h"

#include <memory>

namespace regkit::registry_backend
{

namespace live
{

bool HasSubKeys(const RegistryNode& node);
bool QueryKeyInfo(const RegistryNode& node, KeyInfo* info);
LinkStatus QuerySymbolicLinkTarget(const RegistryNode& node, std::wstring* target);
KeyInspection InspectKey(const RegistryNode& node, bool want_info, bool want_source);
bool IsBrokenLink(const RegistryNode& node, std::wstring* target);
std::vector<std::wstring> EnumSubKeyNames(const RegistryNode& node, bool sorted);
bool EnumKeyStreaming(const RegistryNode& node, const RegistryStore::EnumerationOptions& options, RegistryStore::KeyEnumResult* out_info, const RegistryStore::ValueStreamCallback& value_callback, const RegistryStore::SubkeyStreamCallback& subkey_callback, DWORD max_data_size, EnumerationScratch* scratch);
bool QueryValue(const RegistryNode& node, const std::wstring& value_name, RegistryValue* out, bool* missing);
bool QueryKeyDetails(const RegistryNode& node, KeyDetails* details, bool open_link, std::wstring* link_target);
LONG CreateRegistryLink(const RegistryNode& node, const std::wstring& name, const std::wstring& nt_target, const KeyCreateOptions& options);
bool ReadKeySecurity(const RegistryNode& node, SECURITY_INFORMATION* parts, std::vector<BYTE>* descriptor, LONG* error = nullptr);
bool WriteKeySecurity(const RegistryNode& node, SECURITY_INFORMATION parts, const std::vector<BYTE>& descriptor, const FILETIME* last_write);
LONG CreateKey(const RegistryNode& node, const std::wstring& name, const KeyCreateOptions& options, bool* created_volatile);
LONG DeleteKey(const RegistryNode& node, bool* removed_any);
LONG RenameKey(const RegistryNode& node, const std::wstring& new_name);
LONG DeleteValue(const RegistryNode& node, const std::wstring& value_name);
LONG SetValue(const RegistryNode& node, const std::wstring& value_name, DWORD type, const std::vector<BYTE>& data);
LONG SetValues(const RegistryNode& node, const std::vector<RegistryValue>& values);
LONG RenameValue(const RegistryNode& node, const std::wstring& old_name, const std::wstring& new_name, bool* both_names_left);

} // namespace live

namespace offline
{

bool HasSubKeys(const RegistryNode& node);
bool QueryKeyInfo(const RegistryNode& node, KeyInfo* info);
LinkStatus QuerySymbolicLinkTarget(const RegistryNode& node, std::wstring* target);
std::vector<std::wstring> EnumSubKeyNames(const RegistryNode& node, bool sorted);
bool EnumKeyStreaming(const RegistryNode& node, const RegistryStore::EnumerationOptions& options, RegistryStore::KeyEnumResult* out_info, const RegistryStore::ValueStreamCallback& value_callback, const RegistryStore::SubkeyStreamCallback& subkey_callback, DWORD max_data_size, EnumerationScratch* scratch);
bool QueryValue(const RegistryNode& node, const std::wstring& value_name, RegistryValue* out, bool* missing);
bool QueryKeyDetails(const RegistryNode& node, KeyDetails* details, std::wstring* link_target);
LONG CreateKey(const RegistryNode& node, const std::wstring& name, const std::wstring& class_name);
LONG DeleteKey(const RegistryNode& node);
LONG RenameKey(const RegistryNode& node, const std::wstring& new_name);
LONG DeleteValue(const RegistryNode& node, const std::wstring& value_name);
LONG SetValue(const RegistryNode& node, const std::wstring& value_name, DWORD type, const std::vector<BYTE>& data);
LONG RenameValue(const RegistryNode& node, const std::wstring& old_name, const std::wstring& new_name, bool* both_names_left);
bool ReadKeySecurity(const RegistryNode& node, SECURITY_INFORMATION* parts, std::vector<BYTE>* descriptor, LONG* error = nullptr);
bool WriteKeySecurity(const RegistryNode& node, SECURITY_INFORMATION parts, const std::vector<BYTE>& descriptor);

} // namespace offline

namespace virtual_store
{

std::shared_ptr<VirtualRegistryData> FindRoot(HKEY root);

bool HasSubKeys(const VirtualRegistryData& data, const RegistryNode& node);
bool QueryKeyInfo(const VirtualRegistryData& data, const RegistryNode& node, KeyInfo* info);
std::vector<std::wstring> EnumSubKeyNames(const VirtualRegistryData& data, const RegistryNode& node, bool sorted);
bool EnumKeyStreaming(const VirtualRegistryData& data, const RegistryNode& node, const RegistryStore::EnumerationOptions& options, RegistryStore::KeyEnumResult* out_info, const RegistryStore::ValueStreamCallback& value_callback, const RegistryStore::SubkeyStreamCallback& subkey_callback, DWORD max_data_size);
bool QueryValue(const VirtualRegistryData& data, const RegistryNode& node, const std::wstring& value_name, RegistryValue* out, bool* missing);
LONG CreateKey(VirtualRegistryData& data, const RegistryNode& node, const std::wstring& name, const KeyCreateOptions& options);
LONG DeleteKey(VirtualRegistryData& data, const RegistryNode& node);
LONG RenameKey(VirtualRegistryData& data, const RegistryNode& node, const std::wstring& new_name);
LONG DeleteValue(VirtualRegistryData& data, const RegistryNode& node, const std::wstring& value_name);
LONG SetValue(VirtualRegistryData& data, const RegistryNode& node, const std::wstring& value_name, DWORD type, const std::vector<BYTE>& value_data);
LONG RenameValue(VirtualRegistryData& data, const RegistryNode& node, const std::wstring& old_name, const std::wstring& new_name);

} // namespace virtual_store
} // namespace regkit::registry_backend
