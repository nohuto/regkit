// Copyright (C) 2026 nohuto
// SPDX-License-Identifier: AGPL-3.0-or-later

#include "dialogs/security_dialog.h"

#include "registry/key_access.h"
#include "registry/registry_path.h"
#include "registry/registry_store.h"
#include "ui/feedback.h"
#include "win32/registry_native.h"
#include "win32/translation.h"

#include <win32ui/handle_owner.h>
#include <win32ui/system/error_text.h>
#include <win32ui/system/process_token.h>
#include <win32ui/system_api.h>

#include <accctrl.h>
#include <aclapi.h>
#include <aclui.h>
#include <winternl.h>

#include <cstring>
#include <optional>
#include <string>
#include <utility>
#include <vector>

namespace regkit
{

namespace
{

// aclui may pass an absolute descriptor
bool SelfRelativeCopy(PSECURITY_DESCRIPTOR descriptor, std::vector<BYTE>* copy)
{
    SECURITY_DESCRIPTOR_CONTROL control = 0;
    DWORD revision = 0;
    if (!GetSecurityDescriptorControl(descriptor, &control, &revision))
    {
        return false;
    }
    if (control & SE_SELF_RELATIVE)
    {
        const auto* bytes = static_cast<const BYTE*>(descriptor);
        copy->assign(bytes, bytes + GetSecurityDescriptorLength(descriptor));
        return true;
    }
    DWORD size = 0;
    MakeSelfRelativeSD(descriptor, nullptr, &size);
    copy->resize(size);
    return size != 0 && MakeSelfRelativeSD(descriptor, copy->data(), &size);
}

class RegistrySecurityInformation : public ISecurityInformation, public IEffectivePermission
{
  public:
    RegistrySecurityInformation(const RegistryNode& node, std::wstring object_name, bool audits, const std::function<bool()>& can_apply)
        : node_(node), object_name_(std::move(object_name)), audits_(audits), can_apply_(can_apply)
    {
        if (node.root_name.starts_with(L"\\\\"))
        {
            server_ = node.root_name.substr(0, node.root_name.find(L'\\', 2));
        }
    }

    LONG Open()
    {
        const REGSAM audit = audits_ ? ACCESS_SYSTEM_SECURITY : 0;
        win32ui::UniqueHKey key;
        for (const REGSAM rights : {REGSAM(READ_CONTROL | WRITE_DAC | WRITE_OWNER), REGSAM(READ_CONTROL | WRITE_DAC), REGSAM(READ_CONTROL | WRITE_OWNER), REGSAM(READ_CONTROL), REGSAM(WRITE_DAC | WRITE_OWNER), REGSAM(WRITE_DAC), REGSAM(WRITE_OWNER)})
        {
            for (const REGSAM access : {rights | audit, rights})
            {
                const LONG status = util::OpenRegistryPath(node_.root, node_.subkey, access | ViewOf(node_), true, &key);
                if (status == ERROR_ACCESS_DENIED || status == ERROR_PRIVILEGE_NOT_HELD)
                {
                    continue;
                }
                if (status != ERROR_SUCCESS)
                {
                    return status;
                }
                REGSAM granted = access;
                // backup and restore privileges can grant a different mask on native handles
                if (key.get() != node_.root && !(reinterpret_cast<ULONG_PTR>(key.get()) & 3))
                {
                    static const auto query = win32ui::ImportProc<decltype(&NtQueryObject)>(L"ntdll.dll", "NtQueryObject");
                    PUBLIC_OBJECT_BASIC_INFORMATION info{};
                    if (!query || query(key.get(), ObjectBasicInformation, &info, sizeof(info), nullptr) < 0)
                    {
                        return ERROR_ACCESS_DENIED;
                    }
                    granted = info.GrantedAccess;
                }
                granted_ = granted;
                key_ = std::move(key);
                return ERROR_SUCCESS;
            }
        }
        return ERROR_ACCESS_DENIED;
    }

    bool changed() const noexcept
    {
        return changed_;
    }

    HRESULT STDMETHODCALLTYPE QueryInterface(REFIID riid, void** ppv) override
    {
        if (!ppv)
        {
            return E_POINTER;
        }
        *ppv = nullptr;
        if (riid == IID_IUnknown || riid == IID_ISecurityInformation)
        {
            *ppv = static_cast<ISecurityInformation*>(this);
            AddRef();
            return S_OK;
        }
        if (riid == IID_IEffectivePermission)
        {
            *ppv = static_cast<IEffectivePermission*>(this);
            AddRef();
            return S_OK;
        }
        return E_NOINTERFACE;
    }

    ULONG STDMETHODCALLTYPE AddRef() override
    {
        return static_cast<ULONG>(InterlockedIncrement(&references_));
    }

    ULONG STDMETHODCALLTYPE Release() override
    {
        const LONG remaining = InterlockedDecrement(&references_);
        return static_cast<ULONG>(remaining < 0 ? 0 : remaining);
    }

    HRESULT STDMETHODCALLTYPE GetObjectInformation(PSI_OBJECT_INFO info) override
    {
        if (!info)
        {
            return E_POINTER;
        }
        DWORD flags = SI_ADVANCED | SI_EDIT_OWNER | SI_EDIT_PERMS | SI_EDIT_EFFECTIVE | (key_ ? SI_CONTAINER : SI_PAGE_TITLE);
        if (granted_ & ACCESS_SYSTEM_SECURITY)
        {
            flags |= SI_EDIT_AUDITS;
        }
        if (!(granted_ & (WRITE_DAC | WRITE_OWNER | ACCESS_SYSTEM_SECURITY)))
        {
            flags |= SI_READONLY;
        }
        if (!(granted_ & WRITE_OWNER))
        {
            flags |= SI_OWNER_READONLY;
        }
        info->dwFlags = flags;
        info->hInstance = nullptr;
        info->pszServerName = server_.empty() ? nullptr : server_.data();
        info->pszObjectName = const_cast<wchar_t*>(object_name_.c_str());
        info->pszPageTitle = key_ ? nullptr : const_cast<wchar_t*>(util::Tr(L"Permissions (this key only)"));
        return S_OK;
    }

    HRESULT STDMETHODCALLTYPE GetSecurity(SECURITY_INFORMATION security_info, PSECURITY_DESCRIPTOR* out_sd, BOOL) override
    {
        if (!out_sd)
        {
            return E_POINTER;
        }
        *out_sd = nullptr;
        if (!key_)
        {
            SECURITY_INFORMATION parts = security_info;
            std::vector<BYTE> stored;
            LONG error = ERROR_ACCESS_DENIED;
            if (!RegistryStore::ReadKeySecurity(node_, &parts, &stored, &error) || parts != security_info)
            {
                return HRESULT_FROM_WIN32(error);
            }
            *out_sd = LocalAlloc(LMEM_FIXED, stored.size());
            if (!*out_sd)
            {
                return E_OUTOFMEMORY;
            }
            std::memcpy(*out_sd, stored.data(), stored.size());
            return S_OK;
        }
        DWORD size = 0;
        LSTATUS status = RegGetKeySecurity(key_.get(), security_info, nullptr, &size);
        if (status != ERROR_INSUFFICIENT_BUFFER || size == 0)
        {
            return HRESULT_FROM_WIN32(status == ERROR_SUCCESS ? ERROR_INVALID_DATA : status);
        }
        win32ui::UniqueLocal<PSECURITY_DESCRIPTOR> descriptor(LocalAlloc(LPTR, size));
        if (!descriptor)
        {
            return E_OUTOFMEMORY;
        }
        status = RegGetKeySecurity(key_.get(), security_info, descriptor.get(), &size);
        if (status != ERROR_SUCCESS)
        {
            return HRESULT_FROM_WIN32(status);
        }
        *out_sd = descriptor.release();
        return S_OK;
    }

    HRESULT STDMETHODCALLTYPE SetSecurity(SECURITY_INFORMATION security_info, PSECURITY_DESCRIPTOR sd) override
    {
        if (!sd)
        {
            return E_POINTER;
        }
        if (can_apply_ && !can_apply_())
        {
            return E_ACCESSDENIED;
        }
        if (!key_)
        {
            std::vector<BYTE> descriptor;
            if (!SelfRelativeCopy(sd, &descriptor))
            {
                return HRESULT_FROM_WIN32(GetLastError());
            }
            if (!RegistryStore::WriteKeySecurity(node_, security_info, descriptor))
            {
                return E_FAIL;
            }
            changed_ = true;
            return S_OK;
        }
        if ((security_info & (OWNER_SECURITY_INFORMATION | GROUP_SECURITY_INFORMATION)) && !(granted_ & WRITE_OWNER))
        {
            return E_ACCESSDENIED;
        }
        if ((security_info & DACL_SECURITY_INFORMATION) && !(granted_ & WRITE_DAC))
        {
            return E_ACCESSDENIED;
        }
        if ((security_info & SACL_SECURITY_INFORMATION) && !(granted_ & ACCESS_SYSTEM_SECURITY))
        {
            return E_ACCESSDENIED;
        }
        PSID owner = nullptr;
        PSID group = nullptr;
        PACL dacl = nullptr;
        PACL sacl = nullptr;
        BOOL present = FALSE;
        BOOL defaulted = FALSE;
        if ((security_info & OWNER_SECURITY_INFORMATION) && !GetSecurityDescriptorOwner(sd, &owner, &defaulted))
        {
            return HRESULT_FROM_WIN32(GetLastError());
        }
        if ((security_info & GROUP_SECURITY_INFORMATION) && !GetSecurityDescriptorGroup(sd, &group, &defaulted))
        {
            return HRESULT_FROM_WIN32(GetLastError());
        }
        if ((security_info & DACL_SECURITY_INFORMATION) && (!GetSecurityDescriptorDacl(sd, &present, &dacl, &defaulted) || !present))
        {
            return HRESULT_FROM_WIN32(ERROR_INVALID_ACL);
        }
        if ((security_info & SACL_SECURITY_INFORMATION) && (!GetSecurityDescriptorSacl(sd, &present, &sacl, &defaulted) || !present))
        {
            return HRESULT_FROM_WIN32(ERROR_INVALID_ACL);
        }
        const DWORD status = SetSecurityInfo(key_.get(), SE_REGISTRY_KEY, security_info, owner, group, dacl, sacl);
        if (status != ERROR_SUCCESS)
        {
            return HRESULT_FROM_WIN32(status);
        }
        changed_ = true;
        if (security_info & OWNER_SECURITY_INFORMATION)
        {
            Open();
        }
        return S_OK;
    }

    HRESULT STDMETHODCALLTYPE GetAccessRights(const GUID*, DWORD, PSI_ACCESS* access, ULONG* count, ULONG* default_access) override
    {
        static SI_ACCESS rights[] = {
            {&GUID_NULL, KEY_CREATE_SUB_KEY, const_cast<wchar_t*>(util::Tr(L"Create")), SI_ACCESS_SPECIFIC},
            {&GUID_NULL, KEY_ENUMERATE_SUB_KEYS, const_cast<wchar_t*>(util::Tr(L"Enumerate")), SI_ACCESS_SPECIFIC},
            {&GUID_NULL, KEY_SET_VALUE, const_cast<wchar_t*>(util::Tr(L"Set Value")), SI_ACCESS_SPECIFIC},
            {&GUID_NULL, KEY_QUERY_VALUE, const_cast<wchar_t*>(util::Tr(L"Query Value")), SI_ACCESS_SPECIFIC},
            {&GUID_NULL, KEY_NOTIFY, const_cast<wchar_t*>(util::Tr(L"Notify")), SI_ACCESS_SPECIFIC},
            {&GUID_NULL, KEY_CREATE_LINK, const_cast<wchar_t*>(util::Tr(L"Create Link")), SI_ACCESS_SPECIFIC},
            {&GUID_NULL, DELETE, const_cast<wchar_t*>(util::Tr(L"Delete")), SI_ACCESS_SPECIFIC},
            {&GUID_NULL, READ_CONTROL, const_cast<wchar_t*>(util::Tr(L"Read Permissions")), SI_ACCESS_SPECIFIC},
            {&GUID_NULL, WRITE_DAC, const_cast<wchar_t*>(util::Tr(L"Change Permissions")), SI_ACCESS_SPECIFIC},
            {&GUID_NULL, WRITE_OWNER, const_cast<wchar_t*>(util::Tr(L"Take Ownership")), SI_ACCESS_SPECIFIC},
            {&GUID_NULL, KEY_ALL_ACCESS, const_cast<wchar_t*>(util::Tr(L"Full Control")), SI_ACCESS_GENERAL},
            {&GUID_NULL, KEY_WRITE, const_cast<wchar_t*>(util::Tr(L"Write")), SI_ACCESS_GENERAL},
            {&GUID_NULL, KEY_READ, const_cast<wchar_t*>(util::Tr(L"Read")), SI_ACCESS_GENERAL},
        };
        if (access)
        {
            *access = rights;
        }
        if (count)
        {
            *count = static_cast<ULONG>(_countof(rights));
        }
        if (default_access)
        {
            *default_access = 0;
        }
        return S_OK;
    }

    HRESULT STDMETHODCALLTYPE MapGeneric(const GUID*, UCHAR*, ACCESS_MASK* mask) override
    {
        if (!mask)
        {
            return E_POINTER;
        }
        GENERIC_MAPPING mapping = {};
        mapping.GenericRead = KEY_READ;
        mapping.GenericWrite = KEY_WRITE;
        mapping.GenericExecute = KEY_EXECUTE;
        mapping.GenericAll = KEY_ALL_ACCESS;
        MapGenericMask(mask, &mapping);
        return S_OK;
    }

    HRESULT STDMETHODCALLTYPE GetInheritTypes(PSI_INHERIT_TYPE* types, ULONG* count) override
    {
        static SI_INHERIT_TYPE inherit_types[] = {
            {&GUID_NULL, 0, const_cast<wchar_t*>(util::Tr(L"This key only"))},
            {&GUID_NULL, CONTAINER_INHERIT_ACE, const_cast<wchar_t*>(util::Tr(L"This key and subkeys"))},
            {&GUID_NULL, CONTAINER_INHERIT_ACE | INHERIT_ONLY_ACE, const_cast<wchar_t*>(util::Tr(L"Subkeys only"))},
        };
        if (types)
        {
            *types = inherit_types;
        }
        if (count)
        {
            *count = key_ ? static_cast<ULONG>(_countof(inherit_types)) : 1;
        }
        return S_OK;
    }

    HRESULT STDMETHODCALLTYPE PropertySheetPageCallback(HWND, UINT, SI_PAGE_TYPE) override
    {
        return S_OK;
    }

    HRESULT STDMETHODCALLTYPE GetEffectivePermission(const GUID*, PSID user, LPCWSTR, PSECURITY_DESCRIPTOR descriptor, POBJECT_TYPE_LIST* object_types, ULONG* object_type_count, PACCESS_MASK* granted_list, ULONG* granted_count) override
    {
        static OBJECT_TYPE_LIST default_types[] = {{ACCESS_OBJECT_GUID, 0, const_cast<GUID*>(&GUID_NULL)}};
        const std::optional<ACCESS_MASK> access = key_access::ForSid(descriptor, user);
        if (!access)
        {
            return E_FAIL;
        }
        auto* granted = static_cast<ACCESS_MASK*>(LocalAlloc(LPTR, sizeof(ACCESS_MASK)));
        if (!granted)
        {
            return E_OUTOFMEMORY;
        }
        *granted = *access;
        *object_types = default_types;
        *object_type_count = 1;
        *granted_list = granted;
        *granted_count = 1;
        return S_OK;
    }

  private:
    RegistryNode node_;
    win32ui::UniqueHKey key_;
    std::wstring object_name_;
    std::wstring server_;
    REGSAM granted_ = WRITE_DAC | WRITE_OWNER | ACCESS_SYSTEM_SECURITY;
    bool audits_ = false;
    const std::function<bool()>& can_apply_;
    bool changed_ = false;
    LONG references_ = 1;
};

} // namespace

bool ShowRegistryPermissions(HWND owner, const RegistryNode& node, const std::function<bool()>& can_apply)
{
    std::wstring path = registry_path::Build(node);
    if (path.empty())
    {
        return false;
    }

    const win32ui::PrivilegeScope privilege({SE_TAKE_OWNERSHIP_NAME});
    const win32ui::PrivilegeScope restore({SE_RESTORE_NAME});
    const win32ui::PrivilegeScope audit({SE_SECURITY_NAME});
    RegistrySecurityInformation info(node, path, audit.held(), can_apply);
    DWORD error = RegistryStore::IsOfflineRoot(node.root) ? ERROR_SUCCESS : info.Open();
    if (error == ERROR_SUCCESS)
    {
        error = EditSecurity(owner, &info) ? ERROR_SUCCESS : GetLastError();
    }
    if (error != ERROR_SUCCESS)
    {
        ui::ShowError(owner, util::TrDetail(L"The key's permissions couldn't be read.", path + L"\n" + win32ui::FormatWin32Error(error)));
    }
    return info.changed();
}

} // namespace regkit
