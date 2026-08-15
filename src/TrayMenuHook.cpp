#include "TrayMenuHook.h"

#include <commctrl.h>

#include <cstring>
#include <iterator>

namespace OutlookCloseToTray
{
namespace
{
constexpr wchar_t NOTIFICATION_WINDOW_CLASS_NAME[] = L"Outlook Notification Area Icon Window";
constexpr wchar_t CLOSE_OUTLOOK_MENU_TEXT[] = L"Close Outlook";
constexpr UINT CLOSE_OUTLOOK_COMMAND_IDENTIFIER = 0xDFFE;
constexpr UINT INSTALL_SUBCLASS_MESSAGE = WM_APP + 0x3A8;
constexpr UINT REMOVE_SUBCLASS_MESSAGE = WM_APP + 0x3A9;
constexpr UINT_PTR NOTIFICATION_WINDOW_SUBCLASS_IDENTIFIER = 0x4F435456;
constexpr DWORD SUBCLASS_MESSAGE_TIMEOUT_MILLISECONDS = 5000;
const wchar_t MODULE_ADDRESS_ANCHOR = L'\0';

struct NotificationWindowSearch
{
    DWORD processIdentifier;
    HWND windowHandle;
};

struct ImportAddressSearchResult
{
    void** importAddress;
    bool isDelayLoaded;
};

BOOL CALLBACK FindNotificationWindowCallback(HWND windowHandle, LPARAM longParameter) noexcept
{
    NotificationWindowSearch* search = reinterpret_cast<NotificationWindowSearch*>(longParameter);

    DWORD processIdentifier = 0;
    GetWindowThreadProcessId(windowHandle, &processIdentifier);
    if (processIdentifier != search->processIdentifier)
    {
        return TRUE;
    }

    wchar_t className[64]{};
    int classNameLength = GetClassNameW(
        windowHandle,
        className,
        static_cast<int>(std::size(className)));
    if (classNameLength == 0 || lstrcmpW(className, NOTIFICATION_WINDOW_CLASS_NAME) != 0)
    {
        return TRUE;
    }

    search->windowHandle = windowHandle;
    return FALSE;
}

HWND FindNotificationWindow(DWORD processIdentifier) noexcept
{
    NotificationWindowSearch search{};
    search.processIdentifier = processIdentifier;
    EnumWindows(FindNotificationWindowCallback, reinterpret_cast<LPARAM>(&search));
    return search.windowHandle;
}

bool IsExpectedNotificationWindow(HWND windowHandle, DWORD processIdentifier) noexcept
{
    if (windowHandle == nullptr || IsWindow(windowHandle) == FALSE)
    {
        return false;
    }

    DWORD windowProcessIdentifier = 0;
    GetWindowThreadProcessId(windowHandle, &windowProcessIdentifier);
    if (windowProcessIdentifier != processIdentifier)
    {
        return false;
    }

    wchar_t className[64]{};
    int classNameLength = GetClassNameW(
        windowHandle,
        className,
        static_cast<int>(std::size(className)));
    return classNameLength != 0 &&
        lstrcmpW(className, NOTIFICATION_WINDOW_CLASS_NAME) == 0;
}

HRESULT GetLastErrorResult() noexcept
{
    DWORD error = GetLastError();
    return error == ERROR_SUCCESS ? E_FAIL : HRESULT_FROM_WIN32(error);
}

HRESULT FindImportAddress(
    HMODULE moduleHandle,
    const char* importedModuleName,
    const char* importedFunctionName,
    ImportAddressSearchResult* searchResult) noexcept
{
    if (moduleHandle == nullptr ||
        importedModuleName == nullptr ||
        importedFunctionName == nullptr ||
        searchResult == nullptr)
    {
        return E_POINTER;
    }

    searchResult->importAddress = nullptr;
    searchResult->isDelayLoaded = false;
    BYTE* moduleBase = reinterpret_cast<BYTE*>(moduleHandle);
    const IMAGE_DOS_HEADER* DOSHeader = reinterpret_cast<const IMAGE_DOS_HEADER*>(moduleBase);
    if (DOSHeader->e_magic != IMAGE_DOS_SIGNATURE)
    {
        return HRESULT_FROM_WIN32(ERROR_BAD_EXE_FORMAT);
    }

    const IMAGE_NT_HEADERS64* NTHeaders = reinterpret_cast<const IMAGE_NT_HEADERS64*>(
        moduleBase + DOSHeader->e_lfanew);
    if (NTHeaders->Signature != IMAGE_NT_SIGNATURE ||
        NTHeaders->OptionalHeader.Magic != IMAGE_NT_OPTIONAL_HDR64_MAGIC)
    {
        return HRESULT_FROM_WIN32(ERROR_BAD_EXE_FORMAT);
    }

    bool importedModuleWasFound = false;
    const IMAGE_DATA_DIRECTORY& importDirectory =
        NTHeaders->OptionalHeader.DataDirectory[IMAGE_DIRECTORY_ENTRY_IMPORT];
    if (importDirectory.VirtualAddress != 0 && importDirectory.Size != 0)
    {
        IMAGE_IMPORT_DESCRIPTOR* importDescriptor =
            reinterpret_cast<IMAGE_IMPORT_DESCRIPTOR*>(
                moduleBase + importDirectory.VirtualAddress);
        while (importDescriptor->Name != 0)
        {
            const char* currentModuleName = reinterpret_cast<const char*>(
                moduleBase + importDescriptor->Name);
            if (_stricmp(currentModuleName, importedModuleName) != 0)
            {
                ++importDescriptor;
                continue;
            }

            importedModuleWasFound = true;
            if (importDescriptor->OriginalFirstThunk == 0 ||
                importDescriptor->FirstThunk == 0)
            {
                ++importDescriptor;
                continue;
            }

            IMAGE_THUNK_DATA64* nameEntry = reinterpret_cast<IMAGE_THUNK_DATA64*>(
                moduleBase + importDescriptor->OriginalFirstThunk);
            IMAGE_THUNK_DATA64* importEntry = reinterpret_cast<IMAGE_THUNK_DATA64*>(
                moduleBase + importDescriptor->FirstThunk);
            while (nameEntry->u1.AddressOfData != 0)
            {
                if (IMAGE_SNAP_BY_ORDINAL64(nameEntry->u1.Ordinal) == FALSE)
                {
                    const IMAGE_IMPORT_BY_NAME* importName =
                        reinterpret_cast<const IMAGE_IMPORT_BY_NAME*>(
                            moduleBase + nameEntry->u1.AddressOfData);
                    if (std::strcmp(
                            reinterpret_cast<const char*>(importName->Name),
                            importedFunctionName) == 0)
                    {
                        searchResult->importAddress =
                            reinterpret_cast<void**>(&importEntry->u1.Function);
                        return S_OK;
                    }
                }

                ++nameEntry;
                ++importEntry;
            }

            ++importDescriptor;
        }
    }

    const IMAGE_DATA_DIRECTORY& delayImportDirectory =
        NTHeaders->OptionalHeader.DataDirectory[IMAGE_DIRECTORY_ENTRY_DELAY_IMPORT];
    if (delayImportDirectory.VirtualAddress != 0 && delayImportDirectory.Size != 0)
    {
        IMAGE_DELAYLOAD_DESCRIPTOR* delayImportDescriptor =
            reinterpret_cast<IMAGE_DELAYLOAD_DESCRIPTOR*>(
                moduleBase + delayImportDirectory.VirtualAddress);
        while (delayImportDescriptor->DllNameRVA != 0)
        {
            if (delayImportDescriptor->Attributes.RvaBased == 0)
            {
                return HRESULT_FROM_WIN32(ERROR_BAD_EXE_FORMAT);
            }

            const char* currentModuleName = reinterpret_cast<const char*>(
                moduleBase + delayImportDescriptor->DllNameRVA);
            if (_stricmp(currentModuleName, importedModuleName) != 0)
            {
                ++delayImportDescriptor;
                continue;
            }

            importedModuleWasFound = true;
            if (delayImportDescriptor->ImportNameTableRVA == 0 ||
                delayImportDescriptor->ImportAddressTableRVA == 0)
            {
                ++delayImportDescriptor;
                continue;
            }

            IMAGE_THUNK_DATA64* nameEntry = reinterpret_cast<IMAGE_THUNK_DATA64*>(
                moduleBase + delayImportDescriptor->ImportNameTableRVA);
            IMAGE_THUNK_DATA64* importEntry = reinterpret_cast<IMAGE_THUNK_DATA64*>(
                moduleBase + delayImportDescriptor->ImportAddressTableRVA);
            while (nameEntry->u1.AddressOfData != 0)
            {
                if (IMAGE_SNAP_BY_ORDINAL64(nameEntry->u1.Ordinal) == FALSE)
                {
                    const IMAGE_IMPORT_BY_NAME* importName =
                        reinterpret_cast<const IMAGE_IMPORT_BY_NAME*>(
                            moduleBase + nameEntry->u1.AddressOfData);
                    if (std::strcmp(
                            reinterpret_cast<const char*>(importName->Name),
                            importedFunctionName) == 0)
                    {
                        searchResult->importAddress =
                            reinterpret_cast<void**>(&importEntry->u1.Function);
                        searchResult->isDelayLoaded = true;
                        return S_OK;
                    }
                }

                ++nameEntry;
                ++importEntry;
            }

            ++delayImportDescriptor;
        }
    }

    return HRESULT_FROM_WIN32(
        importedModuleWasFound ? ERROR_PROC_NOT_FOUND : ERROR_MOD_NOT_FOUND);
}

bool AddressBelongsToModule(HMODULE moduleHandle, const void* address) noexcept
{
    if (moduleHandle == nullptr || address == nullptr)
    {
        return false;
    }

    const BYTE* moduleBase = reinterpret_cast<const BYTE*>(moduleHandle);
    const IMAGE_DOS_HEADER* DOSHeader = reinterpret_cast<const IMAGE_DOS_HEADER*>(moduleBase);
    if (DOSHeader->e_magic != IMAGE_DOS_SIGNATURE)
    {
        return false;
    }

    const IMAGE_NT_HEADERS64* NTHeaders = reinterpret_cast<const IMAGE_NT_HEADERS64*>(
        moduleBase + DOSHeader->e_lfanew);
    if (NTHeaders->Signature != IMAGE_NT_SIGNATURE ||
        NTHeaders->OptionalHeader.Magic != IMAGE_NT_OPTIONAL_HDR64_MAGIC)
    {
        return false;
    }

    const BYTE* addressBytes = reinterpret_cast<const BYTE*>(address);
    return addressBytes >= moduleBase &&
        addressBytes < moduleBase + NTHeaders->OptionalHeader.SizeOfImage;
}

void* ResolveCallableImportAddress(
    HMODULE importingModuleHandle,
    const char* importedModuleName,
    const char* importedFunctionName,
    bool isDelayLoaded,
    void* currentAddress) noexcept
{
    if (!isDelayLoaded || !AddressBelongsToModule(importingModuleHandle, currentAddress))
    {
        return currentAddress;
    }

    HMODULE importedModuleHandle = GetModuleHandleA(importedModuleName);
    if (importedModuleHandle == nullptr)
    {
        return nullptr;
    }

    return reinterpret_cast<void*>(
        GetProcAddress(importedModuleHandle, importedFunctionName));
}

HRESULT ReplaceImportAddress(
    void** importAddress,
    void* replacementAddress,
    void** previousAddress) noexcept
{
    DWORD previousProtection = 0;
    if (VirtualProtect(
            importAddress,
            sizeof(void*),
            PAGE_READWRITE,
            &previousProtection) == FALSE)
    {
        return GetLastErrorResult();
    }

    *previousAddress = InterlockedExchangePointer(
        reinterpret_cast<void* volatile*>(importAddress),
        replacementAddress);

    DWORD ignoredProtection = 0;
    BOOL restoredProtection = VirtualProtect(
        importAddress,
        sizeof(void*),
        previousProtection,
        &ignoredProtection);
    FlushInstructionCache(GetCurrentProcess(), importAddress, sizeof(void*));
    return restoredProtection == FALSE ? GetLastErrorResult() : S_OK;
}

void RestoreImportAddress(
    void** importAddress,
    void* replacementAddress,
    void* originalAddress) noexcept
{
    if (importAddress == nullptr || replacementAddress == nullptr || originalAddress == nullptr)
    {
        return;
    }

    DWORD previousProtection = 0;
    if (VirtualProtect(
            importAddress,
            sizeof(void*),
            PAGE_READWRITE,
            &previousProtection) == FALSE)
    {
        return;
    }

    InterlockedCompareExchangePointer(
        reinterpret_cast<void* volatile*>(importAddress),
        originalAddress,
        replacementAddress);

    DWORD ignoredProtection = 0;
    VirtualProtect(
        importAddress,
        sizeof(void*),
        previousProtection,
        &ignoredProtection);
    FlushInstructionCache(GetCurrentProcess(), importAddress, sizeof(void*));
}

bool MenuContainsCloseCommand(HMENU menuHandle) noexcept
{
    wchar_t menuText[64]{};
    MENUITEMINFOW menuItemInformation{};
    menuItemInformation.cbSize = sizeof(menuItemInformation);
    menuItemInformation.fMask = MIIM_STRING;
    menuItemInformation.dwTypeData = menuText;
    menuItemInformation.cch = static_cast<UINT>(std::size(menuText));
    if (GetMenuItemInfoW(
            menuHandle,
            CLOSE_OUTLOOK_COMMAND_IDENTIFIER,
            FALSE,
            &menuItemInformation) == FALSE)
    {
        return false;
    }

    return lstrcmpW(menuText, CLOSE_OUTLOOK_MENU_TEXT) == 0;
}

bool MenuContainsCommand(HMENU menuHandle, UINT commandIdentifier) noexcept
{
    MENUITEMINFOW menuItemInformation{};
    menuItemInformation.cbSize = sizeof(menuItemInformation);
    menuItemInformation.fMask = MIIM_ID;
    return GetMenuItemInfoW(
               menuHandle,
               commandIdentifier,
               FALSE,
               &menuItemInformation) != FALSE;
}

bool LastMenuItemIsSeparator(HMENU menuHandle, int menuItemCount) noexcept
{
    if (menuItemCount <= 0)
    {
        return false;
    }

    MENUITEMINFOW menuItemInformation{};
    menuItemInformation.cbSize = sizeof(menuItemInformation);
    menuItemInformation.fMask = MIIM_FTYPE;
    if (GetMenuItemInfoW(
            menuHandle,
            static_cast<UINT>(menuItemCount - 1),
            TRUE,
            &menuItemInformation) == FALSE)
    {
        return false;
    }

    return (menuItemInformation.fType & MFT_SEPARATOR) != 0;
}
}

std::atomic<TrayMenuHook*> TrayMenuHook::s_activeHook{nullptr};
std::atomic<ULONG> TrayMenuHook::s_activeCallbackCount{0};
std::atomic<TrayMenuHook::TrackPopupMenuFunction>
    TrayMenuHook::s_originalTrackPopupMenu{nullptr};
std::atomic<TrayMenuHook::TrackPopupMenuExFunction>
    TrayMenuHook::s_originalTrackPopupMenuEx{nullptr};

TrayMenuHook::TrayMenuHook(
    QuitRequestCallback quitRequestCallback,
    void* callbackData) noexcept
    : quitRequestCallback_(quitRequestCallback),
      callbackData_(callbackData)
{
}

TrayMenuHook::~TrayMenuHook() noexcept
{
    Detach();
}

HRESULT TrayMenuHook::Attach(
    DWORD processIdentifier,
    HMODULE popupMenuModuleHandle)
{
    if (processIdentifier == 0 || processIdentifier != GetCurrentProcessId())
    {
        return E_INVALIDARG;
    }

    if (windowEventHook_ != nullptr)
    {
        HRESULT popupResult = EnsurePopupMenuHooks(popupMenuModuleHandle);
        HRESULT windowResult = EnsureNotificationWindowSubclass();
        if (FAILED(popupResult) && popupResult != HRESULT_FROM_WIN32(ERROR_MOD_NOT_FOUND))
        {
            return popupResult;
        }
        return windowResult == HRESULT_FROM_WIN32(ERROR_NOT_FOUND) ? S_FALSE : windowResult;
    }

    Detach();
    processIdentifier_ = processIdentifier;
    popupMenuModuleHandle_ = popupMenuModuleHandle;

    TrayMenuHook* expectedHook = nullptr;
    if (!s_activeHook.compare_exchange_strong(
            expectedHook,
            this,
            std::memory_order_acq_rel,
            std::memory_order_acquire))
    {
        processIdentifier_ = 0;
        popupMenuModuleHandle_ = nullptr;
        return HRESULT_FROM_WIN32(ERROR_ALREADY_EXISTS);
    }

    windowEventHook_ = SetWinEventHook(
        EVENT_OBJECT_CREATE,
        EVENT_OBJECT_CREATE,
        nullptr,
        WindowEventProcedure,
        processIdentifier_,
        0,
        WINEVENT_OUTOFCONTEXT);
    if (windowEventHook_ == nullptr)
    {
        HRESULT result = GetLastErrorResult();
        Detach();
        return result;
    }

    HRESULT popupResult = EnsurePopupMenuHooks(popupMenuModuleHandle_);
    if (FAILED(popupResult) && popupResult != HRESULT_FROM_WIN32(ERROR_MOD_NOT_FOUND))
    {
        Detach();
        return popupResult;
    }

    HRESULT windowResult = EnsureNotificationWindowSubclass();
    if (windowResult == HRESULT_FROM_WIN32(ERROR_NOT_FOUND))
    {
        return S_OK;
    }
    if (FAILED(windowResult))
    {
        Detach();
        return windowResult;
    }

    return S_OK;
}

void TrayMenuHook::Detach() noexcept
{
    TrayMenuHook* expectedHook = this;
    s_activeHook.compare_exchange_strong(
        expectedHook,
        nullptr,
        std::memory_order_acq_rel,
        std::memory_order_acquire);

    if (windowEventHook_ != nullptr)
    {
        UnhookWinEvent(windowEventHook_);
        windowEventHook_ = nullptr;
    }

    AcquireSRWLockExclusive(&popupMenuHookLock_);
    RestorePopupMenuHooks();
    ReleaseSRWLockExclusive(&popupMenuHookLock_);

    AcquireSRWLockExclusive(&installationLock_);
    HWND windowHandle = notificationWindowHandle_.exchange(
        nullptr,
        std::memory_order_acq_rel);
    if (windowHandle != nullptr && IsWindow(windowHandle) != FALSE)
    {
        DWORD_PTR messageResult = 0;
        SendMessageTimeoutW(
            windowHandle,
            REMOVE_SUBCLASS_MESSAGE,
            0,
            0,
            SMTO_ABORTIFHUNG | SMTO_BLOCK,
            SUBCLASS_MESSAGE_TIMEOUT_MILLISECONDS,
            &messageResult);
    }
    pendingInstallationWindowHandle_.store(nullptr, std::memory_order_release);
    ReleaseSRWLockExclusive(&installationLock_);

    while (s_activeCallbackCount.load(std::memory_order_acquire) != 0)
    {
        if (SwitchToThread() == FALSE)
        {
            Sleep(1);
        }
    }

    pendingInstallationResult_.store(E_PENDING, std::memory_order_release);
    popupMenuModuleHandle_ = nullptr;
    processIdentifier_ = 0;
}

LRESULT CALLBACK TrayMenuHook::InstallationHookProcedure(
    int hookCode,
    WPARAM wordParameter,
    LPARAM longParameter)
{
    TrayMenuHook* trayMenuHook = BeginHookCallback();
    if (trayMenuHook != nullptr && hookCode == HC_ACTION && longParameter != 0)
    {
        const CWPSTRUCT* message = reinterpret_cast<const CWPSTRUCT*>(longParameter);
        HWND pendingWindowHandle = trayMenuHook->pendingInstallationWindowHandle_.load(
            std::memory_order_acquire);
        if (message->message == INSTALL_SUBCLASS_MESSAGE &&
            message->hwnd == pendingWindowHandle)
        {
            SetLastError(ERROR_SUCCESS);
            BOOL wasSubclassed = SetWindowSubclass(
                pendingWindowHandle,
                NotificationWindowSubclassProcedure,
                NOTIFICATION_WINDOW_SUBCLASS_IDENTIFIER,
                reinterpret_cast<DWORD_PTR>(trayMenuHook));
            trayMenuHook->pendingInstallationResult_.store(
                wasSubclassed == FALSE ? GetLastErrorResult() : S_OK,
                std::memory_order_release);
        }
    }

    LRESULT nextHookResult = CallNextHookEx(
        nullptr,
        hookCode,
        wordParameter,
        longParameter);
    EndHookCallback();
    return nextHookResult;
}

void CALLBACK TrayMenuHook::WindowEventProcedure(
    HWINEVENTHOOK eventHook,
    DWORD event,
    HWND windowHandle,
    LONG objectIdentifier,
    LONG childIdentifier,
    DWORD eventThreadIdentifier,
    DWORD eventTimeMilliseconds)
{
    UNREFERENCED_PARAMETER(eventHook);
    UNREFERENCED_PARAMETER(eventThreadIdentifier);
    UNREFERENCED_PARAMETER(eventTimeMilliseconds);

    TrayMenuHook* trayMenuHook = BeginHookCallback();
    if (trayMenuHook != nullptr)
    {
        trayMenuHook->HandleWindowEvent(
            event,
            windowHandle,
            objectIdentifier,
            childIdentifier);
    }
    EndHookCallback();
}

LRESULT CALLBACK TrayMenuHook::NotificationWindowSubclassProcedure(
    HWND windowHandle,
    UINT message,
    WPARAM wordParameter,
    LPARAM longParameter,
    UINT_PTR subclassIdentifier,
    DWORD_PTR referenceData)
{
    UNREFERENCED_PARAMETER(subclassIdentifier);

    s_activeCallbackCount.fetch_add(1, std::memory_order_acq_rel);
    TrayMenuHook* trayMenuHook = reinterpret_cast<TrayMenuHook*>(referenceData);

    if (message == REMOVE_SUBCLASS_MESSAGE)
    {
        RemoveWindowSubclass(
            windowHandle,
            NotificationWindowSubclassProcedure,
            NOTIFICATION_WINDOW_SUBCLASS_IDENTIFIER);
        s_activeCallbackCount.fetch_sub(1, std::memory_order_acq_rel);
        return 0;
    }

    if (message == WM_NCDESTROY)
    {
        RemoveWindowSubclass(
            windowHandle,
            NotificationWindowSubclassProcedure,
            NOTIFICATION_WINDOW_SUBCLASS_IDENTIFIER);
        HWND expectedWindowHandle = windowHandle;
        trayMenuHook->notificationWindowHandle_.compare_exchange_strong(
            expectedWindowHandle,
            nullptr,
            std::memory_order_acq_rel,
            std::memory_order_acquire);
    }

    bool isCloseCommand =
        s_activeHook.load(std::memory_order_acquire) == trayMenuHook &&
        message == WM_COMMAND &&
        HIWORD(wordParameter) == 0 &&
        longParameter == 0 &&
        LOWORD(wordParameter) == CLOSE_OUTLOOK_COMMAND_IDENTIFIER;
    if (isCloseCommand)
    {
        trayMenuHook->RequestQuit();
        s_activeCallbackCount.fetch_sub(1, std::memory_order_acq_rel);
        return 0;
    }

    LRESULT result = DefSubclassProc(windowHandle, message, wordParameter, longParameter);
    s_activeCallbackCount.fetch_sub(1, std::memory_order_acq_rel);
    return result;
}

BOOL WINAPI TrayMenuHook::TrackPopupMenuHook(
    HMENU menuHandle,
    UINT flags,
    int horizontalPosition,
    int verticalPosition,
    int reserved,
    HWND ownerWindowHandle,
    const RECT* excludedRectangle)
{
    TrayMenuHook* trayMenuHook = BeginHookCallback();
    TrackPopupMenuFunction originalFunction =
        s_originalTrackPopupMenu.load(std::memory_order_acquire);

    BOOL menuResult = FALSE;
    if (originalFunction == nullptr)
    {
        SetLastError(ERROR_PROC_NOT_FOUND);
    }
    else if (trayMenuHook == nullptr)
    {
        menuResult = originalFunction(
            menuHandle,
            flags,
            horizontalPosition,
            verticalPosition,
            reserved,
            ownerWindowHandle,
            excludedRectangle);
    }
    else
    {
        menuResult = trayMenuHook->InvokeTrackPopupMenu(
            originalFunction,
            menuHandle,
            flags,
            horizontalPosition,
            verticalPosition,
            reserved,
            ownerWindowHandle,
            excludedRectangle);
    }

    EndHookCallback();
    return menuResult;
}

BOOL WINAPI TrayMenuHook::TrackPopupMenuExHook(
    HMENU menuHandle,
    UINT flags,
    int horizontalPosition,
    int verticalPosition,
    HWND ownerWindowHandle,
    LPTPMPARAMS parameters)
{
    TrayMenuHook* trayMenuHook = BeginHookCallback();
    TrackPopupMenuExFunction originalFunction =
        s_originalTrackPopupMenuEx.load(std::memory_order_acquire);

    BOOL menuResult = FALSE;
    if (originalFunction == nullptr)
    {
        SetLastError(ERROR_PROC_NOT_FOUND);
    }
    else if (trayMenuHook == nullptr)
    {
        menuResult = originalFunction(
            menuHandle,
            flags,
            horizontalPosition,
            verticalPosition,
            ownerWindowHandle,
            parameters);
    }
    else
    {
        menuResult = trayMenuHook->InvokeTrackPopupMenuEx(
            originalFunction,
            menuHandle,
            flags,
            horizontalPosition,
            verticalPosition,
            ownerWindowHandle,
            parameters);
    }

    EndHookCallback();
    return menuResult;
}

TrayMenuHook* TrayMenuHook::BeginHookCallback() noexcept
{
    s_activeCallbackCount.fetch_add(1, std::memory_order_acq_rel);
    return s_activeHook.load(std::memory_order_acquire);
}

void TrayMenuHook::EndHookCallback() noexcept
{
    s_activeCallbackCount.fetch_sub(1, std::memory_order_acq_rel);
}

HRESULT TrayMenuHook::EnsureNotificationWindowSubclass() noexcept
{
    HWND existingWindowHandle = notificationWindowHandle_.load(std::memory_order_acquire);
    if (IsExpectedNotificationWindow(existingWindowHandle, processIdentifier_))
    {
        return S_FALSE;
    }

    HWND windowHandle = FindNotificationWindow(processIdentifier_);
    if (windowHandle == nullptr)
    {
        return HRESULT_FROM_WIN32(ERROR_NOT_FOUND);
    }

    return InstallNotificationWindowSubclass(windowHandle);
}

HRESULT TrayMenuHook::InstallNotificationWindowSubclass(HWND windowHandle) noexcept
{
    if (!IsExpectedNotificationWindow(windowHandle, processIdentifier_))
    {
        return E_INVALIDARG;
    }

    AcquireSRWLockExclusive(&installationLock_);
    if (s_activeHook.load(std::memory_order_acquire) != this)
    {
        ReleaseSRWLockExclusive(&installationLock_);
        return HRESULT_FROM_WIN32(ERROR_OPERATION_ABORTED);
    }

    HWND existingWindowHandle = notificationWindowHandle_.load(std::memory_order_acquire);
    if (existingWindowHandle == windowHandle && IsWindow(windowHandle) != FALSE)
    {
        ReleaseSRWLockExclusive(&installationLock_);
        return S_FALSE;
    }

    DWORD windowProcessIdentifier = 0;
    DWORD windowThreadIdentifier = GetWindowThreadProcessId(
        windowHandle,
        &windowProcessIdentifier);
    if (windowThreadIdentifier == 0 || windowProcessIdentifier != processIdentifier_)
    {
        ReleaseSRWLockExclusive(&installationLock_);
        return HRESULT_FROM_WIN32(ERROR_NOT_FOUND);
    }

    HMODULE moduleHandle = nullptr;
    BOOL foundModule = GetModuleHandleExW(
        GET_MODULE_HANDLE_EX_FLAG_FROM_ADDRESS |
            GET_MODULE_HANDLE_EX_FLAG_UNCHANGED_REFCOUNT,
        &MODULE_ADDRESS_ANCHOR,
        &moduleHandle);
    if (foundModule == FALSE)
    {
        HRESULT result = GetLastErrorResult();
        ReleaseSRWLockExclusive(&installationLock_);
        return result;
    }

    pendingInstallationWindowHandle_.store(windowHandle, std::memory_order_release);
    pendingInstallationResult_.store(E_PENDING, std::memory_order_release);

    HHOOK installationHook = SetWindowsHookExW(
        WH_CALLWNDPROC,
        InstallationHookProcedure,
        moduleHandle,
        windowThreadIdentifier);
    if (installationHook == nullptr)
    {
        HRESULT result = GetLastErrorResult();
        pendingInstallationWindowHandle_.store(nullptr, std::memory_order_release);
        ReleaseSRWLockExclusive(&installationLock_);
        return result;
    }

    DWORD_PTR messageResult = 0;
    SetLastError(ERROR_SUCCESS);
    LRESULT wasMessageDelivered = SendMessageTimeoutW(
        windowHandle,
        INSTALL_SUBCLASS_MESSAGE,
        0,
        0,
        SMTO_ABORTIFHUNG | SMTO_BLOCK,
        SUBCLASS_MESSAGE_TIMEOUT_MILLISECONDS,
        &messageResult);
    DWORD messageError = GetLastError();
    UnhookWindowsHookEx(installationHook);

    HRESULT result = pendingInstallationResult_.load(std::memory_order_acquire);
    pendingInstallationWindowHandle_.store(nullptr, std::memory_order_release);
    if (wasMessageDelivered == 0)
    {
        result = messageError == ERROR_SUCCESS ? E_FAIL : HRESULT_FROM_WIN32(messageError);
    }
    if (SUCCEEDED(result))
    {
        notificationWindowHandle_.store(windowHandle, std::memory_order_release);
    }

    ReleaseSRWLockExclusive(&installationLock_);
    return result;
}

HRESULT TrayMenuHook::EnsurePopupMenuHooks(HMODULE popupMenuModuleHandle) noexcept
{
    AcquireSRWLockExclusive(&popupMenuHookLock_);
    if (trackPopupMenuImportAddress_ != nullptr ||
        trackPopupMenuExImportAddress_ != nullptr)
    {
        ReleaseSRWLockExclusive(&popupMenuHookLock_);
        return S_FALSE;
    }

    if (popupMenuModuleHandle != nullptr)
    {
        popupMenuModuleHandle_ = popupMenuModuleHandle;
    }
    if (popupMenuModuleHandle_ == nullptr)
    {
        popupMenuModuleHandle_ = GetModuleHandleW(nullptr);
    }
    if (popupMenuModuleHandle_ == nullptr)
    {
        ReleaseSRWLockExclusive(&popupMenuHookLock_);
        return HRESULT_FROM_WIN32(ERROR_MOD_NOT_FOUND);
    }

    ImportAddressSearchResult trackPopupMenuImport{};
    HRESULT trackPopupMenuResult = FindImportAddress(
        popupMenuModuleHandle_,
        "USER32.dll",
        "TrackPopupMenu",
        &trackPopupMenuImport);

    ImportAddressSearchResult trackPopupMenuExImport{};
    HRESULT trackPopupMenuExResult = FindImportAddress(
        popupMenuModuleHandle_,
        "USER32.dll",
        "TrackPopupMenuEx",
        &trackPopupMenuExImport);
    if (FAILED(trackPopupMenuResult) && FAILED(trackPopupMenuExResult))
    {
        ReleaseSRWLockExclusive(&popupMenuHookLock_);
        return HRESULT_FROM_WIN32(ERROR_PROC_NOT_FOUND);
    }

    if (SUCCEEDED(trackPopupMenuResult))
    {
        void** trackPopupMenuImportAddress = trackPopupMenuImport.importAddress;
        TrackPopupMenuFunction anticipatedOriginalFunction =
            reinterpret_cast<TrackPopupMenuFunction>(ResolveCallableImportAddress(
                popupMenuModuleHandle_,
                "USER32.dll",
                "TrackPopupMenu",
                trackPopupMenuImport.isDelayLoaded,
                *trackPopupMenuImportAddress));
        if (anticipatedOriginalFunction == nullptr)
        {
            ReleaseSRWLockExclusive(&popupMenuHookLock_);
            return HRESULT_FROM_WIN32(ERROR_PROC_NOT_FOUND);
        }
        s_originalTrackPopupMenu.store(
            anticipatedOriginalFunction,
            std::memory_order_release);

        void* originalAddress = nullptr;
        HRESULT result = ReplaceImportAddress(
            trackPopupMenuImportAddress,
            reinterpret_cast<void*>(TrackPopupMenuHook),
            &originalAddress);
        if (FAILED(result))
        {
            RestoreImportAddress(
                trackPopupMenuImportAddress,
                reinterpret_cast<void*>(TrackPopupMenuHook),
                originalAddress);
            ReleaseSRWLockExclusive(&popupMenuHookLock_);
            return result;
        }

        trackPopupMenuImportAddress_ = trackPopupMenuImportAddress;
        previousTrackPopupMenuAddress_ = originalAddress;
        s_originalTrackPopupMenu.store(
            reinterpret_cast<TrackPopupMenuFunction>(ResolveCallableImportAddress(
                popupMenuModuleHandle_,
                "USER32.dll",
                "TrackPopupMenu",
                trackPopupMenuImport.isDelayLoaded,
                originalAddress)),
            std::memory_order_release);
    }

    if (SUCCEEDED(trackPopupMenuExResult))
    {
        void** trackPopupMenuExImportAddress = trackPopupMenuExImport.importAddress;
        TrackPopupMenuExFunction anticipatedOriginalFunction =
            reinterpret_cast<TrackPopupMenuExFunction>(ResolveCallableImportAddress(
                popupMenuModuleHandle_,
                "USER32.dll",
                "TrackPopupMenuEx",
                trackPopupMenuExImport.isDelayLoaded,
                *trackPopupMenuExImportAddress));
        if (anticipatedOriginalFunction == nullptr)
        {
            RestorePopupMenuHooks();
            ReleaseSRWLockExclusive(&popupMenuHookLock_);
            return HRESULT_FROM_WIN32(ERROR_PROC_NOT_FOUND);
        }
        s_originalTrackPopupMenuEx.store(
            anticipatedOriginalFunction,
            std::memory_order_release);

        void* originalAddress = nullptr;
        HRESULT result = ReplaceImportAddress(
            trackPopupMenuExImportAddress,
            reinterpret_cast<void*>(TrackPopupMenuExHook),
            &originalAddress);
        if (FAILED(result))
        {
            RestoreImportAddress(
                trackPopupMenuExImportAddress,
                reinterpret_cast<void*>(TrackPopupMenuExHook),
                originalAddress);
            RestorePopupMenuHooks();
            ReleaseSRWLockExclusive(&popupMenuHookLock_);
            return result;
        }

        trackPopupMenuExImportAddress_ = trackPopupMenuExImportAddress;
        previousTrackPopupMenuExAddress_ = originalAddress;
        s_originalTrackPopupMenuEx.store(
            reinterpret_cast<TrackPopupMenuExFunction>(ResolveCallableImportAddress(
                popupMenuModuleHandle_,
                "USER32.dll",
                "TrackPopupMenuEx",
                trackPopupMenuExImport.isDelayLoaded,
                originalAddress)),
            std::memory_order_release);
    }

    ReleaseSRWLockExclusive(&popupMenuHookLock_);
    return S_OK;
}

void TrayMenuHook::RestorePopupMenuHooks() noexcept
{
    if (trackPopupMenuExImportAddress_ != nullptr)
    {
        RestoreImportAddress(
            trackPopupMenuExImportAddress_,
            reinterpret_cast<void*>(TrackPopupMenuExHook),
            previousTrackPopupMenuExAddress_);
        trackPopupMenuExImportAddress_ = nullptr;
        previousTrackPopupMenuExAddress_ = nullptr;
    }

    if (trackPopupMenuImportAddress_ != nullptr)
    {
        RestoreImportAddress(
            trackPopupMenuImportAddress_,
            reinterpret_cast<void*>(TrackPopupMenuHook),
            previousTrackPopupMenuAddress_);
        trackPopupMenuImportAddress_ = nullptr;
        previousTrackPopupMenuAddress_ = nullptr;
    }
}

void TrayMenuHook::HandleWindowEvent(
    DWORD event,
    HWND windowHandle,
    LONG objectIdentifier,
    LONG childIdentifier) noexcept
{
    if (event != EVENT_OBJECT_CREATE ||
        objectIdentifier != OBJID_WINDOW ||
        childIdentifier != CHILDID_SELF ||
        !IsExpectedNotificationWindow(windowHandle, processIdentifier_))
    {
        return;
    }

    HRESULT popupResult = EnsurePopupMenuHooks(nullptr);
    if (FAILED(popupResult))
    {
        OutputDebugStringW(L"OutlookCloseToTray: Failed to hook Outlook's native tray popup.\n");
    }

    HRESULT windowResult = InstallNotificationWindowSubclass(windowHandle);
    if (FAILED(windowResult))
    {
        OutputDebugStringW(L"OutlookCloseToTray: Failed to subclass the notification-area window.\n");
    }
}

BOOL TrayMenuHook::InvokeTrackPopupMenu(
    TrackPopupMenuFunction originalFunction,
    HMENU menuHandle,
    UINT flags,
    int horizontalPosition,
    int verticalPosition,
    int reserved,
    HWND ownerWindowHandle,
    const RECT* excludedRectangle) noexcept
{
    bool isNotificationMenu = IsNotificationMenuCall(ownerWindowHandle);
    if (isNotificationMenu && FAILED(AddCloseCommand(menuHandle)))
    {
        isNotificationMenu = false;
        OutputDebugStringW(L"OutlookCloseToTray: Failed to add the Close Outlook command.\n");
    }

    BOOL result = originalFunction(
        menuHandle,
        flags,
        horizontalPosition,
        verticalPosition,
        reserved,
        ownerWindowHandle,
        excludedRectangle);
    if (isNotificationMenu &&
        (flags & TPM_RETURNCMD) != 0 &&
        static_cast<UINT>(result) == CLOSE_OUTLOOK_COMMAND_IDENTIFIER)
    {
        RequestQuit();
        return FALSE;
    }
    return result;
}

BOOL TrayMenuHook::InvokeTrackPopupMenuEx(
    TrackPopupMenuExFunction originalFunction,
    HMENU menuHandle,
    UINT flags,
    int horizontalPosition,
    int verticalPosition,
    HWND ownerWindowHandle,
    LPTPMPARAMS parameters) noexcept
{
    bool isNotificationMenu = IsNotificationMenuCall(ownerWindowHandle);
    if (isNotificationMenu && FAILED(AddCloseCommand(menuHandle)))
    {
        isNotificationMenu = false;
        OutputDebugStringW(L"OutlookCloseToTray: Failed to add the Close Outlook command.\n");
    }

    BOOL result = originalFunction(
        menuHandle,
        flags,
        horizontalPosition,
        verticalPosition,
        ownerWindowHandle,
        parameters);
    if (isNotificationMenu &&
        (flags & TPM_RETURNCMD) != 0 &&
        static_cast<UINT>(result) == CLOSE_OUTLOOK_COMMAND_IDENTIFIER)
    {
        RequestQuit();
        return FALSE;
    }
    return result;
}

bool TrayMenuHook::IsNotificationMenuCall(HWND ownerWindowHandle) const noexcept
{
    HWND notificationWindowHandle = notificationWindowHandle_.load(std::memory_order_acquire);
    if (notificationWindowHandle == nullptr || IsWindow(notificationWindowHandle) == FALSE)
    {
        return false;
    }

    DWORD processIdentifier = 0;
    DWORD threadIdentifier = GetWindowThreadProcessId(
        notificationWindowHandle,
        &processIdentifier);
    return processIdentifier == processIdentifier_ &&
        (ownerWindowHandle == notificationWindowHandle ||
            GetCurrentThreadId() == threadIdentifier);
}

HRESULT TrayMenuHook::AddCloseCommand(HMENU menuHandle) noexcept
{
    if (menuHandle == nullptr || IsMenu(menuHandle) == FALSE)
    {
        return E_INVALIDARG;
    }
    if (MenuContainsCloseCommand(menuHandle))
    {
        return S_FALSE;
    }
    if (MenuContainsCommand(menuHandle, CLOSE_OUTLOOK_COMMAND_IDENTIFIER))
    {
        return HRESULT_FROM_WIN32(ERROR_ALREADY_EXISTS);
    }

    int menuItemCount = GetMenuItemCount(menuHandle);
    if (menuItemCount < 0)
    {
        return GetLastErrorResult();
    }

    bool insertedSeparator = menuItemCount > 0 &&
        !LastMenuItemIsSeparator(menuHandle, menuItemCount);
    if (insertedSeparator && AppendMenuW(menuHandle, MF_SEPARATOR, 0, nullptr) == FALSE)
    {
        return GetLastErrorResult();
    }

    if (AppendMenuW(
            menuHandle,
            MF_STRING | MF_ENABLED,
            CLOSE_OUTLOOK_COMMAND_IDENTIFIER,
            CLOSE_OUTLOOK_MENU_TEXT) == FALSE)
    {
        HRESULT result = GetLastErrorResult();
        if (insertedSeparator)
        {
            RemoveMenu(menuHandle, static_cast<UINT>(menuItemCount), MF_BYPOSITION);
        }
        return result;
    }

    return S_OK;
}

void TrayMenuHook::RequestQuit() noexcept
{
    if (quitRequestCallback_ != nullptr)
    {
        quitRequestCallback_(callbackData_);
    }
}
}
