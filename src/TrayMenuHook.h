#pragma once

#include <windows.h>

#include <atomic>

namespace OutlookCloseToTray
{
/// <summary>Adds an application-quit command to Outlook's native tray menu.</summary>
class TrayMenuHook final
{
public:
    using QuitRequestCallback = void (*)(void* callbackData) noexcept;

    TrayMenuHook(QuitRequestCallback quitRequestCallback, void* callbackData) noexcept;
    TrayMenuHook(const TrayMenuHook&) = delete;
    TrayMenuHook& operator=(const TrayMenuHook&) = delete;
    ~TrayMenuHook() noexcept;

    /// <summary>Hooks Outlook's native tray popup and notification window.</summary>
    HRESULT Attach(DWORD processIdentifier, HMODULE popupMenuModuleHandle = nullptr);

    /// <summary>Removes the popup hook and notification-window subclass.</summary>
    void Detach() noexcept;

private:
    using TrackPopupMenuFunction = BOOL (WINAPI*)(
        HMENU menuHandle,
        UINT flags,
        int horizontalPosition,
        int verticalPosition,
        int reserved,
        HWND ownerWindowHandle,
        const RECT* excludedRectangle);

    using TrackPopupMenuExFunction = BOOL (WINAPI*)(
        HMENU menuHandle,
        UINT flags,
        int horizontalPosition,
        int verticalPosition,
        HWND ownerWindowHandle,
        LPTPMPARAMS parameters);

    static LRESULT CALLBACK InstallationHookProcedure(
        int hookCode,
        WPARAM wordParameter,
        LPARAM longParameter);

    static void CALLBACK WindowEventProcedure(
        HWINEVENTHOOK eventHook,
        DWORD event,
        HWND windowHandle,
        LONG objectIdentifier,
        LONG childIdentifier,
        DWORD eventThreadIdentifier,
        DWORD eventTimeMilliseconds);

    static LRESULT CALLBACK NotificationWindowSubclassProcedure(
        HWND windowHandle,
        UINT message,
        WPARAM wordParameter,
        LPARAM longParameter,
        UINT_PTR subclassIdentifier,
        DWORD_PTR referenceData);

    static BOOL WINAPI TrackPopupMenuHook(
        HMENU menuHandle,
        UINT flags,
        int horizontalPosition,
        int verticalPosition,
        int reserved,
        HWND ownerWindowHandle,
        const RECT* excludedRectangle);

    static BOOL WINAPI TrackPopupMenuExHook(
        HMENU menuHandle,
        UINT flags,
        int horizontalPosition,
        int verticalPosition,
        HWND ownerWindowHandle,
        LPTPMPARAMS parameters);

    static TrayMenuHook* BeginHookCallback() noexcept;
    static void EndHookCallback() noexcept;

    HRESULT EnsureNotificationWindowSubclass() noexcept;
    HRESULT InstallNotificationWindowSubclass(HWND windowHandle) noexcept;
    HRESULT EnsurePopupMenuHooks(HMODULE popupMenuModuleHandle) noexcept;
    void RestorePopupMenuHooks() noexcept;
    void HandleWindowEvent(
        DWORD event,
        HWND windowHandle,
        LONG objectIdentifier,
        LONG childIdentifier) noexcept;
    BOOL InvokeTrackPopupMenu(
        TrackPopupMenuFunction originalFunction,
        HMENU menuHandle,
        UINT flags,
        int horizontalPosition,
        int verticalPosition,
        int reserved,
        HWND ownerWindowHandle,
        const RECT* excludedRectangle) noexcept;
    BOOL InvokeTrackPopupMenuEx(
        TrackPopupMenuExFunction originalFunction,
        HMENU menuHandle,
        UINT flags,
        int horizontalPosition,
        int verticalPosition,
        HWND ownerWindowHandle,
        LPTPMPARAMS parameters) noexcept;
    bool IsNotificationMenuCall(HWND ownerWindowHandle) const noexcept;
    HRESULT AddCloseCommand(HMENU menuHandle) noexcept;
    void RequestQuit() noexcept;

    static std::atomic<TrayMenuHook*> s_activeHook;
    static std::atomic<ULONG> s_activeCallbackCount;
    static std::atomic<TrackPopupMenuFunction> s_originalTrackPopupMenu;
    static std::atomic<TrackPopupMenuExFunction> s_originalTrackPopupMenuEx;

    QuitRequestCallback quitRequestCallback_;
    void* callbackData_;
    SRWLOCK installationLock_ = SRWLOCK_INIT;
    SRWLOCK popupMenuHookLock_ = SRWLOCK_INIT;
    HWINEVENTHOOK windowEventHook_ = nullptr;
    std::atomic<HWND> notificationWindowHandle_{nullptr};
    std::atomic<HWND> pendingInstallationWindowHandle_{nullptr};
    std::atomic<HRESULT> pendingInstallationResult_{E_PENDING};
    HMODULE popupMenuModuleHandle_ = nullptr;
    void** trackPopupMenuImportAddress_ = nullptr;
    void** trackPopupMenuExImportAddress_ = nullptr;
    void* previousTrackPopupMenuAddress_ = nullptr;
    void* previousTrackPopupMenuExAddress_ = nullptr;
    DWORD processIdentifier_ = 0;
};
}
