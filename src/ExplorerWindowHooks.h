#pragma once

#include <windows.h>

#include <atomic>
#include <vector>

namespace OutlookCloseToTray
{
/// <summary>Observes Outlook Explorer close requests without suppressing them.</summary>
class ExplorerWindowHooks final
{
public:
    using WindowCallback = void (*)(HWND windowHandle, void* callbackData) noexcept;

    ExplorerWindowHooks(
        WindowCallback beforeClose,
        WindowCallback afterClose,
        WindowCallback deferredCallback,
        WindowCallback applicationQuitCallback,
        void* callbackData) noexcept;
    ExplorerWindowHooks(const ExplorerWindowHooks&) = delete;
    ExplorerWindowHooks& operator=(const ExplorerWindowHooks&) = delete;
    ~ExplorerWindowHooks() noexcept;

    /// <summary>Starts intercepting close requests for one Explorer window.</summary>
    HRESULT Attach(HWND windowHandle);

    /// <summary>Schedules a one-shot callback on the Explorer window thread.</summary>
    HRESULT ScheduleDeferredCallback(HWND windowHandle, UINT delayMilliseconds);

    /// <summary>Prevents an initializing Explorer window from becoming visible.</summary>
    HRESULT SetVisibilitySuppressed(HWND windowHandle, bool isSuppressed);

    /// <summary>Posts an application-quit callback to an attached Explorer thread.</summary>
    HRESULT RequestApplicationQuit() noexcept;

    /// <summary>Removes every installed subclass without closing its window.</summary>
    void DetachAll() noexcept;

private:
    static LRESULT CALLBACK SubclassProcedure(
        HWND windowHandle,
        UINT message,
        WPARAM wordParameter,
        LPARAM longParameter,
        UINT_PTR subclassId,
        DWORD_PTR referenceData);

    static LRESULT CALLBACK DeferredCallbackWindowProcedure(
        HWND windowHandle,
        UINT message,
        WPARAM wordParameter,
        LPARAM longParameter,
        UINT_PTR subclassId,
        DWORD_PTR referenceData);

    HRESULT EnsureDeferredCallbackWindow();
    bool IsVisibilitySuppressed(HWND windowHandle) const noexcept;
    void RemoveDestroyedWindow(HWND windowHandle) noexcept;

    WindowCallback beforeClose_;
    WindowCallback afterClose_;
    WindowCallback deferredCallback_;
    WindowCallback applicationQuitCallback_;
    void* callbackData_;
    bool isSessionEnding_ = false;
    HWND deferredCallbackWindowHandle_ = nullptr;
    HWND deferredTargetWindowHandle_ = nullptr;
    std::atomic<HWND> applicationCommandWindowHandle_{nullptr};
    std::vector<HWND> windowHandles_;
    std::vector<HWND> visibilitySuppressedWindowHandles_;
};
}
