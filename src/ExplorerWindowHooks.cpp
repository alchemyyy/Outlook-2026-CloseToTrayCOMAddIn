#include "ExplorerWindowHooks.h"

#include <commctrl.h>

#include <algorithm>

namespace OutlookCloseToTray
{
namespace
{
constexpr UINT_PTR EXPLORER_SUBCLASS_ID = 0x4F435454;
constexpr UINT_PTR DEFERRED_WINDOW_SUBCLASS_ID = 0x4F435455;
constexpr UINT DEFERRED_CALLBACK_MESSAGE = WM_APP + 0x3A6;
constexpr UINT APPLICATION_QUIT_CALLBACK_MESSAGE = WM_APP + 0x3A7;
constexpr DWORD DEFERRED_SEND_TIMEOUT_MILLISECONDS = 5000;
const wchar_t MODULE_ADDRESS_ANCHOR = L'\0';

struct DeferredCallbackRequest
{
    HWND callbackWindowHandle;
    UINT delayMilliseconds;
    HMODULE moduleHandle;
};

DWORD WINAPI DeferredCallbackThreadProcedure(void* parameter) noexcept
{
    DeferredCallbackRequest* request = static_cast<DeferredCallbackRequest*>(parameter);
    Sleep(request->delayMilliseconds);

    if (IsWindow(request->callbackWindowHandle) != FALSE)
    {
        DWORD_PTR messageResult = 0;
        SendMessageTimeoutW(
            request->callbackWindowHandle,
            DEFERRED_CALLBACK_MESSAGE,
            0,
            0,
            SMTO_ABORTIFHUNG | SMTO_BLOCK,
            DEFERRED_SEND_TIMEOUT_MILLISECONDS,
            &messageResult);
    }

    HMODULE moduleHandle = request->moduleHandle;
    HeapFree(GetProcessHeap(), 0, request);
    FreeLibraryAndExitThread(moduleHandle, 0);
}
}

ExplorerWindowHooks::ExplorerWindowHooks(
    WindowCallback beforeClose,
    WindowCallback afterClose,
    WindowCallback deferredCallback,
    WindowCallback applicationQuitCallback,
    void* callbackData) noexcept
    : beforeClose_(beforeClose),
      afterClose_(afterClose),
      deferredCallback_(deferredCallback),
      applicationQuitCallback_(applicationQuitCallback),
      callbackData_(callbackData)
{
}

ExplorerWindowHooks::~ExplorerWindowHooks() noexcept
{
    DetachAll();
}

HRESULT ExplorerWindowHooks::Attach(HWND windowHandle)
{
    if (windowHandle == nullptr)
    {
        return E_INVALIDARG;
    }

    std::vector<HWND>::const_iterator existingWindow =
        std::find(windowHandles_.cbegin(), windowHandles_.cend(), windowHandle);
    if (existingWindow != windowHandles_.cend())
    {
        return S_FALSE;
    }

    SetLastError(ERROR_SUCCESS);
    BOOL wasSubclassed = SetWindowSubclass(
        windowHandle,
        SubclassProcedure,
        EXPLORER_SUBCLASS_ID,
        reinterpret_cast<DWORD_PTR>(this));
    if (wasSubclassed == FALSE)
    {
        DWORD error = GetLastError();
        return error == ERROR_SUCCESS ? E_FAIL : HRESULT_FROM_WIN32(error);
    }

    windowHandles_.emplace_back(windowHandle);
    applicationCommandWindowHandle_.store(windowHandle, std::memory_order_release);
    return S_OK;
}

HRESULT ExplorerWindowHooks::ScheduleDeferredCallback(HWND windowHandle, UINT delayMilliseconds)
{
    if (windowHandle == nullptr)
    {
        return E_INVALIDARG;
    }

    HRESULT result = EnsureDeferredCallbackWindow();
    if (FAILED(result))
    {
        return result;
    }

    deferredTargetWindowHandle_ = windowHandle;

    HMODULE moduleHandle = nullptr;
    BOOL acquiredModuleReference = GetModuleHandleExW(
        GET_MODULE_HANDLE_EX_FLAG_FROM_ADDRESS,
        &MODULE_ADDRESS_ANCHOR,
        &moduleHandle);
    if (acquiredModuleReference == FALSE)
    {
        deferredTargetWindowHandle_ = nullptr;
        return HRESULT_FROM_WIN32(GetLastError());
    }

    DeferredCallbackRequest* request = static_cast<DeferredCallbackRequest*>(
        HeapAlloc(GetProcessHeap(), HEAP_ZERO_MEMORY, sizeof(DeferredCallbackRequest)));
    if (request == nullptr)
    {
        deferredTargetWindowHandle_ = nullptr;
        FreeLibrary(moduleHandle);
        return E_OUTOFMEMORY;
    }

    request->callbackWindowHandle = deferredCallbackWindowHandle_;
    request->delayMilliseconds = delayMilliseconds;
    request->moduleHandle = moduleHandle;

    HANDLE threadHandle = CreateThread(
        nullptr,
        0,
        DeferredCallbackThreadProcedure,
        request,
        0,
        nullptr);
    if (threadHandle == nullptr)
    {
        DWORD error = GetLastError();
        HeapFree(GetProcessHeap(), 0, request);
        deferredTargetWindowHandle_ = nullptr;
        FreeLibrary(moduleHandle);
        return HRESULT_FROM_WIN32(error);
    }

    CloseHandle(threadHandle);
    return S_OK;
}

HRESULT ExplorerWindowHooks::SetVisibilitySuppressed(HWND windowHandle, bool isSuppressed)
{
    if (windowHandle == nullptr || IsWindow(windowHandle) == FALSE)
    {
        return E_INVALIDARG;
    }

    std::vector<HWND>::iterator existingWindow = std::find(
        visibilitySuppressedWindowHandles_.begin(),
        visibilitySuppressedWindowHandles_.end(),
        windowHandle);
    if (isSuppressed)
    {
        if (existingWindow != visibilitySuppressedWindowHandles_.end())
        {
            return S_FALSE;
        }

        visibilitySuppressedWindowHandles_.emplace_back(windowHandle);
        ShowWindow(windowHandle, SW_HIDE);
        return S_OK;
    }

    if (existingWindow == visibilitySuppressedWindowHandles_.end())
    {
        return S_FALSE;
    }

    visibilitySuppressedWindowHandles_.erase(existingWindow);
    return S_OK;
}

HRESULT ExplorerWindowHooks::RequestApplicationQuit() noexcept
{
    HWND windowHandle = applicationCommandWindowHandle_.load(std::memory_order_acquire);
    if (windowHandle == nullptr || IsWindow(windowHandle) == FALSE)
    {
        return HRESULT_FROM_WIN32(ERROR_NOT_FOUND);
    }

    if (PostMessageW(windowHandle, APPLICATION_QUIT_CALLBACK_MESSAGE, 0, 0) == FALSE)
    {
        DWORD error = GetLastError();
        return error == ERROR_SUCCESS ? E_FAIL : HRESULT_FROM_WIN32(error);
    }

    return S_OK;
}

void ExplorerWindowHooks::DetachAll() noexcept
{
    applicationCommandWindowHandle_.store(nullptr, std::memory_order_release);
    for (HWND windowHandle : windowHandles_)
    {
        if (IsWindow(windowHandle) != FALSE)
        {
            RemoveWindowSubclass(windowHandle, SubclassProcedure, EXPLORER_SUBCLASS_ID);
        }
    }

    windowHandles_.clear();
    visibilitySuppressedWindowHandles_.clear();
    deferredTargetWindowHandle_ = nullptr;
    if (deferredCallbackWindowHandle_ != nullptr)
    {
        RemoveWindowSubclass(
            deferredCallbackWindowHandle_,
            DeferredCallbackWindowProcedure,
            DEFERRED_WINDOW_SUBCLASS_ID);
        DestroyWindow(deferredCallbackWindowHandle_);
        deferredCallbackWindowHandle_ = nullptr;
    }
}

LRESULT CALLBACK ExplorerWindowHooks::SubclassProcedure(
    HWND windowHandle,
    UINT message,
    WPARAM wordParameter,
    LPARAM longParameter,
    UINT_PTR subclassId,
    DWORD_PTR referenceData)
{
    UNREFERENCED_PARAMETER(subclassId);

    ExplorerWindowHooks* windowHooks = reinterpret_cast<ExplorerWindowHooks*>(referenceData);
    switch (message)
    {
    case WM_QUERYENDSESSION:
        windowHooks->isSessionEnding_ = true;
        break;

    case WM_ENDSESSION:
        if (wordParameter == FALSE)
        {
            windowHooks->isSessionEnding_ = false;
        }
        break;

    case WM_CLOSE:
        if (!windowHooks->isSessionEnding_)
        {
            if (windowHooks->beforeClose_ != nullptr)
            {
                windowHooks->beforeClose_(windowHandle, windowHooks->callbackData_);
            }

            LRESULT closeResult = DefSubclassProc(windowHandle, message, wordParameter, longParameter);
            if (windowHooks->afterClose_ != nullptr)
            {
                windowHooks->afterClose_(windowHandle, windowHooks->callbackData_);
            }
            return closeResult;
        }
        break;

    case WM_STYLECHANGING:
        if (wordParameter == GWL_STYLE &&
            longParameter != 0 &&
            windowHooks->IsVisibilitySuppressed(windowHandle))
        {
            STYLESTRUCT* style = reinterpret_cast<STYLESTRUCT*>(longParameter);
            style->styleNew &= ~WS_VISIBLE;
        }
        break;

    case WM_WINDOWPOSCHANGING:
        if (longParameter != 0 && windowHooks->IsVisibilitySuppressed(windowHandle))
        {
            WINDOWPOS* windowPosition = reinterpret_cast<WINDOWPOS*>(longParameter);
            windowPosition->flags &= ~SWP_SHOWWINDOW;
            windowPosition->flags |= SWP_HIDEWINDOW;
        }
        break;

    case APPLICATION_QUIT_CALLBACK_MESSAGE:
        if (windowHooks->applicationQuitCallback_ != nullptr)
        {
            windowHooks->applicationQuitCallback_(windowHandle, windowHooks->callbackData_);
        }
        return 0;

    case WM_NCDESTROY:
        RemoveWindowSubclass(windowHandle, SubclassProcedure, EXPLORER_SUBCLASS_ID);
        windowHooks->RemoveDestroyedWindow(windowHandle);
        break;

    default:
        break;
    }

    return DefSubclassProc(windowHandle, message, wordParameter, longParameter);
}

LRESULT CALLBACK ExplorerWindowHooks::DeferredCallbackWindowProcedure(
    HWND windowHandle,
    UINT message,
    WPARAM wordParameter,
    LPARAM longParameter,
    UINT_PTR subclassId,
    DWORD_PTR referenceData)
{
    UNREFERENCED_PARAMETER(subclassId);

    ExplorerWindowHooks* windowHooks = reinterpret_cast<ExplorerWindowHooks*>(referenceData);
    if (message == DEFERRED_CALLBACK_MESSAGE)
    {
        HWND targetWindowHandle = windowHooks->deferredTargetWindowHandle_;
        windowHooks->deferredTargetWindowHandle_ = nullptr;
        if (windowHooks->deferredCallback_ != nullptr)
        {
            windowHooks->deferredCallback_(targetWindowHandle, windowHooks->callbackData_);
        }
        return 0;
    }

    return DefSubclassProc(windowHandle, message, wordParameter, longParameter);
}

HRESULT ExplorerWindowHooks::EnsureDeferredCallbackWindow()
{
    if (deferredCallbackWindowHandle_ != nullptr)
    {
        return S_OK;
    }

    HWND callbackWindowHandle = CreateWindowExW(
        0,
        L"Static",
        L"",
        0,
        0,
        0,
        0,
        0,
        HWND_MESSAGE,
        nullptr,
        GetModuleHandleW(nullptr),
        nullptr);
    if (callbackWindowHandle == nullptr)
    {
        return HRESULT_FROM_WIN32(GetLastError());
    }

    SetLastError(ERROR_SUCCESS);
    BOOL wasSubclassed = SetWindowSubclass(
        callbackWindowHandle,
        DeferredCallbackWindowProcedure,
        DEFERRED_WINDOW_SUBCLASS_ID,
        reinterpret_cast<DWORD_PTR>(this));
    if (wasSubclassed == FALSE)
    {
        DWORD error = GetLastError();
        DestroyWindow(callbackWindowHandle);
        return error == ERROR_SUCCESS ? E_FAIL : HRESULT_FROM_WIN32(error);
    }

    deferredCallbackWindowHandle_ = callbackWindowHandle;
    return S_OK;
}

bool ExplorerWindowHooks::IsVisibilitySuppressed(HWND windowHandle) const noexcept
{
    std::vector<HWND>::const_iterator suppressedWindow = std::find(
        visibilitySuppressedWindowHandles_.cbegin(),
        visibilitySuppressedWindowHandles_.cend(),
        windowHandle);
    return suppressedWindow != visibilitySuppressedWindowHandles_.cend();
}

void ExplorerWindowHooks::RemoveDestroyedWindow(HWND windowHandle) noexcept
{
    std::vector<HWND>::iterator destroyedWindow =
        std::find(windowHandles_.begin(), windowHandles_.end(), windowHandle);
    if (destroyedWindow != windowHandles_.end())
    {
        windowHandles_.erase(destroyedWindow);
    }

    HWND applicationCommandWindowHandle = windowHandle;
    if (applicationCommandWindowHandle_.compare_exchange_strong(
            applicationCommandWindowHandle,
            nullptr,
            std::memory_order_acq_rel,
            std::memory_order_acquire) &&
        !windowHandles_.empty())
    {
        applicationCommandWindowHandle_.store(
            windowHandles_.back(),
            std::memory_order_release);
    }

    std::vector<HWND>::iterator suppressedWindow = std::find(
        visibilitySuppressedWindowHandles_.begin(),
        visibilitySuppressedWindowHandles_.end(),
        windowHandle);
    if (suppressedWindow != visibilitySuppressedWindowHandles_.end())
    {
        visibilitySuppressedWindowHandles_.erase(suppressedWindow);
    }
}
}
