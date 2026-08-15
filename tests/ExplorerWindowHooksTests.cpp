#include "ExplorerWindowHooks.h"

#include <windows.h>

#include <cstdio>
#include <stdexcept>

namespace
{
constexpr wchar_t TEST_WINDOW_CLASS_NAME[] = L"OutlookCloseToTrayTestWindow";

struct CloseCallbackState
{
    int beforeInvocationCount = 0;
    int afterInvocationCount = 0;
    HWND lastBeforeWindowHandle = nullptr;
    HWND lastAfterWindowHandle = nullptr;
    bool windowWasDestroyedBeforeAfterCallback = false;
    int deferredInvocationCount = 0;
    HWND lastDeferredWindowHandle = nullptr;
    int applicationQuitInvocationCount = 0;
    HWND lastApplicationQuitWindowHandle = nullptr;
};

LRESULT CALLBACK TestWindowProcedure(
    HWND windowHandle,
    UINT message,
    WPARAM wordParameter,
    LPARAM longParameter)
{
    return DefWindowProcW(windowHandle, message, wordParameter, longParameter);
}

void Require(bool condition, const char* failureMessage)
{
    if (!condition)
    {
        throw std::runtime_error(failureMessage);
    }
}

void BeforeClose(HWND windowHandle, void* callbackData) noexcept
{
    CloseCallbackState* callbackState = static_cast<CloseCallbackState*>(callbackData);
    ++callbackState->beforeInvocationCount;
    callbackState->lastBeforeWindowHandle = windowHandle;
}

void AfterClose(HWND windowHandle, void* callbackData) noexcept
{
    CloseCallbackState* callbackState = static_cast<CloseCallbackState*>(callbackData);
    ++callbackState->afterInvocationCount;
    callbackState->lastAfterWindowHandle = windowHandle;
    callbackState->windowWasDestroyedBeforeAfterCallback = IsWindow(windowHandle) == FALSE;
}

void DeferredCallback(HWND windowHandle, void* callbackData) noexcept
{
    CloseCallbackState* callbackState = static_cast<CloseCallbackState*>(callbackData);
    ++callbackState->deferredInvocationCount;
    callbackState->lastDeferredWindowHandle = windowHandle;
}

void ApplicationQuitCallback(HWND windowHandle, void* callbackData) noexcept
{
    CloseCallbackState* callbackState = static_cast<CloseCallbackState*>(callbackData);
    ++callbackState->applicationQuitInvocationCount;
    callbackState->lastApplicationQuitWindowHandle = windowHandle;
}

HWND CreateTestWindow(HINSTANCE moduleInstance)
{
    return CreateWindowExW(
        0,
        TEST_WINDOW_CLASS_NAME,
        L"Outlook Close to Tray test",
        WS_OVERLAPPEDWINDOW,
        CW_USEDEFAULT,
        CW_USEDEFAULT,
        640,
        480,
        nullptr,
        nullptr,
        moduleInstance,
        nullptr);
}
}

int wmain()
{
    HINSTANCE moduleInstance = GetModuleHandleW(nullptr);

    WNDCLASSEXW windowClass{};
    windowClass.cbSize = sizeof(windowClass);
    windowClass.hInstance = moduleInstance;
    windowClass.lpfnWndProc = TestWindowProcedure;
    windowClass.lpszClassName = TEST_WINDOW_CLASS_NAME;
    ATOM windowClassAtom = RegisterClassExW(&windowClass);
    Require(windowClassAtom != 0, "RegisterClassExW failed");

    CloseCallbackState callbackState;
    OutlookCloseToTray::ExplorerWindowHooks windowHooks(
        BeforeClose,
        AfterClose,
        DeferredCallback,
        ApplicationQuitCallback,
        &callbackState);

    HWND windowHandle = CreateTestWindow(moduleInstance);
    Require(windowHandle != nullptr, "CreateWindowExW failed for the SC_CLOSE test");
    Require(SUCCEEDED(windowHooks.Attach(windowHandle)), "ExplorerWindowHooks::Attach failed for SC_CLOSE");
    ShowWindow(windowHandle, SW_SHOW);
    UpdateWindow(windowHandle);
    SendMessageW(windowHandle, WM_SYSCOMMAND, SC_CLOSE, 0);
    Require(IsWindow(windowHandle) == FALSE, "SC_CLOSE did not destroy the hooked window");
    Require(callbackState.beforeInvocationCount == 1, "SC_CLOSE did not invoke the before-close callback exactly once");
    Require(callbackState.afterInvocationCount == 1, "SC_CLOSE did not invoke the after-close callback exactly once");
    Require(callbackState.lastBeforeWindowHandle == windowHandle, "SC_CLOSE reported the wrong before-close window handle");
    Require(callbackState.lastAfterWindowHandle == windowHandle, "SC_CLOSE reported the wrong after-close window handle");
    Require(callbackState.windowWasDestroyedBeforeAfterCallback, "SC_CLOSE ran the after-close callback before destruction");

    windowHandle = CreateTestWindow(moduleInstance);
    Require(windowHandle != nullptr, "CreateWindowExW failed for the WM_CLOSE test");
    Require(SUCCEEDED(windowHooks.Attach(windowHandle)), "ExplorerWindowHooks::Attach failed for WM_CLOSE");
    SendMessageW(windowHandle, WM_CLOSE, 0, 0);
    Require(IsWindow(windowHandle) == FALSE, "WM_CLOSE did not destroy the hooked window");
    Require(callbackState.beforeInvocationCount == 2, "WM_CLOSE did not invoke the before-close callback exactly once");
    Require(callbackState.afterInvocationCount == 2, "WM_CLOSE did not invoke the after-close callback exactly once");
    Require(callbackState.lastBeforeWindowHandle == windowHandle, "WM_CLOSE reported the wrong before-close window handle");
    Require(callbackState.lastAfterWindowHandle == windowHandle, "WM_CLOSE reported the wrong after-close window handle");
    Require(callbackState.windowWasDestroyedBeforeAfterCallback, "WM_CLOSE ran the after-close callback before destruction");

    windowHandle = CreateTestWindow(moduleInstance);
    Require(windowHandle != nullptr, "CreateWindowExW failed for the deferred callback test");
    Require(SUCCEEDED(windowHooks.Attach(windowHandle)), "ExplorerWindowHooks::Attach failed for the deferred callback test");
    Require(
        SUCCEEDED(windowHooks.ScheduleDeferredCallback(windowHandle, 1)),
        "ScheduleDeferredCallback failed");

    DWORD waitStart = GetTickCount();
    while (callbackState.deferredInvocationCount == 0 && GetTickCount() - waitStart < 1000)
    {
        MSG message{};
        while (PeekMessageW(&message, nullptr, 0, 0, PM_REMOVE) != FALSE)
        {
            TranslateMessage(&message);
            DispatchMessageW(&message);
        }
        Sleep(1);
    }
    Require(callbackState.deferredInvocationCount == 1, "The deferred callback did not run exactly once");
    Require(callbackState.lastDeferredWindowHandle == windowHandle, "The deferred callback reported the wrong window");
    DestroyWindow(windowHandle);

    windowHandle = CreateTestWindow(moduleInstance);
    Require(windowHandle != nullptr, "CreateWindowExW failed for the application-quit callback test");
    Require(
        SUCCEEDED(windowHooks.Attach(windowHandle)),
        "ExplorerWindowHooks::Attach failed for the application-quit callback test");
    Require(
        SUCCEEDED(windowHooks.RequestApplicationQuit()),
        "RequestApplicationQuit failed");

    waitStart = GetTickCount();
    while (callbackState.applicationQuitInvocationCount == 0 && GetTickCount() - waitStart < 1000)
    {
        MSG message{};
        while (PeekMessageW(&message, nullptr, 0, 0, PM_REMOVE) != FALSE)
        {
            TranslateMessage(&message);
            DispatchMessageW(&message);
        }
        Sleep(1);
    }
    Require(
        callbackState.applicationQuitInvocationCount == 1,
        "The application-quit callback did not run exactly once");
    Require(
        callbackState.lastApplicationQuitWindowHandle == windowHandle,
        "The application-quit callback reported the wrong window");
    DestroyWindow(windowHandle);

    windowHandle = CreateTestWindow(moduleInstance);
    Require(windowHandle != nullptr, "CreateWindowExW failed for the visibility suppression test");
    Require(
        SUCCEEDED(windowHooks.Attach(windowHandle)),
        "ExplorerWindowHooks::Attach failed for the visibility suppression test");
    Require(
        SUCCEEDED(windowHooks.SetVisibilitySuppressed(windowHandle, true)),
        "Enabling visibility suppression failed");
    ShowWindow(windowHandle, SW_SHOW);
    UpdateWindow(windowHandle);
    Require(
        IsWindowVisible(windowHandle) == FALSE,
        "Visibility suppression allowed the window to be shown");
    Require(
        SUCCEEDED(windowHooks.SetVisibilitySuppressed(windowHandle, false)),
        "Disabling visibility suppression failed");
    ShowWindow(windowHandle, SW_SHOW);
    UpdateWindow(windowHandle);
    Require(
        IsWindowVisible(windowHandle) != FALSE,
        "The window remained hidden after visibility suppression ended");
    DestroyWindow(windowHandle);

    windowHandle = CreateTestWindow(moduleInstance);
    Require(windowHandle != nullptr, "CreateWindowExW failed for the detach test");
    Require(SUCCEEDED(windowHooks.Attach(windowHandle)), "ExplorerWindowHooks::Attach failed for the detach test");
    windowHooks.DetachAll();
    SendMessageW(windowHandle, WM_CLOSE, 0, 0);
    Require(IsWindow(windowHandle) == FALSE, "The detached window did not close normally");
    Require(callbackState.beforeInvocationCount == 2, "DetachAll left the before-close callback installed");
    Require(callbackState.afterInvocationCount == 2, "DetachAll left the after-close callback installed");

    UnregisterClassW(TEST_WINDOW_CLASS_NAME, moduleInstance);
    std::puts("ExplorerWindowHooks tests passed.");
    return 0;
}
