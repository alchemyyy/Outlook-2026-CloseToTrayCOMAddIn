#include "WindowPlacement.h"

#include <windows.h>

#include <cstdio>
#include <cstdlib>
#include <stdexcept>

namespace
{
constexpr wchar_t TEST_WINDOW_CLASS_NAME[] = L"OutlookCloseToTrayPlacementTestWindow";
constexpr LONG DPI_ROUNDING_TOLERANCE = 1;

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

void RequireEqualRect(const RECT& expectedRectangle, const RECT& actualRectangle)
{
    if (expectedRectangle.left != actualRectangle.left ||
        expectedRectangle.top != actualRectangle.top ||
        expectedRectangle.right != actualRectangle.right ||
        expectedRectangle.bottom != actualRectangle.bottom)
    {
        std::fprintf(
            stderr,
            "Expected RECT %ld,%ld,%ld,%ld; actual RECT %ld,%ld,%ld,%ld\n",
            expectedRectangle.left,
            expectedRectangle.top,
            expectedRectangle.right,
            expectedRectangle.bottom,
            actualRectangle.left,
            actualRectangle.top,
            actualRectangle.right,
            actualRectangle.bottom);
    }

    Require(expectedRectangle.left == actualRectangle.left, "The restored left position changed");
    Require(expectedRectangle.top == actualRectangle.top, "The restored top position changed");
    Require(expectedRectangle.right == actualRectangle.right, "The restored width changed");
    Require(expectedRectangle.bottom == actualRectangle.bottom, "The restored height changed");
}

void RequireNearRect(
    const RECT& expectedRectangle,
    const RECT& actualRectangle,
    LONG tolerance)
{
    Require(
        std::abs(expectedRectangle.left - actualRectangle.left) <= tolerance,
        "The restored left position exceeded the DPI rounding tolerance");
    Require(
        std::abs(expectedRectangle.top - actualRectangle.top) <= tolerance,
        "The restored top position exceeded the DPI rounding tolerance");
    Require(
        std::abs(expectedRectangle.right - actualRectangle.right) <= tolerance,
        "The restored width exceeded the DPI rounding tolerance");
    Require(
        std::abs(expectedRectangle.bottom - actualRectangle.bottom) <= tolerance,
        "The restored height exceeded the DPI rounding tolerance");
}

HWND CreateTestWindow(
    HINSTANCE moduleInstance,
    int left,
    int top,
    int width,
    int height)
{
    return CreateWindowExW(
        0,
        TEST_WINDOW_CLASS_NAME,
        L"Outlook Close to Tray placement test",
        WS_OVERLAPPEDWINDOW,
        left,
        top,
        width,
        height,
        nullptr,
        nullptr,
        moduleInstance,
        nullptr);
}
}

int RunTests()
{
    HINSTANCE moduleInstance = GetModuleHandleW(nullptr);

    DPI_AWARENESS_CONTEXT originalDpiAwarenessContext =
        SetThreadDpiAwarenessContext(DPI_AWARENESS_CONTEXT_PER_MONITOR_AWARE_V2);
    Require(
        originalDpiAwarenessContext != nullptr,
        "Setting the window creation DPI context failed");

    WNDCLASSEXW windowClass{};
    windowClass.cbSize = sizeof(windowClass);
    windowClass.hInstance = moduleInstance;
    windowClass.lpfnWndProc = TestWindowProcedure;
    windowClass.lpszClassName = TEST_WINDOW_CLASS_NAME;
    Require(RegisterClassExW(&windowClass) != 0, "RegisterClassExW failed");

    RECT workArea{};
    Require(
        SystemParametersInfoW(SPI_GETWORKAREA, 0, &workArea, 0) != FALSE,
        "SystemParametersInfoW failed");

    int availableWidth = workArea.right - workArea.left;
    int availableHeight = workArea.bottom - workArea.top;
    int sourceWidth = availableWidth > 1000 ? 900 : availableWidth - 100;
    int sourceHeight = availableHeight > 800 ? 700 : availableHeight - 100;
    int sourceLeft = workArea.left + 50;
    int sourceTop = workArea.top + 50;

    HWND sourceWindow = CreateTestWindow(
        moduleInstance,
        sourceLeft,
        sourceTop,
        sourceWidth,
        sourceHeight);
    Require(sourceWindow != nullptr, "Creating the source window failed");
    ShowWindow(sourceWindow, SW_SHOWNORMAL);
    UpdateWindow(sourceWindow);

    WINDOWPLACEMENT sourcePlacement{};
    sourcePlacement.length = sizeof(sourcePlacement);
    Require(
        GetWindowPlacement(sourceWindow, &sourcePlacement) != FALSE,
        "Capturing the expected source placement failed");

    HWND replacementWindow = CreateTestWindow(moduleInstance, 0, 0, 320, 240);
    Require(replacementWindow != nullptr, "Creating the replacement window failed");
    ShowWindow(replacementWindow, SW_SHOWNORMAL);
    UpdateWindow(replacementWindow);

    Require(
        SetThreadDpiAwarenessContext(DPI_AWARENESS_CONTEXT_UNAWARE) != nullptr,
        "Setting the mismatched capture DPI context failed");
    WINDOWPLACEMENT capturedPlacement{};
    Require(
        SUCCEEDED(OutlookCloseToTray::CaptureWindowPlacement(
            sourceWindow,
            &capturedPlacement)),
        "Capturing the source placement failed");
    RequireEqualRect(sourcePlacement.rcNormalPosition, capturedPlacement.rcNormalPosition);
    Require(
        AreDpiAwarenessContextsEqual(
            GetThreadDpiAwarenessContext(),
            DPI_AWARENESS_CONTEXT_UNAWARE) != FALSE,
        "CaptureWindowPlacement did not restore the caller DPI context");

    Require(
        SetThreadDpiAwarenessContext(DPI_AWARENESS_CONTEXT_PER_MONITOR_AWARE_V2) != nullptr,
        "Setting the mismatched apply DPI context failed");
    Require(
        SUCCEEDED(OutlookCloseToTray::ApplyMinimizedWindowPlacement(
            replacementWindow,
            capturedPlacement)),
        "Applying the normal placement failed");

    WINDOWPLACEMENT minimizedPlacement{};
    Require(
        SUCCEEDED(OutlookCloseToTray::CaptureWindowPlacement(
            replacementWindow,
            &minimizedPlacement)),
        "Capturing the minimized placement failed");
    RequireEqualRect(sourcePlacement.rcNormalPosition, minimizedPlacement.rcNormalPosition);
    Require(minimizedPlacement.showCmd == SW_SHOWMINIMIZED, "The replacement was not minimized");
    Require(
        (minimizedPlacement.flags & WPF_RESTORETOMAXIMIZED) == 0,
        "A normal window was marked to restore maximized");

    ShowWindow(replacementWindow, SW_RESTORE);
    UpdateWindow(replacementWindow);
    WINDOWPLACEMENT restoredPlacement{};
    Require(
        SUCCEEDED(OutlookCloseToTray::CaptureWindowPlacement(
            replacementWindow,
            &restoredPlacement)),
        "Capturing the restored placement failed");
    RequireEqualRect(sourcePlacement.rcNormalPosition, restoredPlacement.rcNormalPosition);

    ShowWindow(sourceWindow, SW_SHOWMAXIMIZED);
    UpdateWindow(sourceWindow);
    WINDOWPLACEMENT maximizedSourcePlacement{};
    Require(
        SUCCEEDED(OutlookCloseToTray::CaptureWindowPlacement(
            sourceWindow,
            &maximizedSourcePlacement)),
        "Capturing the maximized placement failed");
    Require(
        maximizedSourcePlacement.showCmd == SW_SHOWMAXIMIZED,
        "The source window was not maximized");

    Require(
        SUCCEEDED(OutlookCloseToTray::ApplyMinimizedWindowPlacement(
            replacementWindow,
            maximizedSourcePlacement)),
        "Applying the maximized placement failed");
    Require(
        SUCCEEDED(OutlookCloseToTray::CaptureWindowPlacement(
            replacementWindow,
            &minimizedPlacement)),
        "Capturing the maximize-on-restore placement failed");
    Require(
        (minimizedPlacement.flags & WPF_RESTORETOMAXIMIZED) != 0,
        "The replacement was not marked to restore maximized");

    ShowWindow(replacementWindow, SW_RESTORE);
    UpdateWindow(replacementWindow);
    Require(IsZoomed(replacementWindow) != FALSE, "The replacement did not restore maximized");

    Require(
        SetThreadDpiAwarenessContext(DPI_AWARENESS_CONTEXT_UNAWARE) != nullptr,
        "Setting the unaware source window context failed");
    HWND unawareSourceWindow = CreateTestWindow(
        moduleInstance,
        sourceLeft,
        sourceTop,
        sourceWidth,
        sourceHeight);
    Require(unawareSourceWindow != nullptr, "Creating the unaware source window failed");
    ShowWindow(unawareSourceWindow, SW_SHOWNORMAL);
    UpdateWindow(unawareSourceWindow);

    Require(
        SetThreadDpiAwarenessContext(DPI_AWARENESS_CONTEXT_PER_MONITOR_AWARE_V2) != nullptr,
        "Setting the aware replacement window context failed");
    WINDOWPLACEMENT physicalSourcePlacement{};
    physicalSourcePlacement.length = sizeof(physicalSourcePlacement);
    Require(
        GetWindowPlacement(unawareSourceWindow, &physicalSourcePlacement) != FALSE,
        "Capturing the physical source placement failed");

    HWND awareReplacementWindow = CreateTestWindow(moduleInstance, 0, 0, 320, 240);
    Require(awareReplacementWindow != nullptr, "Creating the aware replacement window failed");
    ShowWindow(awareReplacementWindow, SW_SHOWNORMAL);
    UpdateWindow(awareReplacementWindow);

    Require(
        SetThreadDpiAwarenessContext(DPI_AWARENESS_CONTEXT_UNAWARE) != nullptr,
        "Setting the mixed capture context failed");
    WINDOWPLACEMENT mixedAwarenessPlacement{};
    Require(
        SUCCEEDED(OutlookCloseToTray::CaptureWindowPlacement(
            unawareSourceWindow,
            &mixedAwarenessPlacement)),
        "Capturing the mixed-awareness placement failed");
    RequireEqualRect(
        physicalSourcePlacement.rcNormalPosition,
        mixedAwarenessPlacement.rcNormalPosition);

    Require(
        SUCCEEDED(OutlookCloseToTray::ApplyMinimizedWindowPlacement(
            awareReplacementWindow,
            mixedAwarenessPlacement)),
        "Applying the mixed-awareness placement failed");
    Require(
        AreDpiAwarenessContextsEqual(
            GetThreadDpiAwarenessContext(),
            DPI_AWARENESS_CONTEXT_UNAWARE) != FALSE,
        "ApplyMinimizedWindowPlacement did not restore the caller DPI context");
    ShowWindow(awareReplacementWindow, SW_RESTORE);
    UpdateWindow(awareReplacementWindow);

    Require(
        SetThreadDpiAwarenessContext(DPI_AWARENESS_CONTEXT_PER_MONITOR_AWARE_V2) != nullptr,
        "Setting the physical verification context failed");
    WINDOWPLACEMENT awareReplacementPlacement{};
    awareReplacementPlacement.length = sizeof(awareReplacementPlacement);
    Require(
        GetWindowPlacement(awareReplacementWindow, &awareReplacementPlacement) != FALSE,
        "Capturing the aware replacement placement failed");
    RequireEqualRect(
        physicalSourcePlacement.rcNormalPosition,
        awareReplacementPlacement.rcNormalPosition);

    Require(
        SUCCEEDED(OutlookCloseToTray::ApplyMinimizedWindowPlacement(
            unawareSourceWindow,
            sourcePlacement)),
        "Applying the placement to an unaware replacement failed");
    ShowWindow(unawareSourceWindow, SW_RESTORE);
    UpdateWindow(unawareSourceWindow);

    WINDOWPLACEMENT unawareReplacementPlacement{};
    unawareReplacementPlacement.length = sizeof(unawareReplacementPlacement);
    Require(
        GetWindowPlacement(unawareSourceWindow, &unawareReplacementPlacement) != FALSE,
        "Capturing the unaware replacement placement failed");
    RequireNearRect(
        sourcePlacement.rcNormalPosition,
        unawareReplacementPlacement.rcNormalPosition,
        DPI_ROUNDING_TOLERANCE);

    DestroyWindow(awareReplacementWindow);
    DestroyWindow(unawareSourceWindow);
    DestroyWindow(replacementWindow);
    DestroyWindow(sourceWindow);
    UnregisterClassW(TEST_WINDOW_CLASS_NAME, moduleInstance);
    Require(
        SetThreadDpiAwarenessContext(originalDpiAwarenessContext) != nullptr,
        "Restoring the original DPI context failed");
    std::puts("WindowPlacement tests passed.");
    return 0;
}

int wmain()
{
    try
    {
        return RunTests();
    }
    catch (const std::exception& exception)
    {
        std::fprintf(stderr, "WindowPlacement test failure: %s\n", exception.what());
        return 1;
    }
}
