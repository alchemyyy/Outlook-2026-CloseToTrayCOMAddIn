#include "TrayMenuHook.h"

#include <windows.h>

#include <atomic>
#include <cstdio>
#include <iterator>
#include <limits>
#include <stdexcept>

namespace
{
constexpr wchar_t NOTIFICATION_WINDOW_CLASS_NAME[] = L"Outlook Notification Area Icon Window";
constexpr wchar_t SHOW_NETWORK_WARNINGS_MENU_TEXT[] = L"Show Network &Warnings";
constexpr wchar_t SHOW_NETWORK_CHANGES_MENU_TEXT[] =
    L"Show Network &Connectivity Changes";
constexpr wchar_t SHOW_NEW_MAIL_ALERT_MENU_TEXT[] = L"Show New &Mail Desktop Alert";
constexpr wchar_t HIDE_WHEN_MINIMIZED_MENU_TEXT[] = L"&Hide When Minimized";
constexpr wchar_t OPEN_OUTLOOK_MENU_TEXT[] = L"&Open Outlook";
constexpr wchar_t CLOSE_OUTLOOK_MENU_TEXT[] = L"Close Outlook";
constexpr UINT SHOW_NETWORK_WARNINGS_COMMAND_IDENTIFIER = 0xFDEB;
constexpr UINT SHOW_NETWORK_CHANGES_COMMAND_IDENTIFIER = 0xFDEC;
constexpr UINT SHOW_NEW_MAIL_ALERT_COMMAND_IDENTIFIER = 0xFDEF;
constexpr UINT HIDE_WHEN_MINIMIZED_COMMAND_IDENTIFIER = 0xFDEE;
constexpr UINT OPEN_OUTLOOK_COMMAND_IDENTIFIER = 0xFE4C;
constexpr UINT TRIGGER_CONTEXT_MENU_MESSAGE = WM_APP + 1;
constexpr UINT GET_MENU_HANDLE_MESSAGE = 0x01E1;
constexpr UINT OFFICIAL_MENU_ITEM_COUNT = 7;
constexpr UINT AUGMENTED_MENU_ITEM_COUNT = 9;
constexpr UINT CLOSE_OUTLOOK_MENU_POSITION = 8;
constexpr DWORD TEST_TIMEOUT_MILLISECONDS = 5000;

struct TrayMenuTestState
{
    HANDLE windowReadyEvent = nullptr;
    HANDLE contextMenuCompleteEvent = nullptr;
    HWND windowHandle = nullptr;
    DWORD windowThreadIdentifier = 0;
    bool wasWindowCreated = false;
    std::atomic<UINT> returnedCommandIdentifier{
        std::numeric_limits<UINT>::max()};
    std::atomic<LONG> quitRequestCount{0};
    std::atomic<DWORD> quitRequestThreadIdentifier{0};
};

struct MenuWindowSearch
{
    DWORD threadIdentifier;
    HWND windowHandle;
};

void Require(bool condition, const char* failureMessage)
{
    if (!condition)
    {
        throw std::runtime_error(failureMessage);
    }
}

void QuitRequestCallback(void* callbackData) noexcept
{
    TrayMenuTestState* testState = static_cast<TrayMenuTestState*>(callbackData);
    testState->quitRequestThreadIdentifier.store(
        GetCurrentThreadId(),
        std::memory_order_release);
    testState->quitRequestCount.fetch_add(1, std::memory_order_acq_rel);
}

BOOL CALLBACK FindMenuWindowCallback(HWND windowHandle, LPARAM longParameter) noexcept
{
    MenuWindowSearch* search = reinterpret_cast<MenuWindowSearch*>(longParameter);
    DWORD processIdentifier = 0;
    DWORD threadIdentifier = GetWindowThreadProcessId(windowHandle, &processIdentifier);
    UNREFERENCED_PARAMETER(processIdentifier);
    if (threadIdentifier != search->threadIdentifier || IsWindowVisible(windowHandle) == FALSE)
    {
        return TRUE;
    }

    wchar_t className[32]{};
    GetClassNameW(
        windowHandle,
        className,
        static_cast<int>(std::size(className)));
    if (lstrcmpW(className, L"#32768") != 0)
    {
        return TRUE;
    }

    search->windowHandle = windowHandle;
    return FALSE;
}

HWND WaitForMenuWindow(DWORD threadIdentifier) noexcept
{
    DWORD waitStart = GetTickCount();
    while (GetTickCount() - waitStart < TEST_TIMEOUT_MILLISECONDS)
    {
        MenuWindowSearch search{};
        search.threadIdentifier = threadIdentifier;
        EnumWindows(FindMenuWindowCallback, reinterpret_cast<LPARAM>(&search));
        if (search.windowHandle != nullptr)
        {
            return search.windowHandle;
        }
        Sleep(10);
    }

    return nullptr;
}

void RequireMenuText(
    HMENU menuHandle,
    UINT position,
    const wchar_t* expectedText,
    const char* failureMessage)
{
    wchar_t menuText[64]{};
    GetMenuStringW(
        menuHandle,
        position,
        menuText,
        static_cast<int>(std::size(menuText)),
        MF_BYPOSITION);
    Require(lstrcmpW(menuText, expectedText) == 0, failureMessage);
}

HMENU CreateOfficialTrayMenu() noexcept
{
    HMENU menuHandle = CreatePopupMenu();
    if (menuHandle == nullptr)
    {
        return nullptr;
    }

    BOOL succeeded = AppendMenuW(
        menuHandle,
        MF_STRING | MF_CHECKED,
        SHOW_NETWORK_WARNINGS_COMMAND_IDENTIFIER,
        SHOW_NETWORK_WARNINGS_MENU_TEXT);
    succeeded = succeeded != FALSE && AppendMenuW(
        menuHandle,
        MF_STRING | MF_CHECKED,
        SHOW_NETWORK_CHANGES_COMMAND_IDENTIFIER,
        SHOW_NETWORK_CHANGES_MENU_TEXT) != FALSE;
    succeeded = succeeded != FALSE &&
        AppendMenuW(menuHandle, MF_SEPARATOR, 0, nullptr) != FALSE;
    succeeded = succeeded != FALSE && AppendMenuW(
        menuHandle,
        MF_STRING | MF_CHECKED,
        SHOW_NEW_MAIL_ALERT_COMMAND_IDENTIFIER,
        SHOW_NEW_MAIL_ALERT_MENU_TEXT) != FALSE;
    succeeded = succeeded != FALSE &&
        AppendMenuW(menuHandle, MF_SEPARATOR, 0, nullptr) != FALSE;
    succeeded = succeeded != FALSE && AppendMenuW(
        menuHandle,
        MF_STRING | MF_CHECKED,
        HIDE_WHEN_MINIMIZED_COMMAND_IDENTIFIER,
        HIDE_WHEN_MINIMIZED_MENU_TEXT) != FALSE;
    succeeded = succeeded != FALSE && AppendMenuW(
        menuHandle,
        MF_STRING,
        OPEN_OUTLOOK_COMMAND_IDENTIFIER,
        OPEN_OUTLOOK_MENU_TEXT) != FALSE;
    if (succeeded == FALSE)
    {
        DestroyMenu(menuHandle);
        return nullptr;
    }

    return menuHandle;
}

LRESULT CALLBACK NotificationWindowProcedure(
    HWND windowHandle,
    UINT message,
    WPARAM wordParameter,
    LPARAM longParameter)
{
    TrayMenuTestState* testState = reinterpret_cast<TrayMenuTestState*>(
        GetWindowLongPtrW(windowHandle, GWLP_USERDATA));

    switch (message)
    {
    case WM_NCCREATE:
    {
        const CREATESTRUCTW* createInformation =
            reinterpret_cast<const CREATESTRUCTW*>(longParameter);
        SetWindowLongPtrW(
            windowHandle,
            GWLP_USERDATA,
            reinterpret_cast<LONG_PTR>(createInformation->lpCreateParams));
        return TRUE;
    }

    case TRIGGER_CONTEXT_MENU_MESSAGE:
        if (testState != nullptr)
        {
            HMENU menuHandle = CreateOfficialTrayMenu();
            if (menuHandle == nullptr)
            {
                testState->returnedCommandIdentifier.store(0, std::memory_order_release);
                SetEvent(testState->contextMenuCompleteEvent);
                return 0;
            }

            POINT cursorPosition{};
            GetCursorPos(&cursorPosition);
            UINT commandIdentifier = static_cast<UINT>(TrackPopupMenuEx(
                menuHandle,
                TPM_RETURNCMD | TPM_NONOTIFY | TPM_RIGHTBUTTON,
                cursorPosition.x,
                cursorPosition.y,
                windowHandle,
                nullptr));
            testState->returnedCommandIdentifier.store(
                commandIdentifier,
                std::memory_order_release);
            DestroyMenu(menuHandle);
            SetEvent(testState->contextMenuCompleteEvent);
        }
        return 0;

    case WM_CLOSE:
        DestroyWindow(windowHandle);
        return 0;

    case WM_DESTROY:
        PostQuitMessage(0);
        return 0;

    default:
        return DefWindowProcW(windowHandle, message, wordParameter, longParameter);
    }
}

DWORD WINAPI NotificationWindowThreadProcedure(void* parameter) noexcept
{
    TrayMenuTestState* testState = static_cast<TrayMenuTestState*>(parameter);
    HINSTANCE moduleInstance = GetModuleHandleW(nullptr);

    WNDCLASSEXW windowClass{};
    windowClass.cbSize = sizeof(windowClass);
    windowClass.hInstance = moduleInstance;
    windowClass.lpfnWndProc = NotificationWindowProcedure;
    windowClass.lpszClassName = NOTIFICATION_WINDOW_CLASS_NAME;
    if (RegisterClassExW(&windowClass) == 0)
    {
        SetEvent(testState->windowReadyEvent);
        return 1;
    }

    testState->windowThreadIdentifier = GetCurrentThreadId();
    testState->windowHandle = CreateWindowExW(
        0,
        NOTIFICATION_WINDOW_CLASS_NAME,
        L"",
        WS_OVERLAPPED,
        0,
        0,
        0,
        0,
        nullptr,
        nullptr,
        moduleInstance,
        testState);
    testState->wasWindowCreated = testState->windowHandle != nullptr;
    SetEvent(testState->windowReadyEvent);

    if (testState->windowHandle != nullptr)
    {
        MSG message{};
        while (GetMessageW(&message, nullptr, 0, 0) > 0)
        {
            TranslateMessage(&message);
            DispatchMessageW(&message);
        }
    }

    UnregisterClassW(NOTIFICATION_WINDOW_CLASS_NAME, moduleInstance);
    return 0;
}

HMENU OpenAndInspectMenu(TrayMenuTestState& testState)
{
    ResetEvent(testState.contextMenuCompleteEvent);
    testState.returnedCommandIdentifier.store(
        std::numeric_limits<UINT>::max(),
        std::memory_order_release);

    int horizontalPosition = GetSystemMetrics(SM_CXSCREEN) / 2;
    int verticalPosition = GetSystemMetrics(SM_CYSCREEN) / 2;
    SetCursorPos(horizontalPosition, verticalPosition);
    Require(
        PostMessageW(testState.windowHandle, TRIGGER_CONTEXT_MENU_MESSAGE, 0, 0) != FALSE,
        "Posting the context menu trigger failed");

    HWND menuWindowHandle = WaitForMenuWindow(testState.windowThreadIdentifier);
    Require(menuWindowHandle != nullptr, "The native context menu did not open");

    HMENU menuHandle = reinterpret_cast<HMENU>(SendMessageW(
        menuWindowHandle,
        GET_MENU_HANDLE_MESSAGE,
        0,
        0));
    Require(menuHandle != nullptr, "The native context menu handle was unavailable");
    Require(
        GetMenuItemCount(menuHandle) == AUGMENTED_MENU_ITEM_COUNT,
        "The augmented native context menu had the wrong item count");
    RequireMenuText(
        menuHandle,
        0,
        SHOW_NETWORK_WARNINGS_MENU_TEXT,
        "The first official Outlook command changed");
    RequireMenuText(
        menuHandle,
        OFFICIAL_MENU_ITEM_COUNT - 1,
        OPEN_OUTLOOK_MENU_TEXT,
        "The final official Outlook command changed");
    RequireMenuText(
        menuHandle,
        CLOSE_OUTLOOK_MENU_POSITION,
        CLOSE_OUTLOOK_MENU_TEXT,
        "The Close Outlook command was not appended");
    return menuHandle;
}

void ClickMenuItem(HMENU menuHandle, UINT position)
{
    RECT commandRectangle{};
    Require(
        GetMenuItemRect(nullptr, menuHandle, position, &commandRectangle) != FALSE,
        "GetMenuItemRect failed");
    int horizontalPosition = (commandRectangle.left + commandRectangle.right) / 2;
    int verticalPosition = (commandRectangle.top + commandRectangle.bottom) / 2;
    SetCursorPos(horizontalPosition, verticalPosition);
    mouse_event(MOUSEEVENTF_LEFTDOWN, 0, 0, 0, 0);
    mouse_event(MOUSEEVENTF_LEFTUP, 0, 0, 0, 0);
}
}

int wmain()
{
    TrayMenuTestState testState;
    testState.windowReadyEvent = CreateEventW(nullptr, TRUE, FALSE, nullptr);
    testState.contextMenuCompleteEvent = CreateEventW(nullptr, TRUE, FALSE, nullptr);
    Require(testState.windowReadyEvent != nullptr, "CreateEventW failed for the window-ready event");
    Require(
        testState.contextMenuCompleteEvent != nullptr,
        "CreateEventW failed for the context-menu-complete event");

    HANDLE windowThreadHandle = CreateThread(
        nullptr,
        0,
        NotificationWindowThreadProcedure,
        &testState,
        0,
        nullptr);
    Require(windowThreadHandle != nullptr, "CreateThread failed");
    Require(
        WaitForSingleObject(testState.windowReadyEvent, TEST_TIMEOUT_MILLISECONDS) ==
            WAIT_OBJECT_0,
        "The notification window thread did not initialize");
    Require(testState.wasWindowCreated, "The notification window was not created");

    OutlookCloseToTray::TrayMenuHook trayMenuHook(QuitRequestCallback, &testState);
    Require(
        SUCCEEDED(trayMenuHook.Attach(GetCurrentProcessId(), GetModuleHandleW(nullptr))),
        "TrayMenuHook::Attach failed");

    HMENU officialCommandMenuHandle = OpenAndInspectMenu(testState);
    ClickMenuItem(officialCommandMenuHandle, 0);
    Require(
        WaitForSingleObject(
            testState.contextMenuCompleteEvent,
            TEST_TIMEOUT_MILLISECONDS) == WAIT_OBJECT_0,
        "The native context menu did not return its official command");
    Require(
        testState.returnedCommandIdentifier.load(std::memory_order_acquire) ==
            SHOW_NETWORK_WARNINGS_COMMAND_IDENTIFIER,
        "The official Outlook command identifier was not returned unchanged");
    Require(
        testState.quitRequestCount.load(std::memory_order_acquire) == 0,
        "An official Outlook command incorrectly requested quit");

    HMENU closeCommandMenuHandle = OpenAndInspectMenu(testState);
    ClickMenuItem(closeCommandMenuHandle, CLOSE_OUTLOOK_MENU_POSITION);
    Require(
        WaitForSingleObject(
            testState.contextMenuCompleteEvent,
            TEST_TIMEOUT_MILLISECONDS) == WAIT_OBJECT_0,
        "The native context menu did not close");
    Require(
        testState.returnedCommandIdentifier.load(std::memory_order_acquire) == 0,
        "Close Outlook leaked its private command identifier to Outlook");
    Require(
        testState.quitRequestCount.load(std::memory_order_acquire) == 1,
        "Close Outlook did not request quit exactly once");
    Require(
        testState.quitRequestThreadIdentifier.load(std::memory_order_acquire) ==
            testState.windowThreadIdentifier,
        "The quit request did not originate on the notification window thread");

    trayMenuHook.Detach();
    PostMessageW(testState.windowHandle, WM_CLOSE, 0, 0);
    Require(
        WaitForSingleObject(windowThreadHandle, TEST_TIMEOUT_MILLISECONDS) == WAIT_OBJECT_0,
        "The notification window thread did not exit");

    CloseHandle(windowThreadHandle);
    CloseHandle(testState.contextMenuCompleteEvent);
    CloseHandle(testState.windowReadyEvent);
    std::puts("TrayMenuHook tests passed.");
    return 0;
}
