#include "WindowPlacement.h"

namespace OutlookCloseToTray
{
namespace
{
class PhysicalDpiAwarenessScope final
{
public:
    PhysicalDpiAwarenessScope() noexcept
    {
        // Placement APIs virtualize coordinates to the calling thread's DPI context
        SetLastError(ERROR_SUCCESS);
        previousContext_ =
            SetThreadDpiAwarenessContext(DPI_AWARENESS_CONTEXT_PER_MONITOR_AWARE);
        if (previousContext_ == nullptr)
        {
            DWORD error = GetLastError();
            result_ = error == ERROR_SUCCESS ? E_FAIL : HRESULT_FROM_WIN32(error);
        }
    }

    PhysicalDpiAwarenessScope(const PhysicalDpiAwarenessScope&) = delete;
    PhysicalDpiAwarenessScope& operator=(const PhysicalDpiAwarenessScope&) = delete;

    ~PhysicalDpiAwarenessScope() noexcept
    {
        if (previousContext_ != nullptr)
        {
            SetThreadDpiAwarenessContext(previousContext_);
        }
    }

    HRESULT GetResult() const noexcept
    {
        return result_;
    }

private:
    DPI_AWARENESS_CONTEXT previousContext_ = nullptr;
    HRESULT result_ = S_OK;
};
}

HRESULT CaptureWindowPlacement(HWND windowHandle, WINDOWPLACEMENT* windowPlacement) noexcept
{
    if (windowHandle == nullptr || windowPlacement == nullptr)
    {
        return E_INVALIDARG;
    }

    PhysicalDpiAwarenessScope dpiAwarenessScope;
    if (FAILED(dpiAwarenessScope.GetResult()))
    {
        return dpiAwarenessScope.GetResult();
    }

    WINDOWPLACEMENT capturedPlacement{};
    capturedPlacement.length = sizeof(capturedPlacement);
    SetLastError(ERROR_SUCCESS);
    if (GetWindowPlacement(windowHandle, &capturedPlacement) == FALSE)
    {
        DWORD error = GetLastError();
        return error == ERROR_SUCCESS ? E_FAIL : HRESULT_FROM_WIN32(error);
    }

    *windowPlacement = capturedPlacement;
    return S_OK;
}

HRESULT ApplyMinimizedWindowPlacement(
    HWND windowHandle,
    const WINDOWPLACEMENT& sourcePlacement) noexcept
{
    if (windowHandle == nullptr)
    {
        return E_INVALIDARG;
    }

    PhysicalDpiAwarenessScope dpiAwarenessScope;
    if (FAILED(dpiAwarenessScope.GetResult()))
    {
        return dpiAwarenessScope.GetResult();
    }

    bool shouldRestoreToMaximized =
        sourcePlacement.showCmd == SW_SHOWMAXIMIZED ||
        (sourcePlacement.flags & WPF_RESTORETOMAXIMIZED) != 0;

    WINDOWPLACEMENT minimizedPlacement = sourcePlacement;
    minimizedPlacement.length = sizeof(minimizedPlacement);
    minimizedPlacement.flags = shouldRestoreToMaximized ? WPF_RESTORETOMAXIMIZED : 0;
    minimizedPlacement.showCmd = SW_SHOWMINIMIZED;

    SetLastError(ERROR_SUCCESS);
    if (SetWindowPlacement(windowHandle, &minimizedPlacement) == FALSE)
    {
        DWORD error = GetLastError();
        return error == ERROR_SUCCESS ? E_FAIL : HRESULT_FROM_WIN32(error);
    }

    return S_OK;
}
}
