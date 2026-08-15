#pragma once

#include <windows.h>

namespace OutlookCloseToTray
{
/// <summary>Captures physical normal bounds and restore state of a top-level window.</summary>
HRESULT CaptureWindowPlacement(HWND windowHandle, WINDOWPLACEMENT* windowPlacement) noexcept;

/// <summary>Applies physical captured bounds while leaving the target minimized.</summary>
HRESULT ApplyMinimizedWindowPlacement(
    HWND windowHandle,
    const WINDOWPLACEMENT& sourcePlacement) noexcept;
}
