// ==WindhawkMod==
// @id              slick-window-arrangement
// @name            Slick Window Arrangement
// @description     Make window arrangement more slick and pleasant with a sliding animation and snapping
// @version         1.0.2
// @author          m417z
// @github          https://github.com/m417z
// @twitter         https://twitter.com/m417z
// @homepage        https://m417z.com/
// @include         *
// @compilerOptions -lcomctl32 -ldwmapi
// ==/WindhawkMod==

// Source code is published under The GNU General Public License v3.0.
//
// For bug reports and feature requests, please open an issue here:
// https://github.com/ramensoftware/windhawk-mods/issues
//
// For pull requests, development takes place here:
// https://github.com/m417z/my-windhawk-mods

// ==WindhawkModReadme==
/*
# Slick Window Arrangement

Window arrangement is boring, make it more slick and pleasant with a
sliding animation and window snapping.

![demonstration](https://i.imgur.com/GB4guXU.gif)
*/
// ==/WindhawkModReadme==

// ==WindhawkModSettings==
/*
- SnapWindowsWhenDragging: true
  $name: Snap windows when dragging
- SnapWindowsDistance: 25
  $name: Snap windows distance
  $description: Set the required distance for windows to snap to other windows
- KeysToDisableSnapping:
  - Ctrl: false
  - Alt: true
  - Shift: false
  $name: Keys to temporarily disable snapping
  $description: A combination of keys that can be used to temporarily disable snapping
- SlidingAnimation: true
  $name: Sliding animation
  $description: Keep sliding the window after it's being moved
- SnapWindowsWhenSliding: true
  $name: Snap windows when sliding
- SlidingAnimationSlowdown: 15
  $name: Sliding animation slowdown
  $description: Set a smaller value for a sliding animation that lasts longer (between 1 and 99)
- SnapWindowsWhenResizing: true
  $name: Snap windows when resizing
- SlidingAnimationWhenResizing: true
  $name: Sliding animation when resizing
- SnapWindowsWhenResizing: true
  $name: Snap windows when resizing
- SnapWindowsToAlignedEdges: true
  $name: Snap to aligned edges
  $description: Align matching edges (e.g. top-to-top, left-to-left) with other windows on the same monitor
- SlidingAnimationWhenResizing: true
  $name: Sliding animation when resizing
*/
// ==/WindhawkModSettings==

#include <dwmapi.h>
#include <shellscalingapi.h>
#include <shobjidl.h>
#include <tlhelp32.h>
#include <windowsx.h>

#include <algorithm>
#include <atomic>
#include <climits>
#include <cmath>
#include <cwchar>
#include <memory>
#include <mutex>
#include <optional>
#include <set>
#include <tuple>
#include <unordered_map>
#include <unordered_set>
#include <vector>

struct {
    bool snapWindowsWhenDragging;
    bool snapWindowsWhenResizing;
    bool snapWindowsToAlignedEdges;
    int snapWindowsDistance;
    bool keysToDisableSnappingCtrl;
    bool keysToDisableSnappingAlt;
    bool keysToDisableSnappingShift;
    bool slidingAnimation;
    bool slidingAnimationWhenResizing;
    bool snapWindowsWhenSliding;
    int slidingAnimationSlowdown;
} g_settings;

#ifndef SWP_STATECHANGED
#define SWP_STATECHANGED 0x8000
#endif

typedef DPI_AWARENESS_CONTEXT (WINAPI *GetThreadDpiAwarenessContext_t)();
GetThreadDpiAwarenessContext_t pGetThreadDpiAwarenessContext;

typedef DPI_AWARENESS_CONTEXT (WINAPI *SetThreadDpiAwarenessContext_t)(DPI_AWARENESS_CONTEXT dpiContext);
SetThreadDpiAwarenessContext_t pSetThreadDpiAwarenessContext;

typedef DPI_AWARENESS (WINAPI *GetAwarenessFromDpiAwarenessContext_t)(DPI_AWARENESS_CONTEXT value);
GetAwarenessFromDpiAwarenessContext_t pGetAwarenessFromDpiAwarenessContext;

typedef UINT (WINAPI *GetDpiForSystem_t)();
GetDpiForSystem_t pGetDpiForSystem;

typedef UINT (WINAPI *GetDpiForWindow_t)(HWND hwnd);
GetDpiForWindow_t pGetDpiForWindow;

typedef BOOL (WINAPI *IsWindowArranged_t)(HWND hwnd);
IsWindowArranged_t pIsWindowArranged;

typedef HRESULT (WINAPI *GetDpiForMonitor_t)(HMONITOR hmonitor, MONITOR_DPI_TYPE dpiType, UINT *dpiX, UINT *dpiY);
GetDpiForMonitor_t pGetDpiForMonitor;

// https://devblogs.microsoft.com/oldnewthing/20200302-00/?p=103507
BOOL IsWindowCloaked(HWND hwnd)
{
    BOOL isCloaked = FALSE;
    return SUCCEEDED(DwmGetWindowAttribute(hwnd, DWMWA_CLOAKED,
        &isCloaked, sizeof(isCloaked))) && isCloaked;
}

BOOL GetWindowFrameBounds(HWND hWnd, LPRECT lpRect)
{
    if (FAILED(DwmGetWindowAttribute(hWnd, DWMWA_EXTENDED_FRAME_BOUNDS, lpRect, sizeof(*lpRect))) &&
        !GetWindowRect(hWnd, lpRect)) {
        return FALSE;
    }

    if (pGetThreadDpiAwarenessContext && pGetAwarenessFromDpiAwarenessContext &&
        pGetAwarenessFromDpiAwarenessContext(pGetThreadDpiAwarenessContext()) == DPI_AWARENESS_PER_MONITOR_AWARE) {
        // No scaling is needed.
        return TRUE;
    }

    if (pSetThreadDpiAwarenessContext && pGetDpiForMonitor && pGetDpiForSystem) {
        auto prevThreadDpiAwarenessContext =
            pSetThreadDpiAwarenessContext(DPI_AWARENESS_CONTEXT_PER_MONITOR_AWARE_V2);

        HMONITOR monitor = MonitorFromWindow(hWnd, MONITOR_DEFAULTTONEAREST);

        MONITORINFO monitorInfo = { sizeof(monitorInfo) };
        GetMonitorInfo(monitor, &monitorInfo);
        OffsetRect(lpRect, -monitorInfo.rcMonitor.left, -monitorInfo.rcMonitor.top);

        UINT dpiFromX, dpiFromY;
        pGetDpiForMonitor(monitor, MDT_EFFECTIVE_DPI, &dpiFromX, &dpiFromY);
        UINT dpiFrom = dpiFromX; // dpiFromX and dpiFromY are equal

        pSetThreadDpiAwarenessContext(prevThreadDpiAwarenessContext);

        UINT dpiTo = pGetDpiForSystem();

        lpRect->left = MulDiv(lpRect->left, dpiTo, dpiFrom);
        lpRect->top = MulDiv(lpRect->top, dpiTo, dpiFrom);
        lpRect->right = MulDiv(lpRect->right, dpiTo, dpiFrom);
        lpRect->bottom = MulDiv(lpRect->bottom, dpiTo, dpiFrom);

        GetMonitorInfo(monitor, &monitorInfo);
        OffsetRect(lpRect, monitorInfo.rcMonitor.left, monitorInfo.rcMonitor.top);
    }

    return TRUE;
}

class WindowMagnet {
public:
    WindowMagnet(HWND hTargetWnd) {
        CalculateMetrics(hTargetWnd);

        InitialWndEnumProcParam enumParam;
        enumParam.hTargetWnd = hTargetWnd;
        EnumWindows(InitialWndEnumProc, (LPARAM)&enumParam);

        for (auto it = enumParam.windowRects.rbegin(); it != enumParam.windowRects.rend(); ++it) {
            const auto& rc = it->rc;

            RemoveOverlappedTargets(magnetTargetsLeft, rc.left, rc.right, rc.top, rc.bottom);
            RemoveOverlappedTargets(magnetTargetsTop, rc.top, rc.bottom, rc.left, rc.right);
            RemoveOverlappedTargets(magnetTargetsRight, rc.left, rc.right, rc.top, rc.bottom);
            RemoveOverlappedTargets(magnetTargetsBottom, rc.top, rc.bottom, rc.left, rc.right);

            magnetTargetsLeft.emplace(rc.left, rc.top, rc.bottom);
            magnetTargetsTop.emplace(rc.top, rc.left, rc.right);
            magnetTargetsRight.emplace(rc.right, rc.top, rc.bottom);
            magnetTargetsBottom.emplace(rc.bottom, rc.left, rc.right);

            RemoveOverlappedTargets(alignedTargetsLeft, rc.left, rc.right, rc.top, rc.bottom);
            RemoveOverlappedTargets(alignedTargetsTop, rc.top, rc.bottom, rc.left, rc.right);
            RemoveOverlappedTargets(alignedTargetsRight, rc.left, rc.right, rc.top, rc.bottom);
            RemoveOverlappedTargets(alignedTargetsBottom, rc.top, rc.bottom, rc.left, rc.right);

            if (it->includeInAligned) {
                alignedTargetsLeft.emplace(rc.left, rc.top, rc.bottom);
                alignedTargetsTop.emplace(rc.top, rc.left, rc.right);
                alignedTargetsRight.emplace(rc.right, rc.top, rc.bottom);
                alignedTargetsBottom.emplace(rc.bottom, rc.left, rc.right);
            }
        }

        EnumDisplayMonitors(nullptr, nullptr, InitialMonitorEnumProc, (LPARAM)this);
    }

    void MagnetMove(HWND hSourceWnd, int* x, int* y, int* cx, int* cy) {
        if (IsSnappingTemporarilyDisabled()) {
            return;
        }

        CalculateMetrics(hSourceWnd);

        RECT sourceRect = {
            *x + windowBorderRect.left,
            *y + windowBorderRect.top,
            *x + *cx - windowBorderRect.right,
            *y + *cy - windowBorderRect.bottom
        };

        int newX = *x;
        int newY = *y;

        MONITORINFO mi = { sizeof(mi) };
        bool hasMonitor = g_settings.snapWindowsToAlignedEdges &&
            GetMonitorInfo(MonitorFromRect(&sourceRect, MONITOR_DEFAULTTONEAREST), &mi);

        long targetLeft = FindClosestTarget(magnetTargetsLeft,
            sourceRect.right, sourceRect.top, sourceRect.bottom, magnetPixels);
        long targetRight = FindClosestTarget(magnetTargetsRight,
            sourceRect.left, sourceRect.top, sourceRect.bottom, magnetPixels);

        long bestDeltaX = LONG_MAX;
        auto considerDeltaX = [&](long delta) {
            if (bestDeltaX == LONG_MAX || std::abs(delta) < std::abs(bestDeltaX)) {
                bestDeltaX = delta;
            }
        };

        if (targetLeft != LONG_MAX) {
            considerDeltaX(targetLeft - sourceRect.right);
        }
        if (targetRight != LONG_MAX) {
            considerDeltaX(targetRight - sourceRect.left);
        }
        if (hasMonitor) {
            long alignLeft = FindClosestAlignedTarget(alignedTargetsLeft,
                sourceRect.left, mi.rcMonitor, true, magnetPixels);
            long alignRight = FindClosestAlignedTarget(alignedTargetsRight,
                sourceRect.right, mi.rcMonitor, true, magnetPixels);
            if (alignLeft != LONG_MAX) {
                considerDeltaX(alignLeft - sourceRect.left);
            }
            if (alignRight != LONG_MAX) {
                considerDeltaX(alignRight - sourceRect.right);
            }
        }
        if (bestDeltaX != LONG_MAX) {
            newX = *x + bestDeltaX;
        }

        long targetTop = FindClosestTarget(magnetTargetsTop,
            sourceRect.bottom, sourceRect.left, sourceRect.right, magnetPixels);
        long targetBottom = FindClosestTarget(magnetTargetsBottom,
            sourceRect.top, sourceRect.left, sourceRect.right, magnetPixels);

        long bestDeltaY = LONG_MAX;
        auto considerDeltaY = [&](long delta) {
            if (bestDeltaY == LONG_MAX || std::abs(delta) < std::abs(bestDeltaY)) {
                bestDeltaY = delta;
            }
        };

        if (targetTop != LONG_MAX) {
            considerDeltaY(targetTop - sourceRect.bottom);
        }
        if (targetBottom != LONG_MAX) {
            considerDeltaY(targetBottom - sourceRect.top);
        }
        if (hasMonitor) {
            long alignTop = FindClosestAlignedTarget(alignedTargetsTop,
                sourceRect.top, mi.rcMonitor, false, magnetPixels);
            long alignBottom = FindClosestAlignedTarget(alignedTargetsBottom,
                sourceRect.bottom, mi.rcMonitor, false, magnetPixels);
            if (alignTop != LONG_MAX) {
                considerDeltaY(alignTop - sourceRect.top);
            }
            if (alignBottom != LONG_MAX) {
                considerDeltaY(alignBottom - sourceRect.bottom);
            }
        }
        if (bestDeltaY != LONG_MAX) {
            newY = *y + bestDeltaY;
        }

        if (newX != *x || newY != *y) {
            // Make sure the title bar is within a work area, otherwise
            // the window might become undraggable.
            RECT targetRect = {
                newX + windowBorderRect.left,
                newY + windowBorderRect.top,
                newX + *cx - windowBorderRect.right,
                newY + windowBorderRect.top + 1
            };

            if (IsRectInWorkArea(targetRect)) {
                *x = newX;
                *y = newY;
            }
        }
    }

    void MagnetResize(HWND hSourceWnd, WPARAM sizingEdge, RECT* rect,
        bool* snappedX = nullptr, bool* snappedY = nullptr) {
        if (snappedX) {
            *snappedX = false;
        }
        if (snappedY) {
            *snappedY = false;
        }

        if (IsSnappingTemporarilyDisabled()) {
            return;
        }

        CalculateMetrics(hSourceWnd);

        bool dragLeft = sizingEdge == WMSZ_LEFT || sizingEdge == WMSZ_TOPLEFT || sizingEdge == WMSZ_BOTTOMLEFT;
        bool dragRight = sizingEdge == WMSZ_RIGHT || sizingEdge == WMSZ_TOPRIGHT || sizingEdge == WMSZ_BOTTOMRIGHT;
        bool dragTop = sizingEdge == WMSZ_TOP || sizingEdge == WMSZ_TOPLEFT || sizingEdge == WMSZ_TOPRIGHT;
        bool dragBottom = sizingEdge == WMSZ_BOTTOM || sizingEdge == WMSZ_BOTTOMLEFT || sizingEdge == WMSZ_BOTTOMRIGHT;

        if (!dragLeft && !dragRight && !dragTop && !dragBottom) {
            return;
        }

        RECT sourceRect = {
            rect->left + windowBorderRect.left,
            rect->top + windowBorderRect.top,
            rect->right - windowBorderRect.right,
            rect->bottom - windowBorderRect.bottom
        };

        MONITORINFO mi = { sizeof(mi) };
        bool hasMonitor = g_settings.snapWindowsToAlignedEdges &&
            GetMonitorInfo(MonitorFromRect(&sourceRect, MONITOR_DEFAULTTONEAREST), &mi);

        RECT newRect = *rect;

        auto pickCloser = [](long source, long candA, long candB) {
            if (candA == LONG_MAX) return candB;
            if (candB == LONG_MAX) return candA;
            return (std::abs(source - candA) <= std::abs(source - candB)) ? candA : candB;
        };

        if (dragLeft) {
            long targetRight = FindClosestTarget(magnetTargetsRight,
                sourceRect.left, sourceRect.top, sourceRect.bottom, magnetPixels);
            long alignLeft = hasMonitor
                ? FindClosestAlignedTarget(alignedTargetsLeft, sourceRect.left, mi.rcMonitor, true, magnetPixels)
                : LONG_MAX;
            long bestTarget = pickCloser(sourceRect.left, targetRight, alignLeft);
            if (bestTarget != LONG_MAX) {
                long candidateLeft = bestTarget - windowBorderRect.left;
                long newWidth = rect->right - candidateLeft;
                if (newWidth >= windowMinMaxInfo.ptMinTrackSize.x &&
                    newWidth <= windowMinMaxInfo.ptMaxTrackSize.x) {
                    newRect.left = candidateLeft;
                    if (snappedX) {
                        *snappedX = true;
                    }
                }
            }
        }
        else if (dragRight) {
            long targetLeft = FindClosestTarget(magnetTargetsLeft,
                sourceRect.right, sourceRect.top, sourceRect.bottom, magnetPixels);
            long alignRight = hasMonitor
                ? FindClosestAlignedTarget(alignedTargetsRight, sourceRect.right, mi.rcMonitor, true, magnetPixels)
                : LONG_MAX;
            long bestTarget = pickCloser(sourceRect.right, targetLeft, alignRight);
            if (bestTarget != LONG_MAX) {
                long candidateRight = bestTarget + windowBorderRect.right;
                long newWidth = candidateRight - rect->left;
                if (newWidth >= windowMinMaxInfo.ptMinTrackSize.x &&
                    newWidth <= windowMinMaxInfo.ptMaxTrackSize.x) {
                    newRect.right = candidateRight;
                    if (snappedX) {
                        *snappedX = true;
                    }
                }
            }
        }

        if (dragTop) {
            long targetBottom = FindClosestTarget(magnetTargetsBottom,
                sourceRect.top, sourceRect.left, sourceRect.right, magnetPixels);
            long alignTop = hasMonitor
                ? FindClosestAlignedTarget(alignedTargetsTop, sourceRect.top, mi.rcMonitor, false, magnetPixels)
                : LONG_MAX;
            long bestTarget = pickCloser(sourceRect.top, targetBottom, alignTop);
            if (bestTarget != LONG_MAX) {
                long candidateTop = bestTarget - windowBorderRect.top;
                long newHeight = rect->bottom - candidateTop;
                if (newHeight >= windowMinMaxInfo.ptMinTrackSize.y &&
                    newHeight <= windowMinMaxInfo.ptMaxTrackSize.y) {
                    newRect.top = candidateTop;
                    if (snappedY) {
                        *snappedY = true;
                    }
                }
            }
        }
        else if (dragBottom) {
            long targetTop = FindClosestTarget(magnetTargetsTop,
                sourceRect.bottom, sourceRect.left, sourceRect.right, magnetPixels);
            long alignBottom = hasMonitor
                ? FindClosestAlignedTarget(alignedTargetsBottom, sourceRect.bottom, mi.rcMonitor, false, magnetPixels)
                : LONG_MAX;
            long bestTarget = pickCloser(sourceRect.bottom, targetTop, alignBottom);
            if (bestTarget != LONG_MAX) {
                long candidateBottom = bestTarget + windowBorderRect.bottom;
                long newHeight = candidateBottom - rect->top;
                if (newHeight >= windowMinMaxInfo.ptMinTrackSize.y &&
                    newHeight <= windowMinMaxInfo.ptMaxTrackSize.y) {
                    newRect.bottom = candidateBottom;
                    if (snappedY) {
                        *snappedY = true;
                    }
                }
            }
        }

        if (!EqualRect(&newRect, rect)) {
            if (dragTop) {
                // Make sure the title bar stays within a work area, otherwise
                // the window might become undraggable.
                RECT titleRect = {
                    newRect.left + windowBorderRect.left,
                    newRect.top + windowBorderRect.top,
                    newRect.right - windowBorderRect.right,
                    newRect.top + windowBorderRect.top + 1
                };
                if (!IsRectInWorkArea(titleRect)) {
                    newRect.top = rect->top;
                    if (snappedY) {
                        *snappedY = false;
                    }
                }
            }

            *rect = newRect;
        }
    }

    const MINMAXINFO& GetMinMaxInfo() const {
        return windowMinMaxInfo;
    }

private:
    UINT windowDpi = -1;
    bool windowMaximized = false;
    RECT windowBorderRect{};
    MINMAXINFO windowMinMaxInfo{};

    int magnetPixels;
    std::set<std::tuple<long, long, long>> magnetTargetsLeft;
    std::set<std::tuple<long, long, long>> magnetTargetsTop;
    std::set<std::tuple<long, long, long>> magnetTargetsRight;
    std::set<std::tuple<long, long, long>> magnetTargetsBottom;
    std::set<std::tuple<long, long, long>> alignedTargetsLeft;
    std::set<std::tuple<long, long, long>> alignedTargetsTop;
    std::set<std::tuple<long, long, long>> alignedTargetsRight;
    std::set<std::tuple<long, long, long>> alignedTargetsBottom;

    void CalculateMetrics(HWND hTargetWnd) {
        UINT prevWindowDpi = windowDpi;
        windowDpi = pGetDpiForWindow ? pGetDpiForWindow(hTargetWnd) : 0;

        bool prevWindowMaximized = windowMaximized;
        windowMaximized = IsZoomed(hTargetWnd);

        if (prevWindowDpi == windowDpi && prevWindowMaximized == windowMaximized) {
            return;
        }

        RECT rect, frame;
        if (GetWindowRect(hTargetWnd, &rect) && GetWindowFrameBounds(hTargetWnd, &frame)) {
            windowBorderRect.left = frame.left - rect.left;
            windowBorderRect.top = frame.top - rect.top;
            windowBorderRect.right = rect.right - frame.right;
            windowBorderRect.bottom = rect.bottom - frame.bottom;
        }

        windowMinMaxInfo = {};
        windowMinMaxInfo.ptMinTrackSize.x = GetSystemMetrics(SM_CXMINTRACK);
        windowMinMaxInfo.ptMinTrackSize.y = GetSystemMetrics(SM_CYMINTRACK);
        windowMinMaxInfo.ptMaxTrackSize.x = GetSystemMetrics(SM_CXMAXTRACK);
        windowMinMaxInfo.ptMaxTrackSize.y = GetSystemMetrics(SM_CYMAXTRACK);
        SendMessage(hTargetWnd, WM_GETMINMAXINFO, 0, (LPARAM)&windowMinMaxInfo);
        if (windowMinMaxInfo.ptMinTrackSize.x < 1) {
            windowMinMaxInfo.ptMinTrackSize.x = 1;
        }
        if (windowMinMaxInfo.ptMinTrackSize.y < 1) {
            windowMinMaxInfo.ptMinTrackSize.y = 1;
        }
        if (windowMinMaxInfo.ptMaxTrackSize.x <= 0) {
            windowMinMaxInfo.ptMaxTrackSize.x = LONG_MAX;
        }
        if (windowMinMaxInfo.ptMaxTrackSize.y <= 0) {
            windowMinMaxInfo.ptMaxTrackSize.y = LONG_MAX;
        }

        magnetPixels = g_settings.snapWindowsDistance;
        if (windowDpi) {
            magnetPixels = MulDiv(magnetPixels, windowDpi, 96);
        }
    }

    struct TargetRect {
        RECT rc;
        bool includeInAligned;
    };

    struct InitialWndEnumProcParam {
        HWND hTargetWnd = nullptr;
        std::vector<TargetRect> windowRects;
    };

    static BOOL CALLBACK InitialWndEnumProc(HWND hWnd, LPARAM lParam) {
        auto& param = *(InitialWndEnumProcParam*)lParam;

        if (hWnd == param.hTargetWnd) {
            return TRUE;
        }

        if (!IsWindowVisible(hWnd) || IsWindowCloaked(hWnd) || IsIconic(hWnd)) {
            return TRUE;
        }

        if (GetWindowLong(hWnd, GWL_EXSTYLE) & (WS_EX_NOACTIVATE | WS_EX_TOOLWINDOW)) {
            return TRUE;
        }

        RECT rc;
        if (!GetWindowFrameBounds(hWnd, &rc)) {
            return TRUE;
        }

        if (rc.left >= rc.right || rc.top >= rc.bottom) {
            return TRUE;
        }

        bool includeInAligned = (rc.right - rc.left) >= 16 && (rc.bottom - rc.top) >= 16;
        if (includeInAligned) {
            WCHAR className[64] = {};
            if (GetClassNameW(hWnd, className, ARRAYSIZE(className)) > 0) {
                static constexpr const WCHAR* kIgnoredAlignedClasses[] = {
                    L"Progman",
                    L"WorkerW",
                    L"Shell_TrayWnd",
                    L"Shell_SecondaryTrayWnd",
                    L"Windows.UI.Core.CoreWindow",
                    L"MultitaskingViewFrame",
                    L"ForegroundStaging",
                    L"ApplicationManager_DesktopShellWindow",
                };
                for (const WCHAR* ignored : kIgnoredAlignedClasses) {
                    if (wcscmp(className, ignored) == 0) {
                        includeInAligned = false;
                        break;
                    }
                }
            }
        }

        param.windowRects.push_back({ rc, includeInAligned });

        return TRUE;
    }

    static BOOL CALLBACK InitialMonitorEnumProc(HMONITOR monitor, HDC, LPRECT, LPARAM lParam) {
        auto& windowMagnet = *(WindowMagnet*)lParam;

        MONITORINFO monitorInfo = { sizeof(monitorInfo) };
        GetMonitorInfo(monitor, &monitorInfo);

        auto& rc = monitorInfo.rcWork;

        windowMagnet.magnetTargetsLeft.emplace(rc.right, rc.top, rc.bottom);
        windowMagnet.magnetTargetsTop.emplace(rc.bottom, rc.left, rc.right);
        windowMagnet.magnetTargetsRight.emplace(rc.left, rc.top, rc.bottom);
        windowMagnet.magnetTargetsBottom.emplace(rc.top, rc.left, rc.right);

        return TRUE;
    }

    static void RemoveOverlappedTargets(std::set<std::tuple<long, long, long>>& magnetTargets,
        long start, long end, long otherAxisStart, long otherAxisEnd) {
        for (auto it = magnetTargets.lower_bound({ start, otherAxisStart, otherAxisStart });
            it != magnetTargets.end();) {
            auto a = std::get<0>(*it);
            auto b = std::get<1>(*it);
            auto c = std::get<2>(*it);

            if (a > end || (a == end && b > otherAxisEnd)) {
                break;
            }

            if (otherAxisStart < c && otherAxisEnd > b) {
                it = magnetTargets.erase(it);

                if (otherAxisStart > b) {
                    magnetTargets.emplace(a, b, otherAxisStart);
                }

                if (otherAxisEnd < c) {
                    magnetTargets.emplace(a, otherAxisEnd, c);
                }
            }
            else {
                ++it;
            }
        }
    }

    static long FindClosestTarget(const std::set<std::tuple<long, long, long>>& magnetTargets,
        long source, long otherAxisStart, long otherAxisEnd, int magnetPixels) {
        long target = LONG_MAX;

        long iterStart = source - magnetPixels;
        long iterEnd = source + magnetPixels;

        for (auto it = magnetTargets.lower_bound({ iterStart, otherAxisStart, otherAxisStart });
            it != magnetTargets.end();
            ++it) {
            auto a = std::get<0>(*it);
            auto b = std::get<1>(*it);
            auto c = std::get<2>(*it);

            if (a > iterEnd || (a == iterEnd && b > otherAxisEnd)) {
                break;
            }

            if (target != LONG_MAX) {
                if (a == target) {
                    continue;
                }

                if (std::abs(source - a) >= std::abs(source - target)) {
                    break;
                }
            }

            if (otherAxisStart < c && otherAxisEnd > b) {
                target = a;
            }
        }

        return target;
    }

    static long FindClosestAlignedTarget(const std::set<std::tuple<long, long, long>>& alignedTargets,
        long source, const RECT& monitorRect, bool isVerticalEdge, int magnetPixels) {
        long target = LONG_MAX;

        long iterStart = source - magnetPixels;
        long iterEnd = source + magnetPixels;

        for (auto it = alignedTargets.lower_bound({ iterStart, LONG_MIN, LONG_MIN });
            it != alignedTargets.end();
            ++it) {
            auto a = std::get<0>(*it);
            auto b = std::get<1>(*it);
            auto c = std::get<2>(*it);

            if (a > iterEnd) {
                break;
            }

            bool onMonitor = isVerticalEdge
                ? (a >= monitorRect.left && a <= monitorRect.right &&
                   b < monitorRect.bottom && c > monitorRect.top)
                : (a >= monitorRect.top && a <= monitorRect.bottom &&
                   b < monitorRect.right && c > monitorRect.left);

            if (onMonitor && (target == LONG_MAX || std::abs(source - a) < std::abs(source - target))) {
                target = a;
            }
        }

        return target;
    }

    struct IsRectInWorkAreaMonitorEnumProcParam {
        const RECT* rc;
        bool inWorkArea;
    };

    static BOOL CALLBACK IsRectInWorkAreaMonitorEnumProc(HMONITOR monitor, HDC, LPRECT, LPARAM lParam) {
        auto& param = *(IsRectInWorkAreaMonitorEnumProcParam*)lParam;

        MONITORINFO monitorInfo = { sizeof(monitorInfo) };
        GetMonitorInfo(monitor, &monitorInfo);

        auto& rcA = *param.rc;
        auto& rcB = monitorInfo.rcWork;

        if (rcA.left < rcB.right && rcA.right > rcB.left &&
            rcA.top < rcB.bottom && rcA.bottom > rcB.top) {
            param.inWorkArea = true;
            return FALSE;
        }

        return TRUE;
    }

    static bool IsRectInWorkArea(const RECT& rc) {
        IsRectInWorkAreaMonitorEnumProcParam param;
        param.rc = &rc;
        param.inWorkArea = false;
        EnumDisplayMonitors(nullptr, nullptr, IsRectInWorkAreaMonitorEnumProc, (LPARAM)&param);
        return param.inWorkArea;
    }

    static bool IsSnappingTemporarilyDisabled() {
        if (!g_settings.keysToDisableSnappingCtrl &&
            !g_settings.keysToDisableSnappingAlt &&
            !g_settings.keysToDisableSnappingShift) {
            return false;
        }

        return
            (!g_settings.keysToDisableSnappingCtrl || GetKeyState(VK_CONTROL) < 0) &&
            (!g_settings.keysToDisableSnappingAlt || GetKeyState(VK_MENU) < 0) &&
            (!g_settings.keysToDisableSnappingShift || GetKeyState(VK_SHIFT) < 0);
    }
};

class WindowMoving {
public:
    WindowMoving(HWND hTargetWnd) :
        windowMagnet(hTargetWnd) {}

    void PreProcessPos(HWND hTargetWnd, int* x, int* y, int* cx, int* cy) {
        MovingState state = GetCurrentMovingState(hTargetWnd, *x, *y);

        // If window state changes, e.g. the window is snapped, don't adjust its
        // position, which could interfere with the snapping and doesn't make
        // sense in general.
        if (lastState && lastState->isMaximized == state.isMaximized &&
            lastState->isMinimized == state.isMinimized &&
            lastState->isArranged == state.isArranged) {
            // Adjust window pos, which can be off in the DPI contexts:
            // DPI_AWARENESS_CONTEXT_PER_MONITOR_AWARE
            // DPI_AWARENESS_CONTEXT_PER_MONITOR_AWARE_V2

            int lastDeltaX = GET_X_LPARAM(lastState->messagePos) - lastState->x;
            int lastDeltaY = GET_Y_LPARAM(lastState->messagePos) - lastState->y;

            int deltaX = GET_X_LPARAM(state.messagePos) - state.x;
            int deltaY = GET_Y_LPARAM(state.messagePos) - state.y;

            state.x -= lastDeltaX - deltaX;
            state.y -= lastDeltaY - deltaY;

            *x = state.x;
            *y = state.y;
        }

        lastState = state;

        windowMagnet.MagnetMove(hTargetWnd, x, y, cx, cy);
    }

    void MagnetResize(HWND hSourceWnd, WPARAM sizingEdge, RECT* rect,
        bool* snappedX = nullptr, bool* snappedY = nullptr) {
        windowMagnet.MagnetResize(hSourceWnd, sizingEdge, rect, snappedX, snappedY);
    }

    void ForgetLastPos() {
        lastState.reset();
    }

    WindowMagnet& GetWindowMagnet() {
        return windowMagnet;
    }

private:
    struct MovingState {
        bool isMinimized;
        bool isMaximized;
        bool isArranged;
        DWORD messagePos;
        int x;
        int y;
    };

    static MovingState GetCurrentMovingState(HWND hTargetWnd, int x, int y) {
        return MovingState{
            .isMinimized = !!IsMaximized(hTargetWnd),
            .isMaximized = !!IsMinimized(hTargetWnd),
            .isArranged = pIsWindowArranged && !!pIsWindowArranged(hTargetWnd),
            .messagePos = GetMessagePos(),
            .x = x,
            .y = y,
        };
    }

    std::optional<MovingState> lastState;
    WindowMagnet windowMagnet;
};

class WindowMove {
public:
    WindowMove() {}

    void Reset() {
        lastState.reset();
        sizingEdge.reset();
        snappedX = false;
        snappedY = false;
        for (auto& snapshotItem : snapshot) {
            snapshotItem = nullptr;
        }
    }

    void SetResizeSnapState(bool newSnappedX, bool newSnappedY) {
        snappedX = newSnappedX;
        snappedY = newSnappedY;
    }

    void UpdateWithNewPos(HWND hTargetWnd, int x, int y) {
        if (sizingEdge) {
            Reset();
        }
        UpdateSnapshot(hTargetWnd, std::nullopt, RECT{ x, y, x, y });
    }

    void UpdateWithNewResize(HWND hTargetWnd, WPARAM edge, int x, int y, int cx, int cy) {
        if (!sizingEdge || *sizingEdge != edge) {
            Reset();
        }
        UpdateSnapshot(hTargetWnd, edge, RECT{ x, y, x + cx, y + cy });
    }

    bool CompleteMove(int* x, int* y, double* velocityX, double* velocityY) {
        if (sizingEdge || !snapshot[0] || !snapshot[1]) {
            return false;
        }

        if (GetTickCount() - snapshot[0]->tickCount >= 100) {
            return false;
        }

        auto* winMoveLast = snapshot[0];
        auto* winMovePrev = snapshot[2] ? snapshot[2] : snapshot[1];

        int tickCountDiff = winMoveLast->tickCount - winMovePrev->tickCount;
        if (tickCountDiff <= 0) {
            return false;
        }

        *x = winMoveLast->rect.left;
        *y = winMoveLast->rect.top;

        // Velocity in client coordinates per second.
        *velocityX = 1000.0 * (winMoveLast->rect.left - winMovePrev->rect.left) / tickCountDiff;
        *velocityY = 1000.0 * (winMoveLast->rect.top - winMovePrev->rect.top) / tickCountDiff;

        return true;
    }

    bool CompleteResize(WPARAM* edge, RECT* rect,
        double* velLeft, double* velTop, double* velRight, double* velBottom) {
        if (!sizingEdge || !snapshot[0] || !snapshot[1]) {
            return false;
        }

        if (GetTickCount() - snapshot[0]->tickCount >= 100) {
            return false;
        }

        auto* winMoveLast = snapshot[0];
        auto* winMovePrev = snapshot[2] ? snapshot[2] : snapshot[1];

        int tickCountDiff = winMoveLast->tickCount - winMovePrev->tickCount;
        if (tickCountDiff <= 0) {
            return false;
        }

        *edge = *sizingEdge;
        *rect = winMoveLast->rect;

        bool dragLeft = *edge == WMSZ_LEFT || *edge == WMSZ_TOPLEFT || *edge == WMSZ_BOTTOMLEFT;
        bool dragRight = *edge == WMSZ_RIGHT || *edge == WMSZ_TOPRIGHT || *edge == WMSZ_BOTTOMRIGHT;
        bool dragTop = *edge == WMSZ_TOP || *edge == WMSZ_TOPLEFT || *edge == WMSZ_TOPRIGHT;
        bool dragBottom = *edge == WMSZ_BOTTOM || *edge == WMSZ_BOTTOMLEFT || *edge == WMSZ_BOTTOMRIGHT;

        *velLeft = (dragLeft && !snappedX)
            ? 1000.0 * (winMoveLast->rect.left - winMovePrev->rect.left) / tickCountDiff
            : 0.0;
        *velRight = (dragRight && !snappedX)
            ? 1000.0 * (winMoveLast->rect.right - winMovePrev->rect.right) / tickCountDiff
            : 0.0;
        *velTop = (dragTop && !snappedY)
            ? 1000.0 * (winMoveLast->rect.top - winMovePrev->rect.top) / tickCountDiff
            : 0.0;
        *velBottom = (dragBottom && !snappedY)
            ? 1000.0 * (winMoveLast->rect.bottom - winMovePrev->rect.bottom) / tickCountDiff
            : 0.0;

        return *velLeft != 0.0 || *velTop != 0.0 || *velRight != 0.0 || *velBottom != 0.0;
    }

private:
    struct WindowState {
        bool isMinimized;
        bool isMaximized;
        bool isArranged;
    };

    struct MoveSnapshot {
        DWORD tickCount;
        RECT rect;
    };

    void UpdateSnapshot(HWND hTargetWnd, std::optional<WPARAM> edge, const RECT& rect) {
        DWORD tickCount = GetTickCount();

        if (snapshot[0] && tickCount - snapshot[0]->tickCount >= 100) {
            // Waited for too long, reset.
            Reset();
        }

        WindowState state = GetWindowState(hTargetWnd);
        if (lastState && (state.isMinimized != lastState->isMinimized ||
                          state.isMaximized != lastState->isMaximized ||
                          state.isArranged != lastState->isArranged)) {
            // Window state changed, e.g. it was snapped, reset.
            Reset();
        }

        lastState = state;
        sizingEdge = edge;

        if (!snapshot[0]) {
            snapshot[0] = &snapshotStorage[0];
        }
        else if (!snapshot[1]) {
            snapshot[1] = &snapshotStorage[0];
            snapshot[0] = &snapshotStorage[1];
        }

        if (snapshot[1] && tickCount - snapshot[1]->tickCount >= 100) {
            if (!snapshot[2]) {
                snapshot[2] = &snapshotStorage[2];
            }

            auto* temp = snapshot[2];
            snapshot[2] = snapshot[1];
            snapshot[1] = snapshot[0];
            snapshot[0] = temp;
        }

        snapshot[0]->tickCount = tickCount;
        snapshot[0]->rect = rect;
    }

    static WindowState GetWindowState(HWND hTargetWnd) {
        return WindowState{
            .isMinimized = !!IsMaximized(hTargetWnd),
            .isMaximized = !!IsMinimized(hTargetWnd),
            .isArranged = pIsWindowArranged && !!pIsWindowArranged(hTargetWnd),
        };
    }

    std::optional<WindowState> lastState;
    std::optional<WPARAM> sizingEdge;
    bool snappedX = false;
    bool snappedY = false;
    MoveSnapshot snapshotStorage[3];
    MoveSnapshot* snapshot[3]{};
};

struct WindowSlideTimer {
public:
    WindowSlideTimer(TIMERPROC proc, int cursorX, int cursorY, int x, int y,
        double velocityX, double velocityY, std::optional<WindowMagnet> windowMagnet) :
        isSizing(false), cursorPoint{ cursorX, cursorY },
        x((double)x), y((double)y), velocityX(velocityX), velocityY(velocityY),
        windowMagnet(std::move(windowMagnet)) {
        timerId = SetTimer(nullptr, 0, 10, proc);

        HMONITOR monitor = MonitorFromPoint(cursorPoint, MONITOR_DEFAULTTONEAREST);

        MONITORINFO monitorInfo = { sizeof(monitorInfo) };
        GetMonitorInfo(monitor, &monitorInfo);
        CopyRect(&workArea, &monitorInfo.rcWork);
    }

    WindowSlideTimer(TIMERPROC proc, WPARAM sizingEdge, RECT rect,
        double velLeft, double velTop, double velRight, double velBottom,
        std::optional<WindowMagnet> windowMagnet) :
        isSizing(true), sizingEdge(sizingEdge),
        left((double)rect.left), top((double)rect.top),
        right((double)rect.right), bottom((double)rect.bottom),
        velLeft(velLeft), velTop(velTop), velRight(velRight), velBottom(velBottom),
        windowMagnet(std::move(windowMagnet)) {
        timerId = SetTimer(nullptr, 0, 10, proc);

        HMONITOR monitor = MonitorFromRect(&rect, MONITOR_DEFAULTTONEAREST);

        MONITORINFO monitorInfo = { sizeof(monitorInfo) };
        GetMonitorInfo(monitor, &monitorInfo);
        CopyRect(&workArea, &monitorInfo.rcWork);
    }

    ~WindowSlideTimer() {
        KillTimer(nullptr, timerId);
    }

    WindowSlideTimer(const WindowSlideTimer&) = delete;
    WindowSlideTimer(WindowSlideTimer&&) = delete;
    WindowSlideTimer& operator=(const WindowSlideTimer&) = delete;
    WindowSlideTimer& operator=(WindowSlideTimer&&) = delete;

    UINT_PTR GetTimerId() const {
        return timerId;
    }

    bool SlideNextFrame(HWND hWnd) {
        if (isSizing) {
            return SlideNextResizeFrame(hWnd);
        }

        RECT rect;
        GetWindowRect(hWnd, &rect);
        if (frame != 0) {
            // If the window's position or size changed, stop timer.
            if (
                lastX != rect.left ||
                lastY != rect.top ||
                lastCx != rect.right - rect.left ||
                lastCy != rect.bottom - rect.top
            ) {
                return false;
            }
        }

        int prevX = (int)x;
        int prevY = (int)y;

        // The default timer resolution on Windows is 15.6 ms.
        x += velocityX / (1000.0 / 15.6);
        y += velocityY / (1000.0 / 15.6);

        int currentX = (int)x;
        int currentY = (int)y;

        if (currentX == prevX && currentY == prevY) {
            return false;
        }

        POINT anchor{ currentX + cursorPoint.x, currentY + cursorPoint.y };
        if (!PtInRect(&workArea, anchor)) {
            bool foundNewMonitor = false;

            HMONITOR monitor = MonitorFromPoint(anchor, MONITOR_DEFAULTTONULL);
            if (monitor) {
                MONITORINFO monitorInfo = { sizeof(monitorInfo) };
                GetMonitorInfo(monitor, &monitorInfo);
                if (PtInRect(&monitorInfo.rcWork, anchor)) {
                    foundNewMonitor = true;
                    CopyRect(&workArea, &monitorInfo.rcWork);
                }
            }

            if (!foundNewMonitor) {
                if (anchor.x < workArea.left) {
                    x = workArea.left - cursorPoint.x;
                    velocityX = -velocityX * .05;
                }
                else if (anchor.x > workArea.right) {
                    x = workArea.right - cursorPoint.x;
                    velocityX = -velocityX * .05;
                }

                if (anchor.y < workArea.top) {
                    y = workArea.top - cursorPoint.y;
                    velocityY = -velocityY * .05;
                }
                else if (anchor.y > workArea.bottom) {
                    y = workArea.bottom - cursorPoint.y;
                    velocityY = -velocityY * .05;
                }

                currentX = (int)x;
                currentY = (int)y;
            }
        }

        double slowdownMultiplier = GetSlowdownMultiplier();

        velocityX *= slowdownMultiplier;
        velocityY *= slowdownMultiplier;

        if (windowMagnet) {
            int magnetX = currentX;
            int magnetY = currentY;
            int cx = rect.right - rect.left;
            int cy = rect.bottom - rect.top;
            windowMagnet->MagnetMove(hWnd, &magnetX, &magnetY, &cx, &cy);

            if (magnetX != currentX) {
                x = magnetX;
                currentX = magnetX;
                velocityX = 0.0;
            }

            if (magnetY != currentY) {
                y = magnetY;
                currentY = magnetY;
                velocityY = 0.0;
            }
        }

        SetWindowPos(hWnd, nullptr, currentX, currentY, 0, 0,
            SWP_NOSIZE | SWP_NOZORDER | SWP_NOACTIVATE | SWP_NOOWNERZORDER);

        lastX = currentX;
        lastY = currentY;
        lastCx = rect.right - rect.left;
        lastCy = rect.bottom - rect.top;

        frame++;
        return frame < 50;
    }

private:
    static double GetSlowdownMultiplier() {
        int slidingAnimationSlowdown = g_settings.slidingAnimationSlowdown;
        if (slidingAnimationSlowdown < 1) {
            slidingAnimationSlowdown = 1;
        }
        else if (slidingAnimationSlowdown > 99) {
            slidingAnimationSlowdown = 99;
        }
        return (100 - slidingAnimationSlowdown) / 100.0;
    }

    bool SlideNextResizeFrame(HWND hWnd) {
        RECT rect;
        GetWindowRect(hWnd, &rect);
        if (frame != 0) {
            // If the window's position or size changed externally, stop timer.
            if (
                lastX != rect.left ||
                lastY != rect.top ||
                lastCx != rect.right - rect.left ||
                lastCy != rect.bottom - rect.top
            ) {
                return false;
            }
        }

        bool dragLeft = sizingEdge == WMSZ_LEFT || sizingEdge == WMSZ_TOPLEFT || sizingEdge == WMSZ_BOTTOMLEFT;
        bool dragRight = sizingEdge == WMSZ_RIGHT || sizingEdge == WMSZ_TOPRIGHT || sizingEdge == WMSZ_BOTTOMRIGHT;
        bool dragTop = sizingEdge == WMSZ_TOP || sizingEdge == WMSZ_TOPLEFT || sizingEdge == WMSZ_TOPRIGHT;
        bool dragBottom = sizingEdge == WMSZ_BOTTOM || sizingEdge == WMSZ_BOTTOMLEFT || sizingEdge == WMSZ_BOTTOMRIGHT;

        long prevLeft = std::lround(left);
        long prevTop = std::lround(top);
        long prevRight = std::lround(right);
        long prevBottom = std::lround(bottom);

        // The default timer resolution on Windows is 15.6 ms.
        constexpr double ticksPerSec = 1000.0 / 15.6;
        if (dragLeft) {
            left += velLeft / ticksPerSec;
        }
        if (dragTop) {
            top += velTop / ticksPerSec;
        }
        if (dragRight) {
            right += velRight / ticksPerSec;
        }
        if (dragBottom) {
            bottom += velBottom / ticksPerSec;
        }

        RECT targetRect = {
            std::lround(left),
            std::lround(top),
            std::lround(right),
            std::lround(bottom)
        };

        if (targetRect.left == prevLeft && targetRect.top == prevTop &&
            targetRect.right == prevRight && targetRect.bottom == prevBottom) {
            return false;
        }

        double slowdownMultiplier = GetSlowdownMultiplier();
        velLeft *= slowdownMultiplier;
        velTop *= slowdownMultiplier;
        velRight *= slowdownMultiplier;
        velBottom *= slowdownMultiplier;

        long minW = GetSystemMetrics(SM_CXMINTRACK);
        long minH = GetSystemMetrics(SM_CYMINTRACK);
        long maxW = LONG_MAX;
        long maxH = LONG_MAX;
        if (windowMagnet) {
            const auto& mmi = windowMagnet->GetMinMaxInfo();
            minW = mmi.ptMinTrackSize.x;
            minH = mmi.ptMinTrackSize.y;
            maxW = mmi.ptMaxTrackSize.x;
            maxH = mmi.ptMaxTrackSize.y;
        }

        if (dragLeft) {
            long clampedW = std::clamp(targetRect.right - targetRect.left, minW, maxW);
            targetRect.left = targetRect.right - clampedW;
        }
        if (dragRight) {
            long clampedW = std::clamp(targetRect.right - targetRect.left, minW, maxW);
            targetRect.right = targetRect.left + clampedW;
        }
        if (dragTop) {
            long clampedH = std::clamp(targetRect.bottom - targetRect.top, minH, maxH);
            targetRect.top = targetRect.bottom - clampedH;
        }
        if (dragBottom) {
            long clampedH = std::clamp(targetRect.bottom - targetRect.top, minH, maxH);
            targetRect.bottom = targetRect.top + clampedH;
        }

        if (windowMagnet) {
            bool snappedX = false;
            bool snappedY = false;
            windowMagnet->MagnetResize(hWnd, sizingEdge, &targetRect, &snappedX, &snappedY);

            if (snappedX) {
                left = (double)targetRect.left;
                right = (double)targetRect.right;
                velLeft = 0.0;
                velRight = 0.0;
            }
            if (snappedY) {
                top = (double)targetRect.top;
                bottom = (double)targetRect.bottom;
                velTop = 0.0;
                velBottom = 0.0;
            }
        }

        SetWindowPos(hWnd, nullptr,
            targetRect.left,
            targetRect.top,
            targetRect.right - targetRect.left,
            targetRect.bottom - targetRect.top,
            SWP_NOZORDER | SWP_NOACTIVATE | SWP_NOOWNERZORDER);

        RECT actualRect;
        if (!GetWindowRect(hWnd, &actualRect)) {
            return false;
        }

        if (dragLeft && actualRect.left != targetRect.left) {
            left = (double)actualRect.left;
            velLeft = 0.0;
        }
        if (dragTop && actualRect.top != targetRect.top) {
            top = (double)actualRect.top;
            velTop = 0.0;
        }
        if (dragRight && actualRect.right != targetRect.right) {
            right = (double)actualRect.right;
            velRight = 0.0;
        }
        if (dragBottom && actualRect.bottom != targetRect.bottom) {
            bottom = (double)actualRect.bottom;
            velBottom = 0.0;
        }

        lastX = actualRect.left;
        lastY = actualRect.top;
        lastCx = actualRect.right - actualRect.left;
        lastCy = actualRect.bottom - actualRect.top;

        frame++;
        return frame < 50 &&
            (velLeft != 0.0 || velTop != 0.0 || velRight != 0.0 || velBottom != 0.0);
    }

    UINT_PTR timerId;
    int frame = 0;
    bool isSizing = false;
    WPARAM sizingEdge = 0;
    POINT cursorPoint{};
    RECT workArea{};
    double x = 0.0, y = 0.0;
    double velocityX = 0.0, velocityY = 0.0;
    double left = 0.0, top = 0.0, right = 0.0, bottom = 0.0;
    double velLeft = 0.0, velTop = 0.0, velRight = 0.0, velBottom = 0.0;
    int lastX = 0, lastY = 0, lastCx = 0, lastCy = 0;
    std::optional<WindowMagnet> windowMagnet;
};

std::atomic<bool> g_uninitializing;
std::atomic<int> g_hookRefCount;
thread_local std::unordered_map<HWND, WindowMoving> g_winMoving;
thread_local std::unordered_map<HWND, WindowMove> g_winMove;
thread_local std::unordered_map<HWND, WPARAM> g_winSizingEdge;
thread_local std::unordered_map<HWND, WindowSlideTimer> g_winSlideTimers;

UINT g_unsubclassRegisteredMessage = RegisterWindowMessage(
    L"Windhawk_Unsubclass_slick-window-arrangement");
std::mutex g_subclassedWindowsMutex;
std::unordered_set<HWND> g_subclassedWindows;

thread_local HHOOK g_callWndProcHook;
std::mutex g_allCallWndProcHooksMutex;
std::unordered_set<HHOOK> g_allCallWndProcHooks;

LRESULT CALLBACK SubclassWndProc(HWND hWnd, UINT uMsg, WPARAM wParam, LPARAM lParam, UINT_PTR uIdSubclass, DWORD_PTR dwRefData);

auto hookRefCountScope() {
    g_hookRefCount++;
    return std::unique_ptr<decltype(g_hookRefCount), void(*)(decltype(g_hookRefCount)*)>{
        &g_hookRefCount, [](auto hookRefCount) {
            (*hookRefCount)--;
        }};
}

void UnsubclassWindow(HWND hWnd)
{
    RemoveWindowSubclass(hWnd, SubclassWndProc, 0);

    std::lock_guard<std::mutex> guard(g_subclassedWindowsMutex);

    auto it = g_subclassedWindows.find(hWnd);
    if (it != g_subclassedWindows.end()) {
        g_subclassedWindows.erase(it);
    }
}

bool KillWindowSlideTimer(HWND hWnd)
{
    auto it = g_winSlideTimers.find(hWnd);
    if (it == g_winSlideTimers.end()) {
        return false;
    }

    g_winSlideTimers.erase(it);
    return true;
}

void CALLBACK WindowSlideTimerProc(HWND hWnd, UINT uMsg, UINT_PTR idTimer, DWORD dwTime)
{
    auto it = g_winSlideTimers.begin();
    for (; it != g_winSlideTimers.end(); ++it) {
        auto& timer = it->second;
        if (timer.GetTimerId() == idTimer) {
            break;
        }
    }

    if (it == g_winSlideTimers.end()) {
        return;
    }

    HWND hTargetWnd = it->first;
    auto& timer = it->second;

    if (!timer.SlideNextFrame(hTargetWnd)) {
        g_winSlideTimers.erase(it);
        UnsubclassWindow(hTargetWnd);
    }
}

void OnEnterSizeMove(HWND hWnd)
{
    KillWindowSlideTimer(hWnd);
    g_winSizingEdge.erase(hWnd);

    if (g_settings.snapWindowsWhenDragging) {
        g_winMoving.try_emplace(hWnd, hWnd);
    }

    if (g_settings.slidingAnimation || g_settings.slidingAnimationWhenResizing) {
        g_winMove.try_emplace(hWnd);
    }
}

void OnSizing(HWND hWnd, WPARAM sizingEdge, RECT* rect)
{
    g_winSizingEdge[hWnd] = sizingEdge;

    bool snappedX = false;
    bool snappedY = false;

    if (g_settings.snapWindowsWhenResizing) {
        auto [winMovingIt, _] = g_winMoving.try_emplace(hWnd, hWnd);
        winMovingIt->second.MagnetResize(hWnd, sizingEdge, rect, &snappedX, &snappedY);
    }

    auto winMoveIt = g_winMove.find(hWnd);
    if (winMoveIt != g_winMove.end()) {
        winMoveIt->second.SetResizeSnapState(snappedX, snappedY);
    }
}

void OnExitSizeMove(HWND hWnd)
{
    bool unsubclass = true;
    g_winSizingEdge.erase(hWnd);

    auto winMovingIt = g_winMoving.find(hWnd);
    auto winMoveIt = g_winMove.find(hWnd);

    if (winMoveIt != g_winMove.end()) {
        auto& windowMove = winMoveIt->second;

        int x, y;
        double velocityX, velocityY;
        WPARAM sizingEdge;
        RECT resizeRect;
        double velLeft, velTop, velRight, velBottom;

        if (g_settings.slidingAnimation && windowMove.CompleteMove(&x, &y, &velocityX, &velocityY)) {
            DWORD messagePos = GetMessagePos();

            g_winSlideTimers.try_emplace(hWnd,
                WindowSlideTimerProc,
                GET_X_LPARAM(messagePos) - x,
                GET_Y_LPARAM(messagePos) - y,
                x,
                y,
                velocityX,
                velocityY,
                !g_settings.snapWindowsWhenSliding
                    ? std::nullopt
                    : std::optional(winMovingIt != g_winMoving.end()
                        ? std::move(winMovingIt->second.GetWindowMagnet())
                        : WindowMagnet(hWnd)));

            unsubclass = false;
        }
        else if (g_settings.slidingAnimationWhenResizing &&
            windowMove.CompleteResize(&sizingEdge, &resizeRect, &velLeft, &velTop, &velRight, &velBottom)) {
            g_winSlideTimers.try_emplace(hWnd,
                WindowSlideTimerProc,
                sizingEdge,
                resizeRect,
                velLeft,
                velTop,
                velRight,
                velBottom,
                !g_settings.snapWindowsWhenSliding
                    ? std::nullopt
                    : std::optional(winMovingIt != g_winMoving.end()
                        ? std::move(winMovingIt->second.GetWindowMagnet())
                        : WindowMagnet(hWnd)));

            unsubclass = false;
        }

        g_winMove.erase(winMoveIt);
    }

    if (winMovingIt != g_winMoving.end()) {
        g_winMoving.erase(winMovingIt);
    }

    if (unsubclass) {
        UnsubclassWindow(hWnd);
    }
}

void OnWindowPosChanging(HWND hWnd, WINDOWPOS* windowPos)
{
    if ((windowPos->flags & (SWP_NOSIZE | SWP_NOMOVE)) == (SWP_NOSIZE | SWP_NOMOVE)) {
        return;
    }

    RECT rc;
    if (!GetWindowRect(hWnd, &rc)) {
        return;
    }

    int x = (windowPos->flags & SWP_NOMOVE) ? rc.left : windowPos->x;
    int y = (windowPos->flags & SWP_NOMOVE) ? rc.top : windowPos->y;
    int cx = (windowPos->flags & SWP_NOSIZE) ? (rc.right - rc.left) : windowPos->cx;
    int cy = (windowPos->flags & SWP_NOSIZE) ? (rc.bottom - rc.top) : windowPos->cy;

    bool posChanged = rc.left != x || rc.top != y;
    bool sizeChanged = rc.right - rc.left != cx || rc.bottom - rc.top != cy;

    if (!posChanged && !sizeChanged) {
        return;
    }

    auto it = g_winMoving.find(hWnd);
    if (it == g_winMoving.end()) {
        return;
    }

    auto& windowMoving = it->second;
    if (posChanged && !sizeChanged && g_settings.snapWindowsWhenDragging) {
        windowMoving.PreProcessPos(hWnd, &x, &y, &cx, &cy);

        if (!(windowPos->flags & SWP_NOMOVE)) {
            windowPos->x = x;
            windowPos->y = y;
        }

        if (!(windowPos->flags & SWP_NOSIZE)) {
            windowPos->cx = cx;
            windowPos->cy = cy;
        }
    }
    else {
        windowMoving.ForgetLastPos();
    }
}

void OnWindowPosChanged(HWND hWnd, const WINDOWPOS* windowPos)
{
    auto it = g_winMove.find(hWnd);
    if (it == g_winMove.end()) {
        // SWP_STATECHANGED is set when the state changes, e.g. the window is
        // maximized.
        // 0x00300000 is set when the window is snapped, e.g. with Win+left.
        if ((windowPos->flags & SWP_STATECHANGED) || (windowPos->flags & 0x00300000)) {
            if (KillWindowSlideTimer(hWnd)) {
                UnsubclassWindow(hWnd);
            }
        }

        return;
    }

    auto& windowMove = it->second;

    auto sizingEdgeIt = g_winSizingEdge.find(hWnd);
    if (sizingEdgeIt != g_winSizingEdge.end()) {
        if ((windowPos->flags & SWP_NOMOVE) && (windowPos->flags & SWP_NOSIZE)) {
            return;
        }

        int x = windowPos->x;
        int y = windowPos->y;
        int cx = windowPos->cx;
        int cy = windowPos->cy;
        if ((windowPos->flags & SWP_NOMOVE) || (windowPos->flags & SWP_NOSIZE)) {
            RECT rc;
            if (!GetWindowRect(hWnd, &rc)) {
                windowMove.Reset();
                return;
            }
            if (windowPos->flags & SWP_NOMOVE) {
                x = rc.left;
                y = rc.top;
            }
            if (windowPos->flags & SWP_NOSIZE) {
                cx = rc.right - rc.left;
                cy = rc.bottom - rc.top;
            }
        }

        windowMove.UpdateWithNewResize(hWnd, sizingEdgeIt->second, x, y, cx, cy);
        return;
    }

    if ((windowPos->flags & SWP_NOMOVE) || !(windowPos->flags & SWP_NOSIZE)) {
        // Somethings that's not a move happened, reset.
        windowMove.Reset();
        return;
    }

    windowMove.UpdateWithNewPos(hWnd, windowPos->x, windowPos->y);
}

void OnSysCommand(HWND hWnd, WPARAM command)
{
    switch (command) {
    case SC_SIZE:
    case SC_MOVE:
    case SC_MINIMIZE:
    case SC_MAXIMIZE:
    case SC_CLOSE:
    case SC_MOUSEMENU:
    case SC_KEYMENU:
    case SC_RESTORE:
        {
            if (KillWindowSlideTimer(hWnd)) {
                UnsubclassWindow(hWnd);
            }
        }
        break;
    }
}

void OnNcDestroy(HWND hWnd)
{
    g_winSizingEdge.erase(hWnd);
    KillWindowSlideTimer(hWnd);
    UnsubclassWindow(hWnd);
}

LRESULT CALLBACK SubclassWndProc(HWND hWnd, UINT uMsg, WPARAM wParam, LPARAM lParam, UINT_PTR uIdSubclass, DWORD_PTR dwRefData)
{
    auto hookScope = hookRefCountScope();

    switch (uMsg) {
    case WM_ENTERSIZEMOVE:
        OnEnterSizeMove(hWnd);
        break;

    case WM_SIZING:
        if (lParam) {
            OnSizing(hWnd, wParam, (RECT*)lParam);
        }
        break;

    case WM_EXITSIZEMOVE:
        OnExitSizeMove(hWnd);
        break;

    case WM_WINDOWPOSCHANGING:
        OnWindowPosChanging(hWnd, (WINDOWPOS*)lParam);
        break;

    case WM_WINDOWPOSCHANGED:
        OnWindowPosChanged(hWnd, (const WINDOWPOS*)lParam);
        break;

    case WM_SYSCOMMAND:
        OnSysCommand(hWnd, wParam);
        break;

    case WM_NCDESTROY:
        OnNcDestroy(hWnd);
        break;

    default:
        if (uMsg == g_unsubclassRegisteredMessage) {
            g_winSizingEdge.erase(hWnd);
            KillWindowSlideTimer(hWnd);
            RemoveWindowSubclass(hWnd, SubclassWndProc, 0);
        }
        break;
    }

    return DefSubclassProc(hWnd, uMsg, wParam, lParam);
}

LRESULT CALLBACK CallWndProc(int nCode, WPARAM wParam, LPARAM lParam)
{
    auto hookScope = hookRefCountScope();

    if (nCode != HC_ACTION) {
        return CallNextHookEx(nullptr, nCode, wParam, lParam);
    }

    const CWPSTRUCT* cwp = (const CWPSTRUCT*)lParam;

    if (cwp->message == WM_ENTERSIZEMOVE) {
        WCHAR className[32];
        if (GetClassName(GetAncestor(cwp->hwnd, GA_ROOT), className, ARRAYSIZE(className)) &&
            (wcsicmp(className, L"Shell_TrayWnd") == 0 || wcsicmp(className, L"Shell_SecondaryTrayWnd") == 0)) {
            // Skip the taskbar as it causes wired
            // behavior and doesn't make sense in general.
        }
        else {
            std::lock_guard<std::mutex> guard(g_subclassedWindowsMutex);
            if (!g_uninitializing && SetWindowSubclass(cwp->hwnd, SubclassWndProc, 0, 0)) {
                g_subclassedWindows.insert(cwp->hwnd);
            }
        }
    }

    return CallNextHookEx(nullptr, nCode, wParam, lParam);
}

void SetWindowHookForUiThreadIfNeeded(HWND hWnd)
{
    if (!g_callWndProcHook && IsWindowVisible(GetAncestor(hWnd, GA_ROOT))) {
        std::lock_guard<std::mutex> guard(g_allCallWndProcHooksMutex);
        if (!g_uninitializing) {
            DWORD dwThreadId = GetCurrentThreadId();
            HHOOK callWndProcHook = SetWindowsHookEx(WH_CALLWNDPROC, CallWndProc, nullptr, dwThreadId);
            if (callWndProcHook) {
                Wh_Log(L"SetWindowsHookEx succeeded for thread %u", dwThreadId);
                g_callWndProcHook = callWndProcHook;
                g_allCallWndProcHooks.insert(callWndProcHook);
            }
            else {
                Wh_Log(L"SetWindowsHookEx error for thread %u: %u", dwThreadId, GetLastError());
            }
        }
    }
}

using DispatchMessageA_t = decltype(&DispatchMessageA);
DispatchMessageA_t pOriginalDispatchMessageA;
LRESULT WINAPI DispatchMessageAHook(CONST MSG *lpMsg)
{
    auto hookScope = hookRefCountScope();

    if (lpMsg && lpMsg->hwnd) {
        SetWindowHookForUiThreadIfNeeded(lpMsg->hwnd);
    }

    return pOriginalDispatchMessageA(lpMsg);
}

using DispatchMessageW_t = decltype(&DispatchMessageW);
DispatchMessageW_t pOriginalDispatchMessageW;
LRESULT WINAPI DispatchMessageWHook(CONST MSG *lpMsg)
{
    auto hookScope = hookRefCountScope();

    if (lpMsg && lpMsg->hwnd) {
        SetWindowHookForUiThreadIfNeeded(lpMsg->hwnd);
    }

    return pOriginalDispatchMessageW(lpMsg);
}

using IsDialogMessageA_t = decltype(&IsDialogMessageA);
IsDialogMessageA_t pOriginalIsDialogMessageA;
LRESULT WINAPI IsDialogMessageAHook(HWND hDlg, LPMSG lpMsg)
{
    auto hookScope = hookRefCountScope();

    if (hDlg) {
        SetWindowHookForUiThreadIfNeeded(hDlg);
    }

    return pOriginalIsDialogMessageA(hDlg, lpMsg);
}

using IsDialogMessageW_t = decltype(&IsDialogMessageW);
IsDialogMessageW_t pOriginalIsDialogMessageW;
LRESULT WINAPI IsDialogMessageWHook(HWND hDlg, LPMSG lpMsg)
{
    auto hookScope = hookRefCountScope();

    if (hDlg) {
        SetWindowHookForUiThreadIfNeeded(hDlg);
    }

    return pOriginalIsDialogMessageW(hDlg, lpMsg);
}

BOOL WINAPI DllMain(HINSTANCE hinstDLL, DWORD fdwReason, LPVOID lpReserved)
{
    switch (fdwReason) {
    case DLL_PROCESS_ATTACH:
        break;

    case DLL_THREAD_ATTACH:
        break;

    case DLL_THREAD_DETACH:
        if (g_callWndProcHook) {
            std::lock_guard<std::mutex> guard(g_allCallWndProcHooksMutex);

            auto it = g_allCallWndProcHooks.find(g_callWndProcHook);
            if (it != g_allCallWndProcHooks.end()) {
                UnhookWindowsHookEx(g_callWndProcHook);
                g_allCallWndProcHooks.erase(it);
            }
        }
        break;

    case DLL_PROCESS_DETACH:
        break;
    }

    return TRUE;
}

void LoadSettings()
{
    g_settings.snapWindowsWhenDragging = Wh_GetIntSetting(L"SnapWindowsWhenDragging");
    g_settings.snapWindowsWhenResizing = Wh_GetIntSetting(L"SnapWindowsWhenResizing");
    g_settings.snapWindowsToAlignedEdges = Wh_GetIntSetting(L"SnapWindowsToAlignedEdges");
    g_settings.snapWindowsDistance = Wh_GetIntSetting(L"SnapWindowsDistance");
    g_settings.keysToDisableSnappingCtrl = Wh_GetIntSetting(L"KeysToDisableSnapping.Ctrl");
    g_settings.keysToDisableSnappingAlt = Wh_GetIntSetting(L"KeysToDisableSnapping.Alt");
    g_settings.keysToDisableSnappingShift = Wh_GetIntSetting(L"KeysToDisableSnapping.Shift");
    g_settings.slidingAnimation = Wh_GetIntSetting(L"SlidingAnimation");
    g_settings.slidingAnimationWhenResizing = Wh_GetIntSetting(L"SlidingAnimationWhenResizing");
    g_settings.snapWindowsWhenSliding = Wh_GetIntSetting(L"SnapWindowsWhenSliding");
    g_settings.slidingAnimationSlowdown = Wh_GetIntSetting(L"SlidingAnimationSlowdown");
}

BOOL Wh_ModInit()
{
    Wh_Log(L"Init");

    LoadSettings();

    HMODULE hUser32 = LoadLibrary(L"user32.dll");
    if (hUser32) {
        pGetThreadDpiAwarenessContext = (GetThreadDpiAwarenessContext_t)GetProcAddress(hUser32, "GetThreadDpiAwarenessContext");
        pSetThreadDpiAwarenessContext = (SetThreadDpiAwarenessContext_t)GetProcAddress(hUser32, "SetThreadDpiAwarenessContext");
        pGetAwarenessFromDpiAwarenessContext = (GetAwarenessFromDpiAwarenessContext_t)GetProcAddress(hUser32, "GetAwarenessFromDpiAwarenessContext");
        pGetDpiForSystem = (GetDpiForSystem_t)GetProcAddress(hUser32, "GetDpiForSystem");
        pGetDpiForWindow = (GetDpiForWindow_t)GetProcAddress(hUser32, "GetDpiForWindow");
        pIsWindowArranged = (IsWindowArranged_t)GetProcAddress(hUser32, "IsWindowArranged");
    }

    HMODULE hShcore = LoadLibrary(L"shcore.dll");
    if (hShcore) {
        pGetDpiForMonitor = (GetDpiForMonitor_t)GetProcAddress(hShcore, "GetDpiForMonitor");
    }

    // DispatchMessageA, DispatchMessageW could hopefully be enough to detect a message loop, but
    // DispatchMessageWorker, which implements DispatchMessageA, DispatchMessageW, is sometimes
    // called directly by functions such as DialogBoxParam.
    Wh_SetFunctionHook((void*)DispatchMessageA, (void*)DispatchMessageAHook, (void**)&pOriginalDispatchMessageA);
    Wh_SetFunctionHook((void*)DispatchMessageW, (void*)DispatchMessageWHook, (void**)&pOriginalDispatchMessageW);
    Wh_SetFunctionHook((void*)IsDialogMessageA, (void*)IsDialogMessageAHook, (void**)&pOriginalIsDialogMessageA);
    Wh_SetFunctionHook((void*)IsDialogMessageW, (void*)IsDialogMessageWHook, (void**)&pOriginalIsDialogMessageW);

    return TRUE;
}

void Wh_ModUninit()
{
    Wh_Log(L"Uninit");

    g_uninitializing = true;

    std::unordered_set<HWND> subclassedWindows;
    {
        std::lock_guard<std::mutex> guard(g_subclassedWindowsMutex);
        subclassedWindows = std::move(g_subclassedWindows);
        g_subclassedWindows.clear();
    }

    for (HWND hWnd : subclassedWindows) {
        SendMessage(hWnd, g_unsubclassRegisteredMessage, 0, 0);
    }

    {
        std::lock_guard<std::mutex> guard(g_allCallWndProcHooksMutex);

        for (HHOOK hook : g_allCallWndProcHooks) {
            UnhookWindowsHookEx(hook);
        }

        g_allCallWndProcHooks.clear();
    }

    while (g_hookRefCount > 0) {
        Sleep(200);
    }
}

void Wh_ModSettingsChanged()
{
    Wh_Log(L"SettingsChanged");

    LoadSettings();
}
