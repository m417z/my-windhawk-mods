// ==WindhawkMod==
// @id              virtual-desktop-taskbar-order
// @name            Virtual Desktop Preserve Taskbar Order
// @description     The order on the taskbar isn't preserved between virtual desktop switches, this mod fixes it
// @version         1.1
// @author          m417z
// @github          https://github.com/m417z
// @twitter         https://twitter.com/m417z
// @homepage        https://m417z.com/
// @include         explorer.exe
// @architecture    x86-64
// @compilerOptions -lcomctl32 -lversion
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
# Virtual Desktop Preserve Taskbar Order

The order on the taskbar isn't preserved between virtual desktop switches, this
mod fixes it.

Only Windows 10 64-bit and Windows 11 are supported. For older Windows versions
check out [7+ Taskbar Tweaker](https://tweaker.ramensoftware.com/).

![Demonstration](https://i.imgur.com/ie8Q9cl.gif)
*/
// ==/WindhawkModReadme==

// ==WindhawkModSettings==
/*
- oldTaskbarOnWin11: false
  $name: Customize the old taskbar on Windows 11
  $description: >-
    Enable this option to customize the old taskbar on Windows 11 (if using
    ExplorerPatcher or a similar tool).
*/
// ==/WindhawkModSettings==

#include <windhawk_utils.h>

#include <algorithm>
#include <atomic>
#include <climits>
#include <iterator>
#include <map>
#include <utility>
#include <vector>

#include <commctrl.h>
#include <psapi.h>

struct {
    bool oldTaskbarOnWin11;
} g_settings;

enum class WinVersion {
    Unsupported,
    Win10,
    Win11,
};

WinVersion g_winVersion;

std::atomic<bool> g_initialized;
std::atomic<bool> g_explorerPatcherInitialized;

DWORD g_taskbarThreadId;

void* CTaskBtnGroup_ITaskBtnGroup_vftable;

using CTaskBtnGroup_GetGroup_t = void*(WINAPI*)(void* pThis);
CTaskBtnGroup_GetGroup_t CTaskBtnGroup_GetGroup;

// DPA hooks are process-wide. Query only live objects during a taskbar create,
// move or matching destruction. One unfamiliar member invalidates the list.
void* ButtonTask(void* p) {
    void* vtable = nullptr;
    if (!p || !CTaskBtnGroup_GetGroup || !CTaskBtnGroup_ITaskBtnGroup_vftable ||
        !ReadProcessMemory(GetCurrentProcess(), p, &vtable, sizeof(vtable),
                           nullptr) ||
        vtable != CTaskBtnGroup_ITaskBtnGroup_vftable) {
        return nullptr;
    }
    return CTaskBtnGroup_GetGroup(p);
}

template <typename T>
struct ScopedValue {
    T& slot;
    T previous;
    ScopedValue(T& slot, T value)
        : slot(slot), previous(std::exchange(slot, value)) {}
    ~ScopedValue() { slot = previous; }
};

struct DesktopSwitch {
    void* oldDesktop;
    void* newDesktop;
    bool operator==(const DesktopSwitch&) const = default;
};

// Only the call stack unwinds. A nested transition supersedes its caller even
// for buttons created by the caller after the nested notification returns.
thread_local DesktopSwitch* g_desktopSwitch;
thread_local unsigned g_switchDepth;
DesktopSwitch g_recent[8];
bool g_canSnapshot;
void* g_currentDesktop;

using Order = std::vector<void*>;

// Comparison tokens only. Prefer an exact cache match at destruction; a hot
// load may first see the list just before Explorer removes a button.
struct ButtonList {
    Order buttons;
    Order groups;

    bool Read(HDPA hdpa) {
        int count = DPA_GetPtrCount(hdpa);
        buttons.reserve(static_cast<size_t>(count) + 1);
        groups.reserve(static_cast<size_t>(count) + 1);
        for (int i = 0; i < count; i++) {
            void* button = DPA_GetPtr(hdpa, i);
            void* group = ButtonTask(button);
            if (!group) {
                return false;
            }
            buttons.push_back(button);
            groups.push_back(group);
        }
        return true;
    }

    bool Matches(HDPA hdpa) const {
        if (DPA_GetPtrCount(hdpa) != static_cast<int>(buttons.size())) {
            return false;
        }
        for (int i = 0; i < DPA_GetPtrCount(hdpa); i++) {
            if (DPA_GetPtr(hdpa, i) != buttons[i]) {
                return false;
            }
        }
        return true;
    }
};

struct Arrangement {
    Order groups;
    Order missing;
    bool manual = false;

    bool Contains(void* group) const {
        return std::ranges::find(groups, group) != groups.end();
    }

    // Insert before the first live successor, never move existing buttons.
    int Index(const Order& live, void* taskGroup) const {
        auto position = std::ranges::find(groups, taskGroup);
        if (position != groups.end()) {
            for (size_t i = 0; i < live.size(); i++) {
                if (std::find(position + 1, groups.end(), live[i]) != groups.end()) {
                    return static_cast<int>(i);
                }
            }
        }
        return INT_MAX;
    }
};

struct Taskbar {
    std::map<void*, Arrangement> layouts;
    ButtonList live;

    // Shared by all callbacks and late arrivals for one transition.
    bool changed = false;
    bool checkSource = false;
    bool mismatch = false;
    bool weakMismatch = false;
    Order arrivals;

    void* ExclusiveOwner(void* group) const {
        void* owner = nullptr;
        for (const auto& [desktop, layout] : layouts) {
            if (layout.Contains(group)) {
                if (owner) {
                    return nullptr;
                }
                owner = desktop;
            }
        }
        return owner;
    }

    // Shared and new groups don't vote. Contrary exclusive groups veto.
    void* Owner(const Order& groups, void* except = nullptr) const {
        void* owner = nullptr;
        for (void* group : groups) {
            if (group == except) {
                continue;
            }
            if (void* exclusive = ExclusiveOwner(group)) {
                if (owner && owner != exclusive) {
                    return nullptr;
                }
                owner = exclusive;
            }
        }
        return owner;
    }

    void BeforeChange(HDPA hdpa, const Order& shown) {
        if (std::exchange(changed, true)) {
            return;
        }
        void* from = g_recent[0].oldDesktop;
        if (!g_canSnapshot || (g_desktopSwitch && *g_desktopSwitch != g_recent[0]) ||
            shown.empty()) {
            Wh_Log(L"snapshot skip unverified dpa=%p old=%p", hdpa, from);
            return;
        }

        // On a first visit, shared buttons can look exclusive to the only
        // known desktop. Don't call that a mismatch, but don't give a passive
        // copy of a protected layout a second identity either.
        auto it = layouts.find(from);
        void* owner = Owner(shown);
        if (owner && owner != from) {
            const auto& other = layouts.at(owner);
            mismatch = it != layouts.end();
            if (mismatch || checkSource ||
                (other.manual && std::ranges::all_of(shown, [&](void* group) {
                    return other.Contains(group);
                }))) {
                Wh_Log(L"snapshot skip ambiguous dpa=%p old=%p owner=%p mismatch=%d",
                       hdpa, from, owner, mismatch);
                return;
            }
        }

        Arrangement next{shown};
        if (it != layouts.end()) {
            const Arrangement& saved = it->second;
            next.manual = saved.manual;
            auto cursor = saved.groups.begin();
            bool overlap = false;
            bool divergent = false;
            for (void* group : shown) {
                auto pos = std::ranges::find(saved.groups, group);
                if (pos != saved.groups.end()) {
                    overlap = true;
                    divergent |= pos < cursor;
                    cursor = pos + 1;
                }
            }
            auto newlyAbsent = [&](void* group) {
                return std::ranges::find(shown, group) == shown.end() &&
                       std::ranges::find(saved.missing, group) == saved.missing.end();
            };
            // After an empty or mismatched transition, a shared survivor
            // doesn't establish that the rest of this desktop ever returned.
            bool suspect = checkSource && std::ranges::any_of(saved.groups, newlyAbsent);
            if (saved.manual && (!overlap || divergent || suspect)) {
                mismatch = !overlap || suspect;
                // A closure can explain partial overlap. Allow arrival recovery
                // now without casting doubt on the next departure.
                weakMismatch = overlap && suspect;
                Wh_Log(L"snapshot protect manual dpa=%p old=%p overlap=%d divergent=%d suspect=%d",
                       hdpa, from, overlap, divergent, suspect);
                return;
            }

            // One coherent absence may just be an early removal. Keep its
            // slot for one return, not an ever-growing union of closed tasks.
            if (overlap && !divergent) {
                for (void* group : saved.groups) {
                    if (newlyAbsent(group)) {
                        int i = saved.Index(next.groups, group);
                        next.groups.insert(i == INT_MAX ? next.groups.end()
                                                        : next.groups.begin() + i,
                                           group);
                        next.missing.push_back(group);
                    }
                }
            }
        }
        Wh_Log(L"snapshot %s dpa=%p old=%p visible=%u retained=%u",
               next.manual ? L"manual" : L"passive", hdpa, from,
               (unsigned)shown.size(), (unsigned)next.missing.size());
        layouts[from] = std::move(next);
    }

    int AppendIndex(HDPA hdpa, const Order& shown, void* group) const {
        auto it = layouts.find(g_currentDesktop);
        if (it == layouts.end() || !it->second.Contains(group)) {
            // Never borrow order on a first visit just because several shared
            // buttons were known on a different desktop. For a stale target,
            // require a distinct, exclusive arrival, not a surviving button.
            if (it == layouts.end() && !mismatch) {
                return INT_MAX;
            }
            void* owner = ExclusiveOwner(group);
            if (!owner || Owner(arrivals, group) != owner) {
                return INT_MAX;
            }
            it = layouts.find(owner);
        }
        Wh_Log(L"order %s dpa=%p tracked=%p using=%p group=%p",
               it->second.manual ? L"manual" : L"passive", hdpa,
               g_currentDesktop, it->first, group);
        return it->second.Index(shown, group);
    }
};

// Only touched on the taskbar thread. HDPAs and desktops are opaque keys.
std::map<HDPA, Taskbar> g_taskbars;

template <typename Function>
HRESULT HandleDesktopSwitch(PCWSTR kind,
                            void* oldDesktop,
                            void* newDesktop,
                            Function original) {
    if (GetCurrentThreadId() != g_taskbarThreadId) {
        return original();
    }

    DesktopSwitch change{oldDesktop, newDesktop};
    ScopedValue active(g_desktopSwitch, &change);
    ScopedValue depth(g_switchDepth, g_switchDepth + 1);
    bool aligned = !g_currentDesktop || oldDesktop == g_currentDesktop;
    bool repeated = !aligned &&
                    (newDesktop == g_currentDesktop ||
                     std::ranges::find(g_recent, change) != std::end(g_recent));
    try {
        // A previous mismatch can leave us tracking the wrong desktop. Only
        // override history for two distinct exclusive arrivals on that same
        // taskbar, with no contrary arrival on any taskbar. Same-target
        // wrappers always share their existing transition.
        bool recovered = false;
        if (repeated && newDesktop && newDesktop != g_currentDesktop) {
            bool corroborated = false;
            bool contrary = false;
            for (const auto& [hdpa, bar] : g_taskbars) {
                void* first = nullptr;
                for (void* group : bar.arrivals) {
                    if (void* owner = bar.ExclusiveOwner(group)) {
                        if (owner != oldDesktop) {
                            contrary = true;
                        } else if (bar.mismatch && first && group != first) {
                            corroborated = true;
                        }
                        first = group;
                    }
                }
            }
            recovered = corroborated && !contrary;
        }
        Wh_Log(L"switch %s depth=%u old=%p new=%p tracked=%p %s", kind,
               g_switchDepth, oldDesktop, newDesktop, g_currentDesktop,
               recovered ? L"resync" : repeated ? L"duplicate" :
               aligned ? L"forward" : L"mismatch");

        if (oldDesktop && newDesktop && oldDesktop != newDesktop &&
            (!repeated || recovered)) {
            for (auto& [hdpa, bar] : g_taskbars) {
                if (!g_currentDesktop) {
                    // Bind drags made before the first notification before
                    // calling Explorer, which may immediately switch again.
                    auto pending = bar.layouts.extract(nullptr);
                    if (pending) {
                        pending.key() = oldDesktop;
                        bar.layouts.insert(std::move(pending));
                    }
                }
                bar.checkSource = !bar.changed || (bar.mismatch && !bar.weakMismatch);
                bar.changed = false;
                bar.mismatch = false;
                bar.weakMismatch = false;
                bar.arrivals.clear();
            }
            std::move_backward(std::begin(g_recent), std::end(g_recent) - 1,
                               std::end(g_recent));
            g_recent[0] = change;
            g_currentDesktop = newDesktop;
            // Recover the destination without trusting a departure snapshot.
            g_canSnapshot = aligned;
        }
    } catch (...) {
        g_canSnapshot = false;
        Wh_Log(L"switch tracking failed");
    }
    return original();
}

using CTaskBand_CurrentVirtualDesktopChanged_t =
    HRESULT(WINAPI*)(void* pThis,
                     void* oldDesktop,   // IVirtualDesktop*
                     void* newDesktop);  // IVirtualDesktop*
CTaskBand_CurrentVirtualDesktopChanged_t
    CTaskBand_CurrentVirtualDesktopChanged_Original;
HRESULT WINAPI CTaskBand_CurrentVirtualDesktopChanged_Hook(void* pThis,
                                                           void* oldDesktop,
                                                           void* newDesktop) {
    return HandleDesktopSwitch(L"standard", oldDesktop, newDesktop, [&] {
        return CTaskBand_CurrentVirtualDesktopChanged_Original(
            pThis, oldDesktop, newDesktop);
    });
}

using CTaskBand_CurrentVirtualDesktopChangedPre24H2_t =
    HRESULT(WINAPI*)(void* pThis,
                     void* objectArray,  // IObjectArray*
                     void* oldDesktop,   // IVirtualDesktop*
                     void* newDesktop);  // IVirtualDesktop*
CTaskBand_CurrentVirtualDesktopChangedPre24H2_t
    CTaskBand_CurrentVirtualDesktopChangedPre24H2_Original;
HRESULT WINAPI
CTaskBand_CurrentVirtualDesktopChangedPre24H2_Hook(void* pThis,
                                                   void* objectArray,
                                                   void* oldDesktop,
                                                   void* newDesktop) {
    return HandleDesktopSwitch(L"pre24H2", oldDesktop, newDesktop, [&] {
        return CTaskBand_CurrentVirtualDesktopChangedPre24H2_Original(
            pThis, objectArray, oldDesktop, newDesktop);
    });
}

CTaskBand_CurrentVirtualDesktopChanged_t
    CTaskBand_CurrentVirtualDesktopChangedAnimated_Original;
HRESULT WINAPI
CTaskBand_CurrentVirtualDesktopChangedAnimated_Hook(void* pThis,
                                                    void* oldDesktop,
                                                    void* newDesktop) {
    return HandleDesktopSwitch(L"animated", oldDesktop, newDesktop, [&] {
        return CTaskBand_CurrentVirtualDesktopChangedAnimated_Original(
            pThis, oldDesktop, newDesktop);
    });
}

thread_local void* g_createTBGroup_taskGroup;

using CTaskListWnd__CreateTBGroup_t =
    void*(WINAPI*)(void* pThis,
                   void* taskGroup,  // ITaskGroup*
                   int index);
CTaskListWnd__CreateTBGroup_t CTaskListWnd__CreateTBGroup_Original;
void* WINAPI CTaskListWnd__CreateTBGroup_Hook(void* pThis,
                                              void* taskGroup,
                                              int index) {
    ScopedValue creating(g_createTBGroup_taskGroup, taskGroup);
    return CTaskListWnd__CreateTBGroup_Original(pThis, taskGroup, index);
}

thread_local void* g_taskDestroyedFinal_buttonGroup;

using CTaskListWnd__TaskDestroyedFinal_t =
    void(WINAPI*)(void* pThis,
                  void* buttonGroup,  // ITaskBtnGroup*
                  int param);
CTaskListWnd__TaskDestroyedFinal_t CTaskListWnd__TaskDestroyedFinal_Original;
void WINAPI CTaskListWnd__TaskDestroyedFinal_Hook(void* pThis,
                                                  void* buttonGroup,
                                                  int param) {
    ScopedValue destroying(g_taskDestroyedFinal_buttonGroup, buttonGroup);
    CTaskListWnd__TaskDestroyedFinal_Original(pThis, buttonGroup, param);
}

// Set while the taskbar moves a button group to another position.
thread_local bool g_movingButtonGroup;

using CTaskListWnd_TryMoveGroup_t =
    bool(WINAPI*)(void* pThis,
                  void* taskGroup,  // ITaskGroup*
                  DWORD index);
CTaskListWnd_TryMoveGroup_t CTaskListWnd_TryMoveGroup_Original;
bool WINAPI CTaskListWnd_TryMoveGroup_Hook(void* pThis,
                                           void* taskGroup,
                                           DWORD index) {
    ScopedValue moving(g_movingButtonGroup, true);
    return CTaskListWnd_TryMoveGroup_Original(pThis, taskGroup, index);
}

using CTaskListWnd__MoveTaskBtnGroup_t = HRESULT(WINAPI*)(void* pThis,
                                                         int indexFrom,
                                                         int indexTo);
CTaskListWnd__MoveTaskBtnGroup_t CTaskListWnd__MoveTaskBtnGroup_Original;
HRESULT WINAPI CTaskListWnd__MoveTaskBtnGroup_Hook(void* pThis,
                                                   int indexFrom,
                                                   int indexTo) {
    ScopedValue moving(g_movingButtonGroup, true);
    return CTaskListWnd__MoveTaskBtnGroup_Original(pThis, indexFrom, indexTo);
}

using DPA_InsertPtr_t = decltype(&DPA_InsertPtr);
DPA_InsertPtr_t DPA_InsertPtr_Original;
int WINAPI DPA_InsertPtr_Hook(HDPA hdpa, int i, void* p) {
    if ((!g_createTBGroup_taskGroup && !g_movingButtonGroup) || !hdpa ||
        GetCurrentThreadId() != g_taskbarThreadId) {
        return DPA_InsertPtr_Original(hdpa, i, p);
    }

    int requested = i;
    void* group = nullptr;
    Taskbar* bar = nullptr;
    ButtonList list;
    try {
        group = ButtonTask(p);
        if (group && (g_movingButtonGroup || group == g_createTBGroup_taskGroup)) {
            if (list.Read(hdpa)) {
                bar = &g_taskbars[hdpa];
                if (!g_movingButtonGroup) {
                    // A nested move must not consume the enclosing creation.
                    g_createTBGroup_taskGroup = nullptr;
                    if (list.buttons != bar->live.buttons ||
                        list.groups != bar->live.groups) {
                        // An unobserved rebuild invalidates arrival evidence.
                        bar->arrivals.clear();
                    }
                    bar->BeforeChange(hdpa, list.groups);
                    if (i == INT_MAX) {
                        i = bar->AppendIndex(hdpa, list.groups, group);
                    }
                }
            } else {
                Wh_Log(L"insert native: unknown list member dpa=%p", hdpa);
            }
        }
    } catch (...) {
        Wh_Log(L"insert tracking failed dpa=%p", hdpa);
        bar = nullptr;
        i = requested;
    }

    int ret = DPA_InsertPtr_Original(hdpa, i, p);
    if (!bar) {
        return ret;
    }
    Wh_Log(L"%s %s dpa=%p group=%p tracked=%p requested=%d chosen=%d result=%d",
           g_movingButtonGroup ? L"move" : L"insert",
           g_desktopSwitch ? L"switch" : L"outside-switch", hdpa, group,
           g_currentDesktop, requested, i, ret);
    if (ret < 0 || static_cast<size_t>(ret) > list.groups.size()) {
        return ret;
    }
    try {
        list.buttons.insert(list.buttons.begin() + ret, p);
        list.groups.insert(list.groups.begin() + ret, group);
        if (!list.Matches(hdpa)) {
            Wh_Log(L"skip reentrant list change dpa=%p", hdpa);
            return ret;
        }
        bar->live = std::move(list);
        if (!g_movingButtonGroup) {
            if (g_currentDesktop) {
                bar->arrivals.push_back(group);
            }
        } else if (!g_desktopSwitch) {
            void* desktop = g_currentDesktop;
            // A flashing or moved window alone can't redirect a user's drag.
            if (bar->mismatch) {
                if (void* owner = bar->Owner(bar->live.groups)) {
                    desktop = owner;
                }
            }
            bar->changed = true;
            bar->layouts[desktop] = Arrangement{bar->live.groups, {}, true};
            Wh_Log(L"move manual dpa=%p tracked=%p saved=%p count=%u", hdpa,
                   g_currentDesktop, desktop, (unsigned)bar->live.groups.size());
        }
    } catch (...) {
        Wh_Log(L"insert result tracking failed dpa=%p", hdpa);
    }
    return ret;
}

using DPA_DeletePtr_t = decltype(&DPA_DeletePtr);
DPA_DeletePtr_t DPA_DeletePtr_Original;
void* WINAPI DPA_DeletePtr_Hook(HDPA hdpa, int i) {
    if ((!g_taskDestroyedFinal_buttonGroup &&
         !(g_desktopSwitch && g_movingButtonGroup)) ||
        !hdpa || GetCurrentThreadId() != g_taskbarThreadId || i < 0 ||
        i >= DPA_GetPtrCount(hdpa)) {
        return DPA_DeletePtr_Original(hdpa, i);
    }

    void* button = DPA_GetPtr(hdpa, i);
    bool destroying = button && button == g_taskDestroyedFinal_buttonGroup;
    if (!destroying && !g_movingButtonGroup) {
        return DPA_DeletePtr_Original(hdpa, i);
    }
    Taskbar* known = nullptr;
    try {
        auto it = g_taskbars.find(hdpa);
        if (it != g_taskbars.end() && it->second.live.Matches(hdpa)) {
            known = &it->second;
        } else {
            if (it != g_taskbars.end()) {
                it->second.arrivals.clear();
            }
            ButtonList list;
            if (destroying && list.Read(hdpa)) {
                known = &g_taskbars[hdpa];
                known->live = std::move(list);
                Wh_Log(L"snapshot read live list before destruction dpa=%p", hdpa);
            } else if (it != g_taskbars.end()) {
                it->second.changed = true;
            }
        }
    } catch (...) {
        known = nullptr;
    }
    if (!known) {
        Wh_Log(L"snapshot skip unrecognized buttons dpa=%p", hdpa);
        return DPA_DeletePtr_Original(hdpa, i);
    }
    Taskbar& bar = *known;
    try {
        bar.BeforeChange(hdpa, bar.live.groups);
    } catch (...) {
        Wh_Log(L"delete tracking failed dpa=%p", hdpa);
    }
    void* ret = DPA_DeletePtr_Original(hdpa, i);
    if (ret == button && static_cast<size_t>(i) < bar.live.buttons.size() &&
        bar.live.buttons[i] == button) {
        if (destroying) {
            std::erase(bar.arrivals, bar.live.groups[i]);
        }
        bar.live.buttons.erase(bar.live.buttons.begin() + i);
        bar.live.groups.erase(bar.live.groups.begin() + i);
    }
    return ret;
}

HWND FindCurrentProcessTaskbarWnd() {
    HWND hTaskbarWnd = nullptr;

    EnumWindows(
        [](HWND hWnd, LPARAM lParam) -> BOOL {
            DWORD dwProcessId;
            WCHAR className[32];
            if (GetWindowThreadProcessId(hWnd, &dwProcessId) &&
                dwProcessId == GetCurrentProcessId() &&
                GetClassName(hWnd, className, ARRAYSIZE(className)) &&
                _wcsicmp(className, L"Shell_TrayWnd") == 0) {
                *reinterpret_cast<HWND*>(lParam) = hWnd;
                return FALSE;
            }
            return TRUE;
        },
        reinterpret_cast<LPARAM>(&hTaskbarWnd));

    return hTaskbarWnd;
}

void InitializeTaskbarVariables(HWND hTaskbarWnd) {
    Wh_Log(L"Initialized for taskbar %08X", (DWORD)(ULONG_PTR)hTaskbarWnd);
    g_taskbarThreadId = GetWindowThreadProcessId(hTaskbarWnd, nullptr);
}

using CreateWindowExW_t = decltype(&CreateWindowExW);
CreateWindowExW_t CreateWindowExW_Original;
HWND WINAPI CreateWindowExW_Hook(DWORD dwExStyle,
                                 LPCWSTR lpClassName,
                                 LPCWSTR lpWindowName,
                                 DWORD dwStyle,
                                 int X,
                                 int Y,
                                 int nWidth,
                                 int nHeight,
                                 HWND hWndParent,
                                 HMENU hMenu,
                                 HINSTANCE hInstance,
                                 LPVOID lpParam) {
    HWND hWnd = CreateWindowExW_Original(dwExStyle, lpClassName, lpWindowName,
                                         dwStyle, X, Y, nWidth, nHeight,
                                         hWndParent, hMenu, hInstance, lpParam);
    if (!hWnd) {
        return hWnd;
    }

    BOOL bTextualClassName = ((ULONG_PTR)lpClassName & ~(ULONG_PTR)0xffff) != 0;

    if (bTextualClassName && wcsicmp(lpClassName, L"Shell_TrayWnd") == 0) {
        Wh_Log(L"Taskbar window created: %08X", (DWORD)(ULONG_PTR)hWnd);
        InitializeTaskbarVariables(hWnd);
    }

    return hWnd;
}

VS_FIXEDFILEINFO* GetModuleVersionInfo(HMODULE hModule, UINT* puPtrLen) {
    void* pFixedFileInfo = nullptr;
    UINT uPtrLen = 0;

    HRSRC hResource =
        FindResource(hModule, MAKEINTRESOURCE(VS_VERSION_INFO), RT_VERSION);
    if (hResource) {
        HGLOBAL hGlobal = LoadResource(hModule, hResource);
        if (hGlobal) {
            void* pData = LockResource(hGlobal);
            if (pData) {
                if (!VerQueryValue(pData, L"\\", &pFixedFileInfo, &uPtrLen) ||
                    uPtrLen == 0) {
                    pFixedFileInfo = nullptr;
                    uPtrLen = 0;
                }
            }
        }
    }

    if (puPtrLen) {
        *puPtrLen = uPtrLen;
    }

    return (VS_FIXEDFILEINFO*)pFixedFileInfo;
}

WinVersion GetExplorerVersion(bool* hasWin10Taskbar) {
    *hasWin10Taskbar = false;

    VS_FIXEDFILEINFO* fixedFileInfo = GetModuleVersionInfo(nullptr, nullptr);
    if (!fixedFileInfo) {
        return WinVersion::Unsupported;
    }

    WORD major = HIWORD(fixedFileInfo->dwFileVersionMS);
    WORD minor = LOWORD(fixedFileInfo->dwFileVersionMS);
    WORD build = HIWORD(fixedFileInfo->dwFileVersionLS);
    WORD qfe = LOWORD(fixedFileInfo->dwFileVersionLS);

    Wh_Log(L"Version: %u.%u.%u.%u", major, minor, build, qfe);

    switch (major) {
        case 10:
            // explorer.exe includes the Win10 taskbar before this build.
            *hasWin10Taskbar = build < 26100 || (build == 26100 && qfe < 1301);
            if (build < 22000) {
                return WinVersion::Win10;
            } else {
                return WinVersion::Win11;
            }
            break;
    }

    return WinVersion::Unsupported;
}

struct EXPLORER_PATCHER_HOOK {
    PCSTR symbol;
    void** pOriginalFunction;
    void* hookFunction = nullptr;
    bool optional = false;

    template <typename Prototype>
    EXPLORER_PATCHER_HOOK(
        PCSTR symbol,
        Prototype** originalFunction,
        std::type_identity_t<Prototype*> hookFunction = nullptr,
        bool optional = false)
        : symbol(symbol),
          pOriginalFunction(reinterpret_cast<void**>(originalFunction)),
          hookFunction(reinterpret_cast<void*>(hookFunction)),
          optional(optional) {}
};

bool HookExplorerPatcherSymbols(HMODULE explorerPatcherModule) {
    if (g_explorerPatcherInitialized.exchange(true)) {
        return true;
    }

    if (g_winVersion >= WinVersion::Win11) {
        g_winVersion = WinVersion::Win10;
    }

    EXPLORER_PATCHER_HOOK hooks[] = {
        {R"(??_7CTaskBtnGroup@@6BITaskBtnGroup@@@)",
         &CTaskBtnGroup_ITaskBtnGroup_vftable},
        {R"(?GetGroup@CTaskBtnGroup@@UEAAPEAUITaskGroup@@XZ)",
         &CTaskBtnGroup_GetGroup},
        {R"(?_MoveTaskBtnGroup@CTaskListWnd@@IEAAJHH@Z)",
         &CTaskListWnd__MoveTaskBtnGroup_Original,
         CTaskListWnd__MoveTaskBtnGroup_Hook},
        {R"(?_CreateTBGroup@CTaskListWnd@@IEAAPEAUITaskBtnGroup@@PEAUITaskGroup@@H@Z)",
         &CTaskListWnd__CreateTBGroup_Original,
         CTaskListWnd__CreateTBGroup_Hook},
        {R"(?_TaskDestroyedFinal@CTaskListWnd@@IEAAXPEAUITaskBtnGroup@@H@Z)",
         &CTaskListWnd__TaskDestroyedFinal_Original,
         CTaskListWnd__TaskDestroyedFinal_Hook},
        {R"(?CurrentVirtualDesktopChanged@CTaskBand@@UEAAJPEAUIVirtualDesktop@@0@Z)",
         &CTaskBand_CurrentVirtualDesktopChanged_Original,
         CTaskBand_CurrentVirtualDesktopChanged_Hook},
        {// Windows 11 before version 24H2.
         R"(?CurrentVirtualDesktopChanged@CTaskBand@@UEAAJPEAUIObjectArray@@PEAUIVirtualDesktop@@1@Z)",
         &CTaskBand_CurrentVirtualDesktopChangedPre24H2_Original,
         CTaskBand_CurrentVirtualDesktopChangedPre24H2_Hook, true},
        {R"(?CurrentVirtualDesktopChangedAnimated@CTaskBand@@UEAAJPEAUIVirtualDesktop@@0@Z)",
         &CTaskBand_CurrentVirtualDesktopChangedAnimated_Original,
         CTaskBand_CurrentVirtualDesktopChangedAnimated_Hook},
    };

    bool succeeded = true;

    for (const auto& hook : hooks) {
        void* ptr = (void*)GetProcAddress(explorerPatcherModule, hook.symbol);
        if (!ptr) {
            Wh_Log(L"ExplorerPatcher symbol%s doesn't exist: %S",
                   hook.optional ? L" (optional)" : L"", hook.symbol);
            if (!hook.optional) {
                succeeded = false;
            }
            continue;
        }

        if (hook.hookFunction) {
            Wh_SetFunctionHook(ptr, hook.hookFunction, hook.pOriginalFunction);
        } else {
            *hook.pOriginalFunction = ptr;
        }
    }

    if (!succeeded) {
        Wh_Log(L"HookExplorerPatcherSymbols failed");
    } else if (g_initialized) {
        Wh_ApplyHookOperations();
    }

    return succeeded;
}

bool IsExplorerPatcherModule(HMODULE module) {
    WCHAR moduleFilePath[MAX_PATH];
    switch (
        GetModuleFileName(module, moduleFilePath, ARRAYSIZE(moduleFilePath))) {
        case 0:
        case ARRAYSIZE(moduleFilePath):
            return false;
    }

    PCWSTR moduleFileName = wcsrchr(moduleFilePath, L'\\');
    if (!moduleFileName) {
        return false;
    }

    moduleFileName++;

    if (_wcsnicmp(L"ep_taskbar.", moduleFileName, sizeof("ep_taskbar.") - 1) ==
        0) {
        Wh_Log(L"ExplorerPatcher taskbar module: %s", moduleFileName);
        return true;
    }

    return false;
}

bool HandleLoadedExplorerPatcher() {
    HMODULE hMods[1024];
    DWORD cbNeeded;
    if (EnumProcessModules(GetCurrentProcess(), hMods, sizeof(hMods),
                           &cbNeeded)) {
        for (size_t i = 0; i < cbNeeded / sizeof(HMODULE); i++) {
            if (IsExplorerPatcherModule(hMods[i])) {
                return HookExplorerPatcherSymbols(hMods[i]);
            }
        }
    }

    return true;
}

using LoadLibraryExW_t = decltype(&LoadLibraryExW);
LoadLibraryExW_t LoadLibraryExW_Original;
HMODULE WINAPI LoadLibraryExW_Hook(LPCWSTR lpLibFileName,
                                   HANDLE hFile,
                                   DWORD dwFlags) {
    HMODULE module = LoadLibraryExW_Original(lpLibFileName, hFile, dwFlags);
    if (module && !((ULONG_PTR)module & 3) && !g_explorerPatcherInitialized) {
        if (IsExplorerPatcherModule(module)) {
            HookExplorerPatcherSymbols(module);
        }
    }

    return module;
}

bool HookTaskbarSymbols() {
    HMODULE module;
    if (g_winVersion <= WinVersion::Win10) {
        module = GetModuleHandle(nullptr);
    } else {
        module = LoadLibraryEx(L"taskbar.dll", nullptr,
                               LOAD_LIBRARY_SEARCH_SYSTEM32);
        if (!module) {
            Wh_Log(L"Couldn't load taskbar.dll");
            return false;
        }
    }

    // Taskbar.dll, explorer.exe
    WindhawkUtils::SYMBOL_HOOK symbolHooks[] = {
        {
            {LR"(const CTaskBtnGroup::`vftable'{for `ITaskBtnGroup'})"},
            &CTaskBtnGroup_ITaskBtnGroup_vftable,
        },
        {
            {LR"(public: virtual struct ITaskGroup * __cdecl CTaskBtnGroup::GetGroup(void))"},
            &CTaskBtnGroup_GetGroup,
        },
        {
            // Windows 11.
            {LR"(public: virtual bool __cdecl CTaskListWnd::TryMoveGroup(struct ITaskGroup *,unsigned int))"},
            &CTaskListWnd_TryMoveGroup_Original,
            CTaskListWnd_TryMoveGroup_Hook,
            true,
        },
        {
            {LR"(protected: long __cdecl CTaskListWnd::_MoveTaskBtnGroup(int,int))"},
            &CTaskListWnd__MoveTaskBtnGroup_Original,
            CTaskListWnd__MoveTaskBtnGroup_Hook,
        },
        {
            {LR"(protected: struct ITaskBtnGroup * __cdecl CTaskListWnd::_CreateTBGroup(struct ITaskGroup *,int))"},
            &CTaskListWnd__CreateTBGroup_Original,
            CTaskListWnd__CreateTBGroup_Hook,
        },
        {
            {LR"(protected: void __cdecl CTaskListWnd::_TaskDestroyedFinal(struct ITaskBtnGroup *,int))"},
            &CTaskListWnd__TaskDestroyedFinal_Original,
            CTaskListWnd__TaskDestroyedFinal_Hook,
        },
        {
            // Windows 10, and Windows 11 version 24H2 and newer.
            {LR"(public: virtual long __cdecl CTaskBand::CurrentVirtualDesktopChanged(struct IVirtualDesktop *,struct IVirtualDesktop *))"},
            &CTaskBand_CurrentVirtualDesktopChanged_Original,
            CTaskBand_CurrentVirtualDesktopChanged_Hook,
            true,
        },
        {
            // Windows 11 before version 24H2.
            {LR"(public: virtual long __cdecl CTaskBand::CurrentVirtualDesktopChanged(struct IObjectArray *,struct IVirtualDesktop *,struct IVirtualDesktop *))"},
            &CTaskBand_CurrentVirtualDesktopChangedPre24H2_Original,
            CTaskBand_CurrentVirtualDesktopChangedPre24H2_Hook,
            true,
        },
        {
            {LR"(public: virtual long __cdecl CTaskBand::CurrentVirtualDesktopChangedAnimated(struct IVirtualDesktop *,struct IVirtualDesktop *))"},
            &CTaskBand_CurrentVirtualDesktopChangedAnimated_Original,
            CTaskBand_CurrentVirtualDesktopChangedAnimated_Hook,
        },
    };

    return HookSymbols(module, symbolHooks, ARRAYSIZE(symbolHooks));
}

void LoadSettings() {
    g_settings.oldTaskbarOnWin11 = Wh_GetIntSetting(L"oldTaskbarOnWin11");
}

BOOL Wh_ModInit() {
    Wh_Log(L">");

    LoadSettings();

    bool hasWin10Taskbar;
    g_winVersion = GetExplorerVersion(&hasWin10Taskbar);
    if (g_winVersion == WinVersion::Unsupported) {
        Wh_Log(L"Unsupported Windows version");
        return FALSE;
    }

    if (g_settings.oldTaskbarOnWin11) {
        if (g_winVersion >= WinVersion::Win11) {
            g_winVersion = WinVersion::Win10;
        }

        if (hasWin10Taskbar && !HookTaskbarSymbols()) {
            return FALSE;
        }
    } else if (!HookTaskbarSymbols()) {
        return FALSE;
    }

    if (!HandleLoadedExplorerPatcher()) {
        Wh_Log(L"HandleLoadedExplorerPatcher failed");
        return FALSE;
    }

    HMODULE kernelBaseModule = GetModuleHandle(L"kernelbase.dll");
    auto pKernelBaseLoadLibraryExW = (decltype(&LoadLibraryExW))GetProcAddress(
        kernelBaseModule, "LoadLibraryExW");
    WindhawkUtils::SetFunctionHook(pKernelBaseLoadLibraryExW,
                                   LoadLibraryExW_Hook,
                                   &LoadLibraryExW_Original);

    WindhawkUtils::SetFunctionHook(DPA_InsertPtr, DPA_InsertPtr_Hook,
                                   &DPA_InsertPtr_Original);

    WindhawkUtils::SetFunctionHook(DPA_DeletePtr, DPA_DeletePtr_Hook,
                                   &DPA_DeletePtr_Original);

    WindhawkUtils::SetFunctionHook(CreateWindowExW, CreateWindowExW_Hook,
                                   &CreateWindowExW_Original);

    g_initialized = true;

    return TRUE;
}

void Wh_ModAfterInit() {
    Wh_Log(L">");

    // Try again in case there's a race between the previous attempt and the
    // LoadLibraryExW hook.
    if (!g_explorerPatcherInitialized) {
        HandleLoadedExplorerPatcher();
    }

    HWND hTaskbarWnd = FindCurrentProcessTaskbarWnd();
    if (hTaskbarWnd) {
        InitializeTaskbarVariables(hTaskbarWnd);
    }
}

BOOL Wh_ModSettingsChanged(BOOL* bReload) {
    Wh_Log(L">");

    bool prevOldTaskbarOnWin11 = g_settings.oldTaskbarOnWin11;

    LoadSettings();

    *bReload = g_settings.oldTaskbarOnWin11 != prevOldTaskbarOnWin11;

    return TRUE;
}
