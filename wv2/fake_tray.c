/* fake_tray.c — Wine 下模拟 Windows 任务栏窗口拓扑，仅用于验证嵌入逻辑
 * Shell_TrayWnd (1280x48 贴底) + 子窗口 TrayNotifyWnd (右侧 180px)
 * 每 500ms 把 Shell_TrayWnd 的子窗口（类名/屏幕矩形/进程号）写到 tray_children.txt
 */
#define WIN32_LEAN_AND_MEAN
#define UNICODE
#include <windows.h>
#include <stdio.h>

static int g_tick = 0;

static void dump_children(void) {
    HWND tb = FindWindowW(L"Shell_TrayWnd", NULL);
    if (!tb) return;
    FILE *f = fopen("tray_children.txt", "w");
    if (!f) return;
    HWND ch = NULL;
    while ((ch = FindWindowExW(tb, ch, NULL, NULL)) != NULL) {
        wchar_t cls[128] = L"";
        GetClassNameW(ch, cls, 128);
        RECT rc;
        GetWindowRect(ch, &rc);
        DWORD pid = 0;
        GetWindowThreadProcessId(ch, &pid);
        fprintf(f, "%ls vis=%d rect=%ld,%ld,%ld,%ld w=%ld h=%ld pid=%lu\n",
                cls, IsWindowVisible(ch) ? 1 : 0, rc.left, rc.top, rc.right, rc.bottom,
                rc.right - rc.left, rc.bottom - rc.top, (unsigned long)pid);
    }
    RECT tr;
    GetWindowRect(tb, &tr);
    fprintf(f, "TASKBAR rect=%ld,%ld,%ld,%ld\n", tr.left, tr.top, tr.right, tr.bottom);
    fclose(f);
}

static LRESULT CALLBACK tray_proc(HWND h, UINT m, WPARAM w, LPARAM l) {
    if (m == WM_TIMER) {
        if (++g_tick % 2 == 0) dump_children();
        return 0;
    }
    if (m == WM_DESTROY) { PostQuitMessage(0); return 0; }
    return DefWindowProcW(h, m, w, l);
}

int WINAPI WinMain(HINSTANCE hi, HINSTANCE hp, LPSTR cl, int ns) {
    (void)hp; (void)cl; (void)ns;
    int xaml = wcsstr(GetCommandLineW(), L"xaml") != NULL;
    WNDCLASSW wc = { 0 };
    wc.lpfnWndProc = tray_proc;
    wc.hInstance = hi;
    wc.lpszClassName = L"Shell_TrayWnd";
    RegisterClassW(&wc);
    wc.lpfnWndProc = DefWindowProcW;
    wc.lpszClassName = L"TrayNotifyWnd";
    RegisterClassW(&wc);
    wc.lpszClassName = L"Windows.UI.Composition.DesktopWindowContentBridge";
    RegisterClassW(&wc);
    wc.lpszClassName = L"Start";
    RegisterClassW(&wc);

    HWND tb = CreateWindowExW(WS_EX_TOPMOST | WS_EX_TOOLWINDOW, L"Shell_TrayWnd", L"",
                              WS_POPUP | WS_VISIBLE, 0, 752, 1280, 48, NULL, NULL, hi, NULL);
    if (!tb) return 1;
    if (xaml) {
        CreateWindowExW(0, L"Windows.UI.Composition.DesktopWindowContentBridge", L"",
                        WS_CHILD | WS_VISIBLE, 0, 0, 1280, 48, tb, NULL, hi, NULL);
        if (wcsstr(GetCommandLineW(), L"start"))
            CreateWindowExW(0, L"Start", L"", WS_CHILD | WS_VISIBLE,
                            560, 0, 160, 48, tb, NULL, hi, NULL);
    }
    CreateWindowExW(0, L"TrayNotifyWnd", L"", WS_CHILD | WS_VISIBLE,
                    1100, 0, 180, 48, tb, NULL, hi, NULL);
    SetTimer(tb, 1, 500, NULL);
    dump_children();
    /* 模拟 explorer 启动：向所有顶层窗口广播 TaskbarCreated */
    {
        DWORD_PTR res;
        SendMessageTimeoutW(HWND_BROADCAST, RegisterWindowMessageW(L"TaskbarCreated"),
                            0, 0, SMTO_ABORTIFHUNG, 500, &res);
    }
    MSG msg;
    while (GetMessageW(&msg, NULL, 0, 0)) { TranslateMessage(&msg); DispatchMessageW(&msg); }
    return 0;
}
