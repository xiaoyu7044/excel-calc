/*
 * host.c — WebView2 宿主（Excel 计算器 v4）
 * 无边框窗口（可缩放/最大化/置顶）+ Luckysheet 本地页面
 *
 * 编译（Linux 交叉编译）：
 *   x86_64-w64-mingw32-gcc -O2 -mwindows -D_WIN32_WINNT=0x0A00 \
 *     -I sdk/build/native/include host.c \
 *     -o ExcelCalc.exe -lgdi32 -luser32 -lole32 -loleaut32 -luuid -static
 *
 * 分发结构：
 *   ExcelCalc.exe
 *   WebView2Loader.dll        (SDK runtimes/win-x64/native/)
 *   app/                      (Luckysheet 资源)
 *
 * 依赖：Windows 10/11 自带 WebView2 Runtime（Win7/8 需装 Evergreen）
 */
#define WIN32_LEAN_AND_MEAN
#define UNICODE
#define _UNICODE
#include <windows.h>
#include <windowsx.h>
#include <wchar.h>
#include "WebView2.h"
#include <stdio.h>
#include <stdlib.h>
#include <string.h>

/* ---------------- 常量 ---------------- */
#define TITLEBAR_H 36
#define ID_BTN_PIN 1001
#define ID_BTN_MIN 1002
#define ID_BTN_CLOSE 1003
#define MIN_W 640
#define MIN_H 420

/* ---------------- 全局 ---------------- */
static HWND g_hwnd;
static ICoreWebView2Environment *g_env = NULL;
static ICoreWebView2Controller *g_controller = NULL;
static ICoreWebView2 *g_webview = NULL;
static int g_pinned = 0;
static int g_hover_btn = 0;
static int g_mouse_in = 0;
static int g_dpi = 96;

static int DP(int v) { return MulDiv(v, g_dpi, 96); }

/* 动态加载的创建函数（正确签名：4 个参数，最后是完成回调） */
typedef HRESULT (STDMETHODCALLTYPE *CreateEnvFn)(
    PCWSTR, PCWSTR, ICoreWebView2EnvironmentOptions *,
    ICoreWebView2CreateCoreWebView2EnvironmentCompletedHandler *);
static CreateEnvFn g_create_env = NULL;

/* 颜色 */
#define CLR_TITLE      RGB(22, 34, 52)
#define CLR_TITLE_HOT  RGB(40, 60, 90)
#define CLR_CLOSE_HOT  RGB(200, 50, 50)

/* ---------------- 回调对象（堆分配，进程生命周期内不释放） ---------------- */
struct EnvHandler {
    const void **vtbl;
    long refs;
    HANDLE done;
    ICoreWebView2Environment *env;
};

struct CtrlHandler {
    const void **vtbl;
    long refs;
    HANDLE done;
    ICoreWebView2Controller *ctrl;
};

static HRESULT STDMETHODCALLTYPE env_qry(struct EnvHandler *s, REFIID iid, void **out);
static ULONG STDMETHODCALLTYPE env_add(struct EnvHandler *s) { return (ULONG)++s->refs; }
static ULONG STDMETHODCALLTYPE env_rel(struct EnvHandler *s) { return (ULONG)--s->refs; }
static HRESULT STDMETHODCALLTYPE env_invoke(struct EnvHandler *s, HRESULT hr, ICoreWebView2Environment *env) {
    if (SUCCEEDED(hr) && env) {
        s->env = env;
        env->lpVtbl->AddRef(env);
    }
    SetEvent(s->done);
    return S_OK;
}
static const struct { void *qry, *add, *rel, *inv; } env_vtbl = {
    (void *)env_qry, (void *)env_add, (void *)env_rel, (void *)env_invoke
};
static HRESULT STDMETHODCALLTYPE env_qry(struct EnvHandler *s, REFIID iid, void **out) {
    static const GUID IID_IU = { 0, 0, 0, { 0xC0, 0, 0, 0, 0, 0, 0, 0x46 } };
    if (!out) return E_POINTER;
    if (memcmp(iid, &IID_IU, sizeof(GUID)) == 0) { *out = s; env_add(s); return S_OK; }
    *out = NULL;
    return E_NOINTERFACE;
}

static HRESULT STDMETHODCALLTYPE ctrl_qry(struct CtrlHandler *s, REFIID iid, void **out);
static ULONG STDMETHODCALLTYPE ctrl_add(struct CtrlHandler *s) { return (ULONG)++s->refs; }
static ULONG STDMETHODCALLTYPE ctrl_rel(struct CtrlHandler *s) { return (ULONG)--s->refs; }
static HRESULT STDMETHODCALLTYPE ctrl_invoke(struct CtrlHandler *s, HRESULT hr, ICoreWebView2Controller *ctrl) {
    if (SUCCEEDED(hr) && ctrl) {
        s->ctrl = ctrl;
        ctrl->lpVtbl->AddRef(ctrl);
    }
    SetEvent(s->done);
    return S_OK;
}
static const struct { void *qry, *add, *rel, *inv; } ctrl_vtbl = {
    (void *)ctrl_qry, (void *)ctrl_add, (void *)ctrl_rel, (void *)ctrl_invoke
};
static HRESULT STDMETHODCALLTYPE ctrl_qry(struct CtrlHandler *s, REFIID iid, void **out) {
    static const GUID IID_IU = { 0, 0, 0, { 0xC0, 0, 0, 0, 0, 0, 0, 0x46 } };
    if (!out) return E_POINTER;
    if (memcmp(iid, &IID_IU, sizeof(GUID)) == 0) { *out = s; ctrl_add(s); return S_OK; }
    *out = NULL;
    return E_NOINTERFACE;
}

/* ---------------- 等待异步回调（必须泵消息，否则 STA 回调永远不到） ---------------- */
static BOOL pump_until(HANDLE ev, DWORD timeout_ms) {
    DWORD t0 = GetTickCount();
    for (;;) {
        DWORD r = MsgWaitForMultipleObjects(1, &ev, FALSE, 50, QS_ALLINPUT);
        if (r == WAIT_OBJECT_0) return TRUE;
        if (r == WAIT_TIMEOUT) {
            if (GetTickCount() - t0 >= timeout_ms) return FALSE;
            continue;
        }
        if (r == WAIT_OBJECT_0 + 1) {
            MSG msg;
            while (PeekMessage(&msg, NULL, 0, 0, PM_REMOVE)) {
                if (msg.message == WM_QUIT) { PostQuitMessage((int)msg.wParam); return FALSE; }
                TranslateMessage(&msg);
                DispatchMessage(&msg);
            }
        } else {
            return FALSE;
        }
    }
}

/* ---------------- 窗口过程 ---------------- */
static RECT rc_pin(int w)   { RECT r = { w - DP(120), DP(6), w - DP(88), DP(TITLEBAR_H) - DP(6) }; return r; }
static RECT rc_min(int w)   { RECT r = { w - DP(84),  DP(6), w - DP(52), DP(TITLEBAR_H) - DP(6) }; return r; }
static RECT rc_close(int w) { RECT r = { w - DP(48),  DP(6), w - DP(12), DP(TITLEBAR_H) - DP(6) }; return r; }
static int pt_in(RECT r, int x, int y) { return x >= r.left && x < r.right && y >= r.top && y < r.bottom; }

static void resize_webview(void) {
    if (!g_controller) return;
    RECT rc;
    GetClientRect(g_hwnd, &rc);
    RECT bounds = { 0, DP(TITLEBAR_H), rc.right, rc.bottom };
    g_controller->lpVtbl->put_Bounds(g_controller, bounds);
}

static void draw_titlebar(HDC dc) {
    RECT client;
    GetClientRect(g_hwnd, &client);
    int w = client.right;
    RECT rc = { 0, 0, w, DP(TITLEBAR_H) };
    HBRUSH b = CreateSolidBrush(CLR_TITLE);
    FillRect(dc, &rc, b);
    DeleteObject(b);
    SetBkMode(dc, TRANSPARENT);

    /* 标题 */
    SetTextColor(dc, RGB(230, 238, 248));
    HFONT title_font = CreateFontW(-DP(14), 0, 0, 0, FW_SEMIBOLD, 0, 0, 0, DEFAULT_CHARSET,
                                   0, 0, CLEARTYPE_QUALITY, 0, L"Microsoft YaHei");
    HGDIOBJ old = SelectObject(dc, title_font);
    RECT tr = { DP(12), 0, w - DP(130), DP(TITLEBAR_H) };
    DrawTextW(dc, L"Excel \u8ba1\u7b97\u5668", -1, &tr, DT_LEFT | DT_VCENTER | DT_SINGLELINE);
    SelectObject(dc, old);
    DeleteObject(title_font);

    /* 置顶 */
    RECT pr = rc_pin(w);
    HBRUSH pb = CreateSolidBrush(g_hover_btn == 1 ? CLR_TITLE_HOT : CLR_TITLE);
    FillRect(dc, &pr, pb);
    DeleteObject(pb);
    SetTextColor(dc, g_pinned ? RGB(120, 200, 255) : RGB(200, 210, 225));
    DrawTextW(dc, L"\u9876\u7f6e", -1, &pr, DT_CENTER | DT_VCENTER | DT_SINGLELINE);

    /* 最小化 */
    RECT mr = rc_min(w);
    HBRUSH mb = CreateSolidBrush(g_hover_btn == 2 ? CLR_TITLE_HOT : CLR_TITLE);
    FillRect(dc, &mr, mb);
    DeleteObject(mb);
    SetTextColor(dc, RGB(200, 210, 225));
    DrawTextW(dc, L"\u2014", -1, &mr, DT_CENTER | DT_VCENTER | DT_SINGLELINE);

    /* 关闭 */
    RECT cr = rc_close(w);
    HBRUSH cb = CreateSolidBrush(g_hover_btn == 3 ? CLR_CLOSE_HOT : CLR_TITLE);
    FillRect(dc, &cr, cb);
    DeleteObject(cb);
    SetTextColor(dc, RGB(230, 240, 250));
    DrawTextW(dc, L"X", -1, &cr, DT_CENTER | DT_VCENTER | DT_SINGLELINE);

    /* 底线 */
    HPEN pen = CreatePen(PS_SOLID, 1, RGB(45, 62, 88));
    HGDIOBJ oldpen = SelectObject(dc, pen);
    MoveToEx(dc, 0, DP(TITLEBAR_H) - 1, NULL);
    LineTo(dc, w, DP(TITLEBAR_H) - 1);
    SelectObject(dc, oldpen);
    DeleteObject(pen);
}

static LRESULT CALLBACK wnd_proc(HWND hwnd, UINT msg, WPARAM wp, LPARAM lp) {
    switch (msg) {
    case WM_NCCALCSIZE:
        if (wp) return 0; /* 去掉标准边框，客户区=整个窗口 */
        break;
    case WM_NCHITTEST: {
        POINT pt = { GET_X_LPARAM(lp), GET_Y_LPARAM(lp) };
        RECT wr;
        GetWindowRect(hwnd, &wr);
        if (!IsZoomed(hwnd)) {
            int x = pt.x - wr.left, y = pt.y - wr.top;
            int w = wr.right - wr.left, h = wr.bottom - wr.top;
            int b = DP(6);
            int L = x < b, R = x >= w - b, T = y < b, B = y >= h - b;
            if (T && L) return HTTOPLEFT;
            if (T && R) return HTTOPRIGHT;
            if (B && L) return HTBOTTOMLEFT;
            if (B && R) return HTBOTTOMRIGHT;
            if (L) return HTLEFT;
            if (R) return HTRIGHT;
            if (T) return HTTOP;
            if (B) return HTBOTTOM;
        }
        return HTCLIENT;
    }
    case WM_GETMINMAXINFO: {
        MINMAXINFO *mmi = (MINMAXINFO *)lp;
        mmi->ptMinTrackSize.x = DP(MIN_W);
        mmi->ptMinTrackSize.y = DP(MIN_H);
        HMONITOR mon = MonitorFromWindow(hwnd, MONITOR_DEFAULTTONEAREST);
        MONITORINFO mi = { sizeof mi };
        if (GetMonitorInfoW(mon, &mi)) {
            mmi->ptMaxPosition.x = mi.rcWork.left - mi.rcMonitor.left;
            mmi->ptMaxPosition.y = mi.rcWork.top - mi.rcMonitor.top;
            mmi->ptMaxSize.x = mi.rcWork.right - mi.rcWork.left;
            mmi->ptMaxSize.y = mi.rcWork.bottom - mi.rcWork.top;
        }
        return 0;
    }
    case WM_PAINT: {
        PAINTSTRUCT ps;
        HDC dc = BeginPaint(hwnd, &ps);
        draw_titlebar(dc);
        EndPaint(hwnd, &ps);
        return 0;
    }
    case WM_SIZE:
        resize_webview();
        InvalidateRect(hwnd, NULL, FALSE);
        return 0;
#ifdef WM_DPICHANGED
    case WM_DPICHANGED: {
        g_dpi = (int)HIWORD(wp);
        if (g_dpi < 96) g_dpi = 96;
        const RECT *r = (const RECT *)lp;
        SetWindowPos(hwnd, NULL, r->left, r->top, r->right - r->left, r->bottom - r->top,
                     SWP_NOZORDER | SWP_NOACTIVATE);
        resize_webview();
        InvalidateRect(hwnd, NULL, TRUE);
        return 0;
    }
#endif
    case WM_MOUSEMOVE: {
        int x = GET_X_LPARAM(lp), y = GET_Y_LPARAM(lp);
        RECT client;
        GetClientRect(hwnd, &client);
        int nh = 0;
        if (y < DP(TITLEBAR_H)) {
            if (pt_in(rc_pin(client.right), x, y)) nh = 1;
            else if (pt_in(rc_min(client.right), x, y)) nh = 2;
            else if (pt_in(rc_close(client.right), x, y)) nh = 3;
        }
        if (nh != g_hover_btn) {
            g_hover_btn = nh;
            InvalidateRect(hwnd, NULL, FALSE);
        }
        if (!g_mouse_in) {
            TRACKMOUSEEVENT tme = { sizeof tme, TME_LEAVE, hwnd, 0 };
            TrackMouseEvent(&tme);
            g_mouse_in = 1;
        }
        return 0;
    }
    case WM_MOUSELEAVE:
        g_mouse_in = 0;
        if (g_hover_btn) {
            g_hover_btn = 0;
            InvalidateRect(hwnd, NULL, FALSE);
        }
        return 0;
    case WM_LBUTTONDBLCLK: {
        int y = GET_Y_LPARAM(lp);
        if (y < DP(TITLEBAR_H)) {
            ShowWindow(hwnd, IsZoomed(hwnd) ? SW_RESTORE : SW_MAXIMIZE);
            return 0;
        }
        return 0;
    }
    case WM_LBUTTONDOWN: {
        int x = GET_X_LPARAM(lp), y = GET_Y_LPARAM(lp);
        RECT client;
        GetClientRect(hwnd, &client);
        if (y < DP(TITLEBAR_H)) {
            if (pt_in(rc_close(client.right), x, y)) { PostMessage(hwnd, WM_CLOSE, 0, 0); return 0; }
            if (pt_in(rc_min(client.right), x, y)) { ShowWindow(hwnd, SW_MINIMIZE); return 0; }
            if (pt_in(rc_pin(client.right), x, y)) {
                g_pinned = !g_pinned;
                SetWindowPos(hwnd, g_pinned ? HWND_TOPMOST : HWND_NOTOPMOST, 0, 0, 0, 0, SWP_NOMOVE | SWP_NOSIZE);
                InvalidateRect(hwnd, NULL, FALSE);
                return 0;
            }
            ReleaseCapture();
            SendMessage(hwnd, WM_NCLBUTTONDOWN, HTCAPTION, 0);
            return 0;
        }
        return 0;
    }
    case WM_DESTROY:
        PostQuitMessage(0);
        return 0;
    }
    return DefWindowProcW(hwnd, msg, wp, lp);
}

/* ---------------- DPI ---------------- */
static void enable_dpi_awareness(void) {
    HMODULE u = GetModuleHandleW(L"user32.dll");
    typedef BOOL (WINAPI *SetCtxFn)(HANDLE);
    SetCtxFn f = (SetCtxFn)(void *)GetProcAddress(u, "SetProcessDpiAwarenessContext");
    if (f) {
        if (f((HANDLE)(LONG_PTR)-4)) return; /* PER_MONITOR_AWARE_V2 */
    }
    typedef BOOL (WINAPI *SetDpiFn)(void);
    SetDpiFn g = (SetDpiFn)(void *)GetProcAddress(u, "SetProcessDPIAware");
    if (g) g();
}

static void init_dpi(void) {
    typedef UINT (WINAPI *GetDpiFn)(void);
    GetDpiFn f = (GetDpiFn)(void *)GetProcAddress(GetModuleHandleW(L"user32.dll"), "GetDpiForSystem");
    if (f) {
        UINT d = f();
        if (d >= 96) g_dpi = (int)d;
    }
}

/* ---------------- 路径 ---------------- */
static void build_app_path(wchar_t *out, size_t cch) {
    DWORD n = GetModuleFileNameW(NULL, out, (DWORD)cch);
    if (n == 0 || n >= cch) { out[0] = 0; return; }
    wchar_t *slash = wcsrchr(out, L'\\');
    if (slash) *(slash + 1) = 0; else out[0] = 0;
    size_t len = wcslen(out);
    if (len + 15 < cch) wcscat(out, L"app\\index.html");
    else out[0] = 0;
}

static void build_user_data_dir(wchar_t *out, size_t cch) {
    out[0] = 0;
    wchar_t base[MAX_PATH] = { 0 };
    if (!GetEnvironmentVariableW(L"LOCALAPPDATA", base, MAX_PATH)) return;
    swprintf(out, cch, L"%ls\\ExcelCalc", base);
    out[cch - 1] = 0;
    CreateDirectoryW(out, NULL);
    size_t len = wcslen(out);
    if (len + 10 < cch) wcscat(out, L"\\WebView2");
    else out[0] = 0;
}

/* ---------------- 入口 ---------------- */
int WINAPI WinMain(HINSTANCE hInst, HINSTANCE hPrev, LPSTR lpCmdLine, int nCmdShow) {
    (void)hPrev; (void)lpCmdLine;
    int rc = 1;

    enable_dpi_awareness();
    init_dpi();

    /* 1. 加载 WebView2Loader.dll */
    HMODULE loader = LoadLibraryW(L"WebView2Loader.dll");
    if (!loader) {
        MessageBoxW(NULL, L"\u65e0\u6cd5\u52a0\u8f7d WebView2Loader.dll\uff0c\u8bf7\u786e\u8ba4\u4e0e\u7a0b\u5e8f\u540c\u76ee\u5f55\u3002\n\n"
                    L"\u5982\u679c\u662f Windows 7/8\uff0c\u8bf7\u5148\u5b89\u88c5 WebView2 Runtime\uff1a\n"
                    L"https://developer.microsoft.com/microsoft-edge/webview2/",
                    L"Excel \u8ba1\u7b97\u5668", MB_OK | MB_ICONERROR);
        return 1;
    }
    g_create_env = (CreateEnvFn)(void *)GetProcAddress(loader, "CreateCoreWebView2EnvironmentWithOptions");
    if (!g_create_env) {
        MessageBoxW(NULL, L"WebView2Loader.dll \u7248\u672c\u4e0d\u5339\u914d\u3002", L"Excel \u8ba1\u7b97\u5668", MB_OK | MB_ICONERROR);
        return 1;
    }

    /* 2. COM 初始化 */
    HRESULT hr = CoInitializeEx(NULL, COINIT_APARTMENTTHREADED);
    if (FAILED(hr)) {
        MessageBoxW(NULL, L"COM \u521d\u59cb\u5316\u5931\u8d25\u3002", L"Excel \u8ba1\u7b97\u5668", MB_OK | MB_ICONERROR);
        return 1;
    }

    /* 3. 创建无边框窗口（可缩放） */
    WNDCLASSW wc = { 0 };
    wc.style = CS_HREDRAW | CS_VREDRAW | CS_DBLCLKS;
    wc.lpfnWndProc = wnd_proc;
    wc.hInstance = hInst;
    wc.hCursor = LoadCursor(NULL, IDC_ARROW);
    wc.hIcon = LoadIconW(NULL, IDI_APPLICATION);
    wc.hbrBackground = (HBRUSH)GetStockObject(WHITE_BRUSH);
    wc.lpszClassName = L"ExcelCalcWv2";
    if (!RegisterClassW(&wc)) {
        MessageBoxW(NULL, L"\u7a97\u53e3\u7c7b\u6ce8\u518c\u5931\u8d25\u3002", L"Excel \u8ba1\u7b97\u5668", MB_OK | MB_ICONERROR);
        goto done;
    }

    g_hwnd = CreateWindowExW(
        WS_EX_APPWINDOW,
        L"ExcelCalcWv2", L"Excel \u8ba1\u7b97\u5668",
        WS_POPUP | WS_THICKFRAME | WS_MINIMIZEBOX | WS_MAXIMIZEBOX,
        CW_USEDEFAULT, CW_USEDEFAULT, DP(1100), DP(720),
        NULL, NULL, hInst, NULL);
    if (!g_hwnd) {
        wchar_t err[128];
        DWORD code = GetLastError();
        swprintf(err, 128, L"\u7a97\u53e3\u521b\u5efa\u5931\u8d25\uff08\u9519\u8bef\u7801: %lu\uff09\u3002", (unsigned long)code);
        MessageBoxW(NULL, err, L"Excel \u8ba1\u7b97\u5668", MB_OK | MB_ICONERROR);
        goto done;
    }

    /* 4. 创建 WebView2 环境（用户数据放 %LOCALAPPDATA%\ExcelCalc\WebView2） */
    HANDLE env_done = CreateEventW(NULL, TRUE, FALSE, NULL);
    struct EnvHandler *eh = (struct EnvHandler *)calloc(1, sizeof(*eh));
    if (!eh || !env_done) {
        MessageBoxW(NULL, L"WebView2 \u521d\u59cb\u5316\u5185\u5b58\u4e0d\u8db3\u3002", L"Excel \u8ba1\u7b97\u5668", MB_OK | MB_ICONERROR);
        goto done;
    }
    eh->vtbl = (const void **)&env_vtbl;
    eh->refs = 1;
    eh->done = env_done;

    wchar_t udir[MAX_PATH * 2];
    build_user_data_dir(udir, sizeof(udir) / sizeof(udir[0]));
    hr = g_create_env(NULL, udir[0] ? udir : NULL, NULL,
                      (ICoreWebView2CreateCoreWebView2EnvironmentCompletedHandler *)eh);
    if (FAILED(hr)) {
        wchar_t err[256];
        swprintf(err, 256, L"WebView2 \u73af\u5883\u521b\u5efa\u5931\u8d25\uff08HRESULT: 0x%08lX\uff09\u3002\n"
                 L"\u8bf7\u786e\u8ba4\u5df2\u5b89\u88c5 WebView2 Runtime\u3002",
                 (unsigned long)hr);
        MessageBoxW(NULL, err, L"Excel \u8ba1\u7b97\u5668", MB_OK | MB_ICONERROR);
        goto done;
    }
    if (!pump_until(env_done, 15000) || !eh->env) {
        MessageBoxW(NULL, L"WebView2 Runtime \u4e0d\u53ef\u7528\u6216\u8d85\u65f6\u3002\n"
                    L"\u8bf7\u5b89\u88c5 WebView2 Runtime \u540e\u91cd\u8bd5\u3002\n"
                    L"https://developer.microsoft.com/microsoft-edge/webview2/",
                    L"Excel \u8ba1\u7b97\u5668", MB_OK | MB_ICONERROR);
        goto done;
    }
    g_env = eh->env;

    /* 5. 创建控制器 */
    HANDLE ctrl_done = CreateEventW(NULL, TRUE, FALSE, NULL);
    struct CtrlHandler *ch = (struct CtrlHandler *)calloc(1, sizeof(*ch));
    if (!ch || !ctrl_done) {
        MessageBoxW(NULL, L"WebView2 \u521d\u59cb\u5316\u5185\u5b58\u4e0d\u8db3\u3002", L"Excel \u8ba1\u7b97\u5668", MB_OK | MB_ICONERROR);
        goto done;
    }
    ch->vtbl = (const void **)&ctrl_vtbl;
    ch->refs = 1;
    ch->done = ctrl_done;

    hr = g_env->lpVtbl->CreateCoreWebView2Controller(g_env, g_hwnd,
            (ICoreWebView2CreateCoreWebView2ControllerCompletedHandler *)ch);
    if (FAILED(hr) && hr != E_PENDING) {
        MessageBoxW(NULL, L"WebView2 \u63a7\u5236\u5668\u521b\u5efa\u5931\u8d25\u3002", L"Excel \u8ba1\u7b97\u5668", MB_OK | MB_ICONERROR);
        goto done;
    }
    if (!pump_until(ctrl_done, 15000) || !ch->ctrl) {
        MessageBoxW(NULL, L"WebView2 \u63a7\u5236\u5668\u521b\u5efa\u8d85\u65f6\u3002", L"Excel \u8ba1\u7b97\u5668", MB_OK | MB_ICONERROR);
        goto done;
    }
    g_controller = ch->ctrl;
    g_controller->lpVtbl->put_IsVisible(g_controller, TRUE);

    /* 6. 获取 webview 并加载本地页面 */
    hr = g_controller->lpVtbl->get_CoreWebView2(g_controller, &g_webview);
    if (FAILED(hr) || !g_webview) {
        MessageBoxW(NULL, L"\u83b7\u53d6 WebView2 \u5931\u8d25\u3002", L"Excel \u8ba1\u7b97\u5668", MB_OK | MB_ICONERROR);
        goto done;
    }

    wchar_t page[MAX_PATH * 2];
    build_app_path(page, sizeof(page) / sizeof(page[0]));
    if (!page[0] || GetFileAttributesW(page) == INVALID_FILE_ATTRIBUTES) {
        MessageBoxW(NULL, L"\u627e\u4e0d\u5230 app\\index.html\uff0c\u8bf7\u786e\u8ba4 ExcelCalc.exe \u540c\u76ee\u5f55\u4e0b\u6709 app \u6587\u4ef6\u5939\u3002",
                    L"Excel \u8ba1\u7b97\u5668", MB_OK | MB_ICONERROR);
        goto done;
    }
    g_webview->lpVtbl->Navigate(g_webview, page);

    /* 7. 显示 */
    ShowWindow(g_hwnd, nCmdShow ? nCmdShow : SW_SHOWNORMAL);
    UpdateWindow(g_hwnd);
    resize_webview();

    MSG msg;
    while (GetMessageW(&msg, NULL, 0, 0)) {
        TranslateMessage(&msg);
        DispatchMessageW(&msg);
    }
    rc = 0;

done:
    if (g_webview) g_webview->lpVtbl->Release(g_webview);
    if (g_controller) g_controller->lpVtbl->Release(g_controller);
    if (g_env) g_env->lpVtbl->Release(g_env);
    CoUninitialize();
    return rc;
}
