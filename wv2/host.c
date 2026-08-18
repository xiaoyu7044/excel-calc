/*
 * host.c — WebView2 宿主（Excel \u8ba1\u7b97\u5668 v4）
 * 无边框窗口 + Luckysheet 本地页面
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
#include "WebView2.h"
#include <stdio.h>
#include <stdlib.h>
#include <string.h>

/* ---------------- 常量 ---------------- */
#define TITLEBAR_H 36
#define ID_BTN_PIN 1001
#define ID_BTN_MIN 1002
#define ID_BTN_CLOSE 1003

/* ---------------- 全局 ---------------- */
static HWND g_hwnd;
static ICoreWebView2Controller *g_controller = NULL;
static ICoreWebView2 *g_webview = NULL;
static int g_pinned = 0;
static int g_hover_btn = 0;
static int g_mouse_in = 0;

/* 动态加载的创建函数 */
typedef HRESULT (STDMETHODCALLTYPE *CreateEnvFn)(
    PCWSTR, ICoreWebView2EnvironmentOptions *, ICoreWebView2Environment **);
static CreateEnvFn g_create_env = NULL;

/* 颜色 */
#define CLR_TITLE      RGB(22, 34, 52)
#define CLR_TITLE_HOT  RGB(40, 60, 90)
#define CLR_CLOSE_HOT  RGB(200, 50, 50)

/* ---------------- 环境/控制器创建回调 ---------------- */
struct EnvHandler {
    const struct { void *qry, *add, *rel, *inv; } *vtbl;
    long refs;
    HANDLE done;
    ICoreWebView2Environment *env;
    ICoreWebView2Controller *ctrl;
    HWND hwnd;
};
static struct EnvHandler *g_env_handler = NULL;

static HRESULT STDMETHODCALLTYPE env_qry(struct EnvHandler *s, REFIID iid, void **out) {
    *out = NULL; (void)s; (void)iid;
    return E_NOINTERFACE;
}
static ULONG STDMETHODCALLTYPE env_add(struct EnvHandler *s) { return ++s->refs; }
static ULONG STDMETHODCALLTYPE env_rel(struct EnvHandler *s) {
    ULONG r = --s->refs;
    if (r == 0 && s != g_env_handler) free(s);
    return r;
}

/* ICoreWebView2CreateCoreWebView2EnvironmentCompletedHandler::Invoke(hr, env) */
static HRESULT STDMETHODCALLTYPE env_invoke(struct EnvHandler *s, HRESULT hr, ICoreWebView2Environment *env) {
    if (SUCCEEDED(hr)) {
        s->env = env;
        env->lpVtbl->AddRef(env);
    }
    SetEvent(s->done);
    return S_OK;
}

static const struct { void *qry, *add, *rel, *inv; } env_vtbl = {
    (void *)env_qry, (void *)env_add, (void *)env_rel, (void *)env_invoke
};

/* ICoreWebView2CreateCoreWebView2ControllerCompletedHandler::Invoke(hr, controller) */
struct CtrlHandler {
    const struct { void *qry, *add, *rel, *inv; } *vtbl;
    long refs;
    HANDLE done;
    ICoreWebView2Controller *ctrl;
};
static HRESULT STDMETHODCALLTYPE ctrl_qry(struct CtrlHandler *s, REFIID iid, void **out) {
    *out = NULL; (void)s; (void)iid;
    return E_NOINTERFACE;
}
static ULONG STDMETHODCALLTYPE ctrl_add(struct CtrlHandler *s) { return ++s->refs; }
static ULONG STDMETHODCALLTYPE ctrl_rel(struct CtrlHandler *s) {
    ULONG r = --s->refs;
    if (r == 0) free(s);
    return r;
}
static HRESULT STDMETHODCALLTYPE ctrl_invoke(struct CtrlHandler *s, HRESULT hr, ICoreWebView2Controller *ctrl) {
    if (SUCCEEDED(hr)) {
        s->ctrl = ctrl;
        ctrl->lpVtbl->AddRef(ctrl);
    }
    SetEvent(s->done);
    return S_OK;
}
static const struct { void *qry, *add, *rel, *inv; } ctrl_vtbl = {
    (void *)ctrl_qry, (void *)ctrl_add, (void *)ctrl_rel, (void *)ctrl_invoke
};

/* ---------------- 窗口过程 ---------------- */
static void resize_webview(void) {
    if (!g_controller) return;
    RECT rc;
    GetClientRect(g_hwnd, &rc);
    RECT bounds = { 0, TITLEBAR_H, rc.right, rc.bottom };
    g_controller->lpVtbl->put_Bounds(g_controller, bounds);
}

static void draw_titlebar(HDC dc) {
    RECT client;
    GetClientRect(g_hwnd, &client);
    RECT rc = { 0, 0, client.right, TITLEBAR_H };
    HBRUSH b = CreateSolidBrush(CLR_TITLE);
    FillRect(dc, &rc, b);
    DeleteObject(b);
    SetBkMode(dc, TRANSPARENT);
    /* 标题 */
    SetTextColor(dc, RGB(230, 238, 248));
    HFONT title_font = CreateFont(-14, 0, 0, 0, FW_SEMIBOLD, 0, 0, 0, DEFAULT_CHARSET,
                                   0, 0, CLEARTYPE_QUALITY, 0, "Microsoft YaHei");
    HGDIOBJ old = SelectObject(dc, title_font);
    RECT tr = { 12, 0, client.right - 130, TITLEBAR_H };
    DrawTextW(dc, L"Excel \u8ba1\u7b97\u5668", -1, &tr, DT_LEFT | DT_VCENTER | DT_SINGLELINE);
    SelectObject(dc, old);
    DeleteObject(title_font);
    /* 置顶 */
    RECT pr = { client.right - 120, 6, client.right - 88, TITLEBAR_H - 6 };
    HBRUSH pb = CreateSolidBrush(g_hover_btn == 1 ? CLR_TITLE_HOT : CLR_TITLE);
    FillRect(dc, &pr, pb);
    DeleteObject(pb);
    SetTextColor(dc, g_pinned ? RGB(120, 200, 255) : RGB(200, 210, 225));
    DrawTextW(dc, L"\u9876\u7f6e", -1, &pr, DT_CENTER | DT_VCENTER | DT_SINGLELINE);
    /* 最小化 */
    RECT mr = { client.right - 84, 6, client.right - 52, TITLEBAR_H - 6 };
    HBRUSH mb = CreateSolidBrush(g_hover_btn == 2 ? CLR_TITLE_HOT : CLR_TITLE);
    FillRect(dc, &mr, mb);
    DeleteObject(mb);
    SetTextColor(dc, RGB(200, 210, 225));
    DrawTextW(dc, L"\u2014", -1, &mr, DT_CENTER | DT_VCENTER | DT_SINGLELINE);
    /* 关闭 */
    RECT cr = { client.right - 48, 6, client.right - 12, TITLEBAR_H - 6 };
    HBRUSH cb = CreateSolidBrush(g_hover_btn == 3 ? CLR_CLOSE_HOT : CLR_TITLE);
    FillRect(dc, &cr, cb);
    DeleteObject(cb);
    SetTextColor(dc, RGB(230, 240, 250));
    DrawTextW(dc, L"X", -1, &cr, DT_CENTER | DT_VCENTER | DT_SINGLELINE);
    /* 底线 */
    HPEN pen = CreatePen(PS_SOLID, 1, RGB(45, 62, 88));
    HGDIOBJ oldpen = SelectObject(dc, pen);
    MoveToEx(dc, 0, TITLEBAR_H - 1, NULL);
    LineTo(dc, client.right, TITLEBAR_H - 1);
    SelectObject(dc, oldpen);
    DeleteObject(pen);
}

static LRESULT CALLBACK wnd_proc(HWND hwnd, UINT msg, WPARAM wp, LPARAM lp) {
    switch (msg) {
    case WM_PAINT: {
        PAINTSTRUCT ps;
        HDC dc = BeginPaint(hwnd, &ps);
        draw_titlebar(dc);
        EndPaint(hwnd, &ps);
        return 0;
    }
    case WM_SIZE:
        resize_webview();
        return 0;
    case WM_MOUSEMOVE: {
        int x = GET_X_LPARAM(lp), y = GET_Y_LPARAM(lp);
        RECT client;
        GetClientRect(hwnd, &client);
        int nh = 0;
        if (y < TITLEBAR_H) {
            if (x >= client.right - 120 && x <= client.right - 88) nh = 1;
            else if (x >= client.right - 84 && x <= client.right - 52) nh = 2;
            else if (x >= client.right - 48 && x <= client.right - 12) nh = 3;
        }
        if (nh != g_hover_btn) {
            g_hover_btn = nh;
            InvalidateRect(hwnd, NULL, TRUE);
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
            InvalidateRect(hwnd, NULL, TRUE);
        }
        return 0;
    case WM_LBUTTONDOWN: {
        int x = GET_X_LPARAM(lp), y = GET_Y_LPARAM(lp);
        RECT client;
        GetClientRect(hwnd, &client);
        if (y < TITLEBAR_H) {
            if (x >= client.right - 48 && x <= client.right - 12) { PostMessage(hwnd, WM_CLOSE, 0, 0); return 0; }
            if (x >= client.right - 84 && x <= client.right - 52) { ShowWindow(hwnd, SW_MINIMIZE); return 0; }
            if (x >= client.right - 120 && x <= client.right - 88) {
                g_pinned = !g_pinned;
                SetWindowPos(hwnd, g_pinned ? HWND_TOPMOST : HWND_NOTOPMOST, 0, 0, 0, 0, SWP_NOMOVE | SWP_NOSIZE);
                InvalidateRect(hwnd, NULL, TRUE);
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
    return DefWindowProc(hwnd, msg, wp, lp);
}

/* ---------------- 入口 ---------------- */
int WINAPI WinMain(HINSTANCE hInst, HINSTANCE hPrev, LPSTR lpCmdLine, int nCmdShow) {
    (void)hPrev; (void)lpCmdLine;

    /* 1. 加载 WebView2Loader.dll */
    HMODULE loader = LoadLibraryA("WebView2Loader.dll");
    if (!loader) {
        MessageBoxW(NULL, L"\u65e0\u6cd5\u52a0\u8f7d WebView2Loader.dll\uff0c\u8bf7\u786e\u8ba4\u4e0e\u7a0b\u5e8f\u540c\u76ee\u5f55\u3002\n\n\u5982\u679c\u662f Windows 7/8\uff0c\u8bf7\u5148\u5b89\u88c5 WebView2 Runtime\uff1a\nhttps://developer.microsoft.com/microsoft-edge/webview2/",
                    L"Excel \u8ba1\u7b97\u5668", MB_OK | MB_ICONERROR);
        return 1;
    }
    g_create_env = (CreateEnvFn)GetProcAddress(loader, "CreateCoreWebView2EnvironmentWithOptions");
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

    /* 3. 创建无边框窗口（UNICODE 统一宽字符） */
    WNDCLASS wc = { 0 };
    wc.style = CS_HREDRAW | CS_VREDRAW;
    wc.lpfnWndProc = wnd_proc;
    wc.hInstance = hInst;
    wc.hCursor = LoadCursor(NULL, IDC_ARROW);
    wc.hbrBackground = (HBRUSH)GetStockObject(WHITE_BRUSH);
    wc.lpszClassName = L"ExcelCalcWv2";
    if (!RegisterClass(&wc)) {
        MessageBoxW(NULL, L"\u7a97\u53e3\u7c7b\u6ce8\u518c\u5931\u8d25\u3002", L"Excel \u8ba1\u7b97\u5668", MB_OK | MB_ICONERROR);
        return 1;
    }

    g_hwnd = CreateWindowExW(
        WS_EX_APPWINDOW,
        L"ExcelCalcWv2", L"Excel \u8ba1\u7b97\u5668",
        WS_POPUP,
        CW_USEDEFAULT, CW_USEDEFAULT, 1100, 720,
        NULL, NULL, hInst, NULL);
    if (!g_hwnd) {
        wchar_t err[128];
        DWORD code = GetLastError();
        swprintf(err, 128, L"\u7a97\u53e3\u521b\u5efa\u5931\u8d25\uff08\u9519\u8bef\u7801: %lu\uff09\u3002", (unsigned long)code);
        MessageBoxW(NULL, err, L"Excel \u8ba1\u7b97\u5668", MB_OK | MB_ICONERROR);
        return 1;
    }

    /* 4. 创建 WebView2 环境 */
    HANDLE env_done = CreateEvent(NULL, TRUE, FALSE, NULL);
    struct EnvHandler eh = { 0 };
    eh.vtbl = &env_vtbl;
    eh.refs = 1;
    eh.done = env_done;
    eh.hwnd = g_hwnd;
    g_env_handler = &eh;

    hr = g_create_env(NULL, NULL, (ICoreWebView2Environment **)&eh.env);
    if (hr == S_OK && eh.env) {
        /* 同步完成 */
        SetEvent(env_done);
    } else if (hr == E_PENDING || hr == S_OK) {
        /* 异步，等待回调（10 秒超时） */
        WaitForSingleObject(env_done, 10000);
    } else {
        MessageBoxW(NULL, L"WebView2 \u73af\u5883\u521b\u5efa\u5931\u8d25\uff0c\u8bf7\u786e\u8ba4\u5df2\u5b89\u88c5 WebView2 Runtime\u3002\n"
                    L"\u4e0b\u8f7d: https://developer.microsoft.com/microsoft-edge/webview2/",
                    L"Excel \u8ba1\u7b97\u5668", MB_OK | MB_ICONERROR);
        return 1;
    }

    if (!eh.env) {
        MessageBoxW(NULL, L"WebView2 Runtime \u4e0d\u53ef\u7528\uff0c\u8bf7\u5b89\u88c5\u540e\u91cd\u8bd5\u3002\n"
                    L"\u4e0b\u8f7d: https://developer.microsoft.com/microsoft-edge/webview2/",
                    L"Excel \u8ba1\u7b97\u5668", MB_OK | MB_ICONERROR);
        return 1;
    }

    /* 5. 创建控制器 */
    HANDLE ctrl_done = CreateEvent(NULL, TRUE, FALSE, NULL);
    struct CtrlHandler ch = { 0 };
    ch.vtbl = &ctrl_vtbl;
    ch.refs = 1;
    ch.done = ctrl_done;

    hr = eh.env->lpVtbl->CreateCoreWebView2Controller(eh.env, g_hwnd, (ICoreWebView2CreateCoreWebView2ControllerCompletedHandler *)&ch);
    if (FAILED(hr) && hr != E_PENDING) {
        MessageBoxW(NULL, L"WebView2 \u63a7\u5236\u5668\u521b\u5efa\u5931\u8d25\u3002", L"Excel \u8ba1\u7b97\u5668", MB_OK | MB_ICONERROR);
        return 1;
    }
    WaitForSingleObject(ctrl_done, 10000);

    if (!ch.ctrl) {
        MessageBoxW(NULL, L"WebView2 \u63a7\u5236\u5668\u521b\u5efa\u8d85\u65f6\u3002", L"Excel \u8ba1\u7b97\u5668", MB_OK | MB_ICONERROR);
        return 1;
    }
    g_controller = ch.ctrl;

    /* 6. 获取 webview 并加载本地页面 */
    hr = g_controller->lpVtbl->get_CoreWebView2(g_controller, &g_webview);
    if (FAILED(hr) || !g_webview) {
        MessageBoxW(NULL, L"\u83b7\u53d6 WebView2 \u5931\u8d25\u3002", L"Excel \u8ba1\u7b97\u5668", MB_OK | MB_ICONERROR);
        return 1;
    }

    /* 加载本地页面（file:// 协议，Luckysheet 全相对路径无跨域问题） */
    wchar_t page[MAX_PATH * 2];
    GetModuleFileNameW(NULL, page, MAX_PATH);
    wchar_t *slash = wcsrchr(page, L'\\');
    if (slash) *(slash + 1) = 0;
    wcscat(page, L"app\\index.html");
    g_webview->lpVtbl->Navigate(g_webview, page);

    /* 7. 显示 */
    ShowWindow(g_hwnd, nCmdShow);
    UpdateWindow(g_hwnd);
    resize_webview();

    MSG msg;
    while (GetMessage(&msg, NULL, 0, 0)) {
        TranslateMessage(&msg);
        DispatchMessage(&msg);
    }

    /* 清理 */
    if (g_webview) g_webview->lpVtbl->Release(g_webview);
    if (g_controller) g_controller->lpVtbl->Release(g_controller);
    if (eh.env) eh.env->lpVtbl->Release(eh.env);
    CoUninitialize();
    return 0;
}
