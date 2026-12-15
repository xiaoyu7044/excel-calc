/*
 * host.c — Excel 计算器 v4（贴任务栏的算式条 + 点击探出网格 + 结果自动复制）
 *
 * 形态：
 *   - 底边栏：用 SetParent 嵌进主屏任务栏（Shell_TrayWnd）内部，贴在通知区左侧；
 *     嵌不进去（无任务栏/竖向任务栏/SetParent 失败）时退回 AppBar 贴在任务栏正上方
 *   - 中间一行算式回车即算；结果自动复制到剪贴板，点结果/「复制」再复制
 *   - 点击底边栏弹出/收起 380x520 小网格（Luckysheet，WebView2）
 *   - 网格隐藏后闲置 5 分钟自动释放 WebView2，不占用内存
 *   - 托盘图标 + 菜单（显示/隐藏表格、开机启动、退出）；单实例常驻
 *
 * 编译（Linux 交叉编译）：
 *   x86_64-w64-mingw32-gcc -O2 -mwindows -D_WIN32_WINNT=0x0A00 \
 *     -I sdk/build/native/include host.c \
 *     -o ExcelCalc.exe -lgdi32 -luser32 -lole32 -loleaut32 -luuid -lshell32 -lm -static
 *
 * 分发结构：ExcelCalc.exe + WebView2Loader.dll + app/
 */
#define WIN32_LEAN_AND_MEAN
#define UNICODE
#define _UNICODE
#include <windows.h>
#include <windowsx.h>
#include <shellapi.h>
#include <wchar.h>
#include <wctype.h>
#include <stdio.h>
#include <stdlib.h>
#include <string.h>
#include <math.h>
#include "WebView2.h"

/* ---------------- 常量 ---------------- */
#define BAR_H 40
#define POP_W 380
#define POP_H 520
#define IDLE_RELEASE_MS (5 * 60 * 1000)
#define IDC_BAR_EDIT 101
#define IDC_BAR_RESULT 102

#define IDM_TOGGLE 3001
#define IDM_AUTOSTART 3003
#define IDM_EXIT 3004

#define WM_TRAY (WM_APP + 1)
#define WM_APPBAR (WM_APP + 2)
#define TIMER_TICK 1

/* 颜色 */
#define CLR_BAR      RGB(22, 34, 52)
#define CLR_BAR_EDIT RGB(32, 46, 68)
#define CLR_RESULT   RGB(120, 200, 255)
#define CLR_BORDER   RGB(58, 78, 110)
#define CLR_TEXT     RGB(200, 214, 235)
#define CLR_OK       RGB(120, 230, 150)

/* 底边栏各区域宽度（96dpi） */
#define RES_W 150
#define COPY_W 52
#define MENU_W 30
#define BAR_W 460 /* 嵌入任务栏时的逻辑宽度 */

/* ---------------- 全局 ---------------- */
static HINSTANCE g_hinst;
static HWND g_app; /* 隐藏的常驻消息窗（托盘/定时器/任务栏重建消息都挂在它上面） */
static HWND g_bar, g_panel;
static HWND g_edit, g_result;
static WNDPROC g_edit_old;
static HBRUSH g_br_bar, g_br_edit;
static int g_dpi = 96;
static int g_embedded = 0;         /* 1 = 已嵌进任务栏 */
static int g_overlay = 0;          /* 1 = 顶层置顶窗盖在任务栏条带上（Win11 XAML 任务栏用） */
static int g_appbar_registered = 0;
static HWND g_taskbar = NULL;       /* 嵌入/覆盖时的任务栏窗口（Shell_TrayWnd） */
static int g_panel_visible = 0;
static DWORD g_last_hide_tick = 0;
static DWORD g_copied_tick = 0;
static UINT g_taskbar_created = 0;
static NOTIFYICONDATAW g_nid;
static wchar_t g_last_result[96] = L"";
static wchar_t g_page[MAX_PATH * 2];

/* WebView2 */
typedef HRESULT (STDMETHODCALLTYPE *CreateEnvFn)(
    PCWSTR, PCWSTR, ICoreWebView2EnvironmentOptions *,
    ICoreWebView2CreateCoreWebView2EnvironmentCompletedHandler *);
static CreateEnvFn g_create_env = NULL;
static HMODULE g_loader = NULL;
static ICoreWebView2Environment *g_env = NULL;
static ICoreWebView2Controller *g_controller = NULL;
static ICoreWebView2 *g_webview = NULL;
static ICoreWebView2_19 *g_webview19 = NULL;
static int g_webview_busy = 0;

/* 前向声明 */
static void toggle_panel(void);
static void hide_panel(void);
static void show_menu(void);
static void panel_place(void);
static void appbar_dock(HWND hwnd);
static void bar_open(void);
static void bar_close(void);
void tray_add(void);

static int DP(int v) { return MulDiv(v, g_dpi, 96); }

/* ==================== 算式解析 ==================== */
/* ==== EXPR PARSER (START) ==== */
typedef struct { const wchar_t *s; int ok; } ExprParser;

static void xskip(ExprParser *p) { while (*p->s == L' ' || *p->s == L'\t') p->s++; }

static double xexpr(ExprParser *p);
static double xunary(ExprParser *p);
static double xpower(ExprParser *p);

static double xprimary(ExprParser *p) {
    xskip(p);
    if (*p->s == L'(') {
        p->s++;
        double v = xexpr(p);
        xskip(p);
        if (*p->s == L')') p->s++; else p->ok = 0;
        return v;
    }
    if (iswdigit((wint_t)*p->s) || *p->s == L'.') {
        wchar_t *end = NULL;
        double v = wcstod(p->s, &end);
        if (end == p->s) { p->ok = 0; return 0; }
        p->s = end;
        return v;
    }
    if (iswalpha((wint_t)*p->s)) {
        wchar_t name[16];
        int n = 0;
        while ((iswalpha((wint_t)*p->s) || iswdigit((wint_t)*p->s) || *p->s == L'_') && n < 15) {
            name[n++] = (wchar_t)towlower((wint_t)*p->s);
            p->s++;
        }
        name[n] = 0;
        if (!wcscmp(name, L"pi")) return 3.14159265358979323846;
        if (!wcscmp(name, L"e")) return 2.71828182845904523536;
        xskip(p);
        if (*p->s != L'(') { p->ok = 0; return 0; }
        p->s++;
        double a = xexpr(p);
        xskip(p);
        if (*p->s == L')') p->s++; else { p->ok = 0; return 0; }
        if (!wcscmp(name, L"sqrt")) return a < 0 ? (p->ok = 0, 0.0) : sqrt(a);
        if (!wcscmp(name, L"sin")) return sin(a);
        if (!wcscmp(name, L"cos")) return cos(a);
        if (!wcscmp(name, L"tan")) return tan(a);
        if (!wcscmp(name, L"sind")) return sin(a * 3.14159265358979323846 / 180.0);
        if (!wcscmp(name, L"cosd")) return cos(a * 3.14159265358979323846 / 180.0);
        if (!wcscmp(name, L"tand")) return tan(a * 3.14159265358979323846 / 180.0);
        if (!wcscmp(name, L"asin")) return asin(a);
        if (!wcscmp(name, L"acos")) return acos(a);
        if (!wcscmp(name, L"atan")) return atan(a);
        if (!wcscmp(name, L"abs")) return fabs(a);
        if (!wcscmp(name, L"ln")) return a > 0 ? log(a) : (p->ok = 0, 0.0);
        if (!wcscmp(name, L"log")) return a > 0 ? log10(a) : (p->ok = 0, 0.0);
        if (!wcscmp(name, L"log10")) return a > 0 ? log10(a) : (p->ok = 0, 0.0);
        if (!wcscmp(name, L"exp")) return exp(a);
        if (!wcscmp(name, L"floor")) return floor(a);
        if (!wcscmp(name, L"ceil")) return ceil(a);
        if (!wcscmp(name, L"round")) return floor(a + 0.5);
        p->ok = 0;
        return 0;
    }
    p->ok = 0;
    return 0;
}

static double xpower(ExprParser *p) {
    double b = xprimary(p);
    xskip(p);
    if (*p->s == L'^') {
        p->s++;
        double e = xunary(p);
        return pow(b, e);
    }
    return b;
}

static double xunary(ExprParser *p) {
    xskip(p);
    if (*p->s == L'-') { p->s++; return -xunary(p); }
    if (*p->s == L'+') { p->s++; return xunary(p); }
    return xpower(p);
}

static double xterm(ExprParser *p) {
    double v = xunary(p);
    for (;;) {
        xskip(p);
        if (*p->s == L'*') { p->s++; v *= xunary(p); }
        else if (*p->s == L'/') { p->s++; double d = xunary(p); if (d == 0) p->ok = 0; v /= d; }
        else if (*p->s == L'%') { p->s++; double d = xunary(p); if (d == 0) p->ok = 0; v = fmod(v, d); }
        else break;
    }
    return v;
}

static double xexpr(ExprParser *p) {
    double v = xterm(p);
    for (;;) {
        xskip(p);
        if (*p->s == L'+') { p->s++; v += xterm(p); }
        else if (*p->s == L'-') { p->s++; v -= xterm(p); }
        else break;
    }
    return v;
}

static int eval_expression(const wchar_t *in, double *out) {
    wchar_t buf[512];
    int n = 0;
    for (const wchar_t *s = in; *s && n < 510; s++) {
        wchar_t c = *s;
        if (c == L'\u00d7' || c == L'\u2217') c = L'*';
        else if (c == L'\u00f7') c = L'/';
        else if (c == L'\uff08') c = L'(';
        else if (c == L'\uff09') c = L')';
        else if (c == L'\uff0b') c = L'+';
        else if (c == L'\uff0d' || c == L'\u2212') c = L'-';
        else if (c == L'\u3000') c = L' ';
        else if (c == L'=') continue;
        buf[n++] = c;
    }
    buf[n] = 0;
    ExprParser p = { buf, 1 };
    double v = xexpr(&p);
    xskip(&p);
    if (!p.ok || *p.s) return 0;
    if (!isfinite(v)) return 0;
    if (v == 0) v = 0; /* 去掉 -0 */
    *out = v;
    return 1;
}
/* ==== EXPR PARSER (END) ==== */

/* ==================== 路径 / 自启 ==================== */
static void init_paths(void) {
    wchar_t exe[MAX_PATH * 2];
    GetModuleFileNameW(NULL, exe, MAX_PATH * 2);
    exe[MAX_PATH * 2 - 1] = 0;
    wchar_t dir[MAX_PATH * 2];
    wcsncpy(dir, exe, MAX_PATH * 2 - 1);
    dir[MAX_PATH * 2 - 1] = 0;
    wchar_t *slash = wcsrchr(dir, L'\\');
    if (slash) *(slash + 1) = 0;
    swprintf(g_page, MAX_PATH * 2, L"%lsapp\\index.html", dir);
}

static int autostart_get(void) {
    HKEY k;
    if (RegOpenKeyExW(HKEY_CURRENT_USER, L"Software\\Microsoft\\Windows\\CurrentVersion\\Run",
                      0, KEY_READ, &k) != ERROR_SUCCESS)
        return 0;
    LONG r = RegQueryValueExW(k, L"ExcelCalc", NULL, NULL, NULL, NULL);
    RegCloseKey(k);
    return r == ERROR_SUCCESS;
}

static void autostart_set(int on) {
    HKEY k;
    if (RegOpenKeyExW(HKEY_CURRENT_USER, L"Software\\Microsoft\\Windows\\CurrentVersion\\Run",
                      0, KEY_SET_VALUE, &k) != ERROR_SUCCESS)
        return;
    if (on) {
        wchar_t exe[MAX_PATH * 2];
        GetModuleFileNameW(NULL, exe, MAX_PATH * 2);
        wchar_t cmd[MAX_PATH * 2 + 4];
        swprintf(cmd, MAX_PATH * 2 + 4, L"\"%ls\"", exe);
        RegSetValueExW(k, L"ExcelCalc", 0, REG_SZ, (const BYTE *)cmd,
                       (DWORD)((wcslen(cmd) + 1) * sizeof(wchar_t)));
    } else {
        RegDeleteValueW(k, L"ExcelCalc");
    }
    RegCloseKey(k);
}

/* ==================== WebView2 宿主 ==================== */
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
static const void *env_vtbl[4] = { (const void *)env_qry, (const void *)env_add,
                                   (const void *)env_rel, (const void *)env_invoke };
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
static const void *ctrl_vtbl[4] = { (const void *)ctrl_qry, (const void *)ctrl_add,
                                    (const void *)ctrl_rel, (const void *)ctrl_invoke };
static HRESULT STDMETHODCALLTYPE ctrl_qry(struct CtrlHandler *s, REFIID iid, void **out) {
    static const GUID IID_IU = { 0, 0, 0, { 0xC0, 0, 0, 0, 0, 0, 0, 0x46 } };
    if (!out) return E_POINTER;
    if (memcmp(iid, &IID_IU, sizeof(GUID)) == 0) { *out = s; ctrl_add(s); return S_OK; }
    *out = NULL;
    return E_NOINTERFACE;
}

/* 等待异步回调（必须泵消息，否则 STA 回调永远不到） */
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
                DispatchMessageW(&msg);
            }
        } else {
            return FALSE;
        }
    }
}

static void resize_webview(void) {
    if (!g_controller || !g_panel) return;
    RECT rc;
    GetClientRect(g_panel, &rc);
    RECT bounds = { 1, 1, rc.right - 1, rc.bottom - 1 };
    g_controller->lpVtbl->put_Bounds(g_controller, bounds);
}

static void set_mem_level(int low) {
    if (!g_webview19) return;
    g_webview19->lpVtbl->put_MemoryUsageTargetLevel(g_webview19,
        low ? COREWEBVIEW2_MEMORY_USAGE_TARGET_LEVEL_LOW
            : COREWEBVIEW2_MEMORY_USAGE_TARGET_LEVEL_NORMAL);
}

static void release_webview(void) {
    if (g_webview19) { g_webview19->lpVtbl->Release(g_webview19); g_webview19 = NULL; }
    if (g_webview) { g_webview->lpVtbl->Release(g_webview); g_webview = NULL; }
    if (g_controller) {
        g_controller->lpVtbl->Close(g_controller);
        g_controller->lpVtbl->Release(g_controller);
        g_controller = NULL;
    }
}

static int ensure_webview(void) {
    if (g_controller) return 1;
    if (g_webview_busy) return 0;
    g_webview_busy = 1;
    int ok = 0;

    if (!g_loader) g_loader = LoadLibraryW(L"WebView2Loader.dll");
    if (!g_loader) {
        MessageBoxW(g_bar, L"\u65e0\u6cd5\u52a0\u8f7d WebView2Loader.dll\uff0c\u8bf7\u786e\u8ba4\u4e0e\u7a0b\u5e8f\u540c\u76ee\u5f55\u3002\n"
                    L"\u5982\u679c\u662f Windows 7/8\uff0c\u8bf7\u5148\u5b89\u88c5 WebView2 Runtime\u3002",
                    L"Excel \u8ba1\u7b97\u5668", MB_OK | MB_ICONERROR);
        goto out;
    }
    if (!g_create_env)
        g_create_env = (CreateEnvFn)(void *)GetProcAddress(g_loader, "CreateCoreWebView2EnvironmentWithOptions");
    if (!g_create_env) {
        MessageBoxW(g_bar, L"WebView2Loader.dll \u7248\u672c\u4e0d\u5339\u914d\u3002", L"Excel \u8ba1\u7b97\u5668", MB_OK | MB_ICONERROR);
        goto out;
    }
    if (GetFileAttributesW(g_page) == INVALID_FILE_ATTRIBUTES) {
        MessageBoxW(g_bar, L"\u627e\u4e0d\u5230 app\\index.html\uff0c\u8bf7\u786e\u8ba4 ExcelCalc.exe \u540c\u76ee\u5f55\u4e0b\u6709 app \u6587\u4ef6\u5939\u3002",
                    L"Excel \u8ba1\u7b97\u5668", MB_OK | MB_ICONERROR);
        goto out;
    }

    if (!g_env) {
        HANDLE env_done = CreateEventW(NULL, TRUE, FALSE, NULL);
        struct EnvHandler *eh = (struct EnvHandler *)calloc(1, sizeof(*eh));
        if (!env_done || !eh) goto out;
        eh->vtbl = (const void **)env_vtbl;
        eh->refs = 1;
        eh->done = env_done;
        wchar_t udir[MAX_PATH * 2];
        wchar_t la[MAX_PATH] = { 0 };
        if (GetEnvironmentVariableW(L"LOCALAPPDATA", la, MAX_PATH)) {
            swprintf(udir, MAX_PATH * 2, L"%ls\\ExcelCalc", la);
            CreateDirectoryW(udir, NULL);
            swprintf(udir, MAX_PATH * 2, L"%ls\\ExcelCalc\\WebView2", la);
            CreateDirectoryW(udir, NULL);
        } else {
            swprintf(udir, MAX_PATH * 2, L"%ls", g_page);
            wchar_t *sl = wcsrchr(udir, L'\\');
            if (sl) sl[1] = 0;
            wcsncat(udir, L"WebView2", MAX_PATH * 2 - wcslen(udir) - 1);
        }
        HRESULT hr = g_create_env(NULL, udir, NULL,
                                  (ICoreWebView2CreateCoreWebView2EnvironmentCompletedHandler *)eh);
        if (FAILED(hr)) {
            MessageBoxW(g_bar, L"WebView2 \u73af\u5883\u521b\u5efa\u5931\u8d25\u3002", L"Excel \u8ba1\u7b97\u5668", MB_OK | MB_ICONERROR);
            goto out;
        }
        if (!pump_until(env_done, 15000) || !eh->env) {
            MessageBoxW(g_bar, L"WebView2 Runtime \u4e0d\u53ef\u7528\u6216\u8d85\u65f6\u3002\n"
                        L"\u8bf7\u5b89\u88c5 WebView2 Runtime \u540e\u91cd\u8bd5\uff1a\n"
                        L"https://developer.microsoft.com/microsoft-edge/webview2/",
                        L"Excel \u8ba1\u7b97\u5668", MB_OK | MB_ICONERROR);
            goto out;
        }
        g_env = eh->env;
    }

    {
        HANDLE ctrl_done = CreateEventW(NULL, TRUE, FALSE, NULL);
        struct CtrlHandler *ch = (struct CtrlHandler *)calloc(1, sizeof(*ch));
        if (!ctrl_done || !ch) goto out;
        ch->vtbl = (const void **)ctrl_vtbl;
        ch->refs = 1;
        ch->done = ctrl_done;
        HRESULT hr = g_env->lpVtbl->CreateCoreWebView2Controller(
            g_env, g_panel, (ICoreWebView2CreateCoreWebView2ControllerCompletedHandler *)ch);
        if (FAILED(hr) && hr != E_PENDING) {
            MessageBoxW(g_bar, L"WebView2 \u63a7\u5236\u5668\u521b\u5efa\u5931\u8d25\u3002", L"Excel \u8ba1\u7b97\u5668", MB_OK | MB_ICONERROR);
            goto out;
        }
        if (!pump_until(ctrl_done, 15000) || !ch->ctrl) {
            MessageBoxW(g_bar, L"WebView2 \u63a7\u5236\u5668\u521b\u5efa\u8d85\u65f6\u3002", L"Excel \u8ba1\u7b97\u5668", MB_OK | MB_ICONERROR);
            goto out;
        }
        g_controller = ch->ctrl;
    }

    g_controller->lpVtbl->put_IsVisible(g_controller, TRUE);
    if (FAILED(g_controller->lpVtbl->get_CoreWebView2(g_controller, &g_webview)) || !g_webview) goto out;
    if (SUCCEEDED(g_webview->lpVtbl->QueryInterface(g_webview, &IID_ICoreWebView2_19, (void **)&g_webview19)) && g_webview19)
        set_mem_level(0);
    else
        g_webview19 = NULL;
    g_webview->lpVtbl->Navigate(g_webview, g_page);
    resize_webview();
    ok = 1;

out:
    g_webview_busy = 0;
    return ok;
}

/* ==================== 剪贴板 ==================== */
static void copy_to_clipboard(HWND h, const wchar_t *s) {
    if (!s || !s[0]) return;
    if (!OpenClipboard(h)) return;
    EmptyClipboard();
    size_t bytes = (wcslen(s) + 1) * sizeof(wchar_t);
    HGLOBAL mem = GlobalAlloc(GMEM_MOVEABLE, bytes);
    if (mem) {
        void *p = GlobalLock(mem);
        if (p) {
            memcpy(p, s, bytes);
            GlobalUnlock(mem);
            if (!SetClipboardData(CF_UNICODETEXT, mem)) GlobalFree(mem);
        } else {
            GlobalFree(mem);
        }
    }
    CloseClipboard();
}

/* ==================== 底边栏（AppBar） ==================== */
static void bar_geom(int w, int *edit_x, int *edit_w, int *res_x) {
    *edit_x = DP(8);
    int res_w = DP(RES_W);
    int copy_w = DP(COPY_W);
    int menu_w = DP(MENU_W);
    *res_x = w - menu_w - copy_w - DP(4) - res_w;
    *edit_w = *res_x - DP(6) - *edit_x;
    if (*edit_w < DP(80)) *edit_w = DP(80);
}

static void bar_layout(void) {
    if (!g_bar || !g_edit || !g_result) return;
    RECT rc;
    GetClientRect(g_bar, &rc);
    int w = rc.right, h = rc.bottom;
    int edit_x, edit_w, res_x;
    bar_geom(w, &edit_x, &edit_w, &res_x);
    MoveWindow(g_edit, edit_x, DP(7), edit_w, h - DP(14), TRUE);
    MoveWindow(g_result, res_x, DP(8), DP(RES_W), h - DP(16), TRUE);
}

/* AppBar：贴住主屏底边（任务栏那一侧），Windows 会自动把它排在任务栏上方并让出工作区 */
static void appbar_dock(HWND hwnd) {
    POINT origin = { 0, 0 };
    HMONITOR mon = MonitorFromPoint(origin, MONITOR_DEFAULTTOPRIMARY);
    MONITORINFO mi;
    mi.cbSize = sizeof(mi);
    if (!GetMonitorInfoW(mon, &mi)) return;

    APPBARDATA abd;
    memset(&abd, 0, sizeof(abd));
    abd.cbSize = sizeof(abd);
    abd.hWnd = hwnd;
    abd.uEdge = ABE_BOTTOM;
    abd.rc.left = mi.rcMonitor.left;
    abd.rc.right = mi.rcMonitor.right;
    abd.rc.bottom = mi.rcMonitor.bottom;
    abd.rc.top = abd.rc.bottom - DP(BAR_H);

    SHAppBarMessage(ABM_QUERYPOS, &abd);
    abd.rc.top = abd.rc.bottom - DP(BAR_H); /* 固定高度，贴在被任务栏让出的底边上方 */
    SHAppBarMessage(ABM_SETPOS, &abd);

    MoveWindow(hwnd, abd.rc.left, abd.rc.top,
               abd.rc.right - abd.rc.left, abd.rc.bottom - abd.rc.top, TRUE);
}

/* 嵌入任务栏：把底边栏变成 Shell_TrayWnd 的子窗口，贴在通知区左侧（TrafficMonitor 同款做法）。
 * 返回 1 成功（g_embedded=1），0 失败（调用方退回 AppBar）。 */
static int taskbar_try_embed(HWND hwnd) {
    HWND tb = FindWindowW(L"Shell_TrayWnd", NULL);
    if (!tb) return 0;
    RECT tr;
    if (!GetWindowRect(tb, &tr)) return 0;
    int tw = tr.right - tr.left, th = tr.bottom - tr.top;
    if (tw <= th) return 0; /* 竖向任务栏不嵌入 */

    RECT cr;
    GetClientRect(tb, &cr);
    int right_limit = cr.right - DP(6);
    HWND tray = FindWindowExW(tb, NULL, L"TrayNotifyWnd", NULL);
    if (tray) {
        RECT nr;
        if (GetWindowRect(tray, &nr)) {
            POINT p = { nr.left, 0 };
            ScreenToClient(tb, &p);
            right_limit = p.x - DP(6);
        }
    }
    int w = DP(BAR_W);
    if (right_limit - DP(4) < w) w = right_limit - DP(4);
    if (w < DP(200)) return 0; /* 横向放不下 */

    LONG_PTR st = GetWindowLongPtrW(hwnd, GWL_STYLE);
    st = (st & ~WS_POPUP) | WS_CHILD | WS_CLIPSIBLINGS;
    SetWindowLongPtrW(hwnd, GWL_STYLE, st);
    SetParent(hwnd, tb);
    if (GetParent(hwnd) != tb) {
        /* SetParent 失败：还原为顶层窗口，让调用方走 AppBar 兜底 */
        st = (st & ~WS_CHILD) | WS_POPUP;
        SetWindowLongPtrW(hwnd, GWL_STYLE, st);
        return 0;
    }
    g_embedded = 1;
    g_taskbar = tb;
    int x = right_limit - w;
    if (x < 0) x = 0;
    MoveWindow(hwnd, x, 0, w, cr.bottom, TRUE);
    return 1;
}

/* Win11 的任务栏内容是 XAML（DirectComposition）合成的：Shell_TrayWnd 的子窗口会被
 * DesktopWindowContentBridge 盖住（SetParent 嵌进去在真机上完全看不见），只能改用顶层置顶窗覆盖。 */
static int taskbar_is_xaml(HWND tb) {
    return FindWindowExW(tb, NULL, L"Windows.UI.Composition.DesktopWindowContentBridge", NULL) != NULL;
}

/* 计算覆盖层在屏幕坐标里的位置：
 * 优先放左侧——右缘贴「开始」按钮左侧（居中任务栏时左侧空白区），
 * 否则退回通知区左侧（右缘贴 TrayNotifyWnd）。竖向居中、高 = 任务栏高 − 6px */
static int overlay_rect(HWND tb, RECT *out) {
    RECT tr;
    if (!GetWindowRect(tb, &tr)) return 0;
    int tw = tr.right - tr.left, th = tr.bottom - tr.top;
    if (tw <= th) return 0; /* 竖向任务栏不覆盖 */
    int w = DP(BAR_W);
    int right_limit = 0;
    int left_bound = tr.left + DP(8);

    /* 左侧：用「开始」按钮定位（Win11 开始按钮是 Shell_TrayWnd 的 Start 子窗） */
    RECT sr;
    HWND st = FindWindowExW(tb, NULL, L"Start", NULL);
    if (st && GetWindowRect(st, &sr) && sr.right > sr.left) {
        int start_left = sr.left - DP(12);
        int lb = tr.left + DP(190); /* 给任务栏最左的天气/组件留出位置 */
        if (start_left - lb >= DP(200)) {
            right_limit = start_left;
            left_bound = lb;
        }
    }
    if (!right_limit) {
        /* 右侧：贴通知区左侧 */
        right_limit = tr.right - DP(6);
        RECT nr;
        HWND tray = FindWindowExW(tb, NULL, L"TrayNotifyWnd", NULL);
        if (tray && GetWindowRect(tray, &nr)) right_limit = nr.left - DP(6);
    }
    int avail = right_limit - left_bound;
    if (avail < w) w = avail;
    if (w < DP(200)) return 0;
    out->left = right_limit - w;
    out->right = right_limit;
    out->top = tr.top + DP(3);
    out->bottom = tr.bottom - DP(3);
    return 1;
}

static int foreground_is_fullscreen(void) {
    HWND fg = GetForegroundWindow();
    if (!fg || fg == g_bar) return 0;
    wchar_t cls[64] = L"";
    GetClassNameW(fg, cls, 64);
    if (!wcscmp(cls, L"Progman") || !wcscmp(cls, L"WorkerW") ||
        !wcscmp(cls, L"Shell_TrayWnd") || !wcscmp(cls, L"Shell_SecondaryTrayWnd"))
        return 0;
    RECT r;
    if (!GetWindowRect(fg, &r)) return 0;
    HMONITOR mon = MonitorFromWindow(fg, MONITOR_DEFAULTTONEAREST);
    MONITORINFO mi;
    mi.cbSize = sizeof(mi);
    if (!GetMonitorInfoW(mon, &mi)) return 0;
    return r.left <= mi.rcMonitor.left && r.top <= mi.rcMonitor.top &&
           r.right >= mi.rcMonitor.right && r.bottom >= mi.rcMonitor.bottom;
}

/* 每 300ms 跟着任务栏走：位置/显隐（任务栏自动隐藏）、全屏程序时让位 */
static void overlay_update(void) {
    if (!g_overlay || !g_bar) return;
    HWND tb = FindWindowW(L"Shell_TrayWnd", NULL);
    RECT want;
    int want_show = 0;
    if (tb && overlay_rect(tb, &want)) {
        RECT tr, inter;
        if (GetWindowRect(tb, &tr) && IntersectRect(&inter, &tr, &want)) {
            HMONITOR mon = MonitorFromRect(&tr, MONITOR_DEFAULTTONEAREST);
            MONITORINFO mi;
            mi.cbSize = sizeof(mi);
            int vis = IsWindowVisible(tb) && GetMonitorInfoW(mon, &mi) &&
                      (inter.bottom - inter.top) >= DP(12);
            want_show = vis && !foreground_is_fullscreen();
        }
    }
    if (want_show) {
        RECT cur;
        int same = GetWindowRect(g_bar, &cur) &&
                   cur.left == want.left && cur.top == want.top &&
                   cur.right == want.right && cur.bottom == want.bottom;
        /* 自愈：若条的中心点被别的顶层窗（任务栏自己等）盖住，重新置顶 */
        POINT c = { (want.left + want.right) / 2, (want.top + want.bottom) / 2 };
        HWND under = WindowFromPoint(c);
        int covered = under && under != g_bar && !IsChild(g_bar, under);
        if (!same || !IsWindowVisible(g_bar) || covered)
            SetWindowPos(g_bar, HWND_TOPMOST, want.left, want.top,
                         want.right - want.left, want.bottom - want.top,
                         SWP_NOACTIVATE | SWP_SHOWWINDOW);
    } else if (IsWindowVisible(g_bar)) {
        ShowWindow(g_bar, SW_HIDE);
    }
}

static void bar_attach(void) {
    if (!g_bar) return;
    HWND tb = FindWindowW(L"Shell_TrayWnd", NULL);
    if (tb) {
        if (!taskbar_is_xaml(tb) && taskbar_try_embed(g_bar)) return;
        RECT want;
        if (overlay_rect(tb, &want)) {
            g_overlay = 1;
            g_taskbar = tb;
            SetWindowPos(g_bar, HWND_TOPMOST, want.left, want.top,
                         want.right - want.left, want.bottom - want.top,
                         SWP_NOACTIVATE | SWP_SHOWWINDOW);
            return;
        }
    }
    APPBARDATA abd;
    memset(&abd, 0, sizeof(abd));
    abd.cbSize = sizeof(abd);
    abd.hWnd = g_bar;
    abd.uCallbackMessage = WM_APPBAR;
    SHAppBarMessage(ABM_NEW, &abd);
    g_appbar_registered = 1;
    appbar_dock(g_bar);
}

static void bar_close(void) {
    if (!g_bar) return;
    if (g_appbar_registered) {
        APPBARDATA abd;
        memset(&abd, 0, sizeof(abd));
        abd.cbSize = sizeof(abd);
        abd.hWnd = g_bar;
        SHAppBarMessage(ABM_REMOVE, &abd);
    }
    HWND b = g_bar;
    g_bar = NULL;
    g_edit = NULL;
    g_result = NULL;
    g_embedded = 0;
    g_overlay = 0;
    g_taskbar = NULL;
    g_appbar_registered = 0;
    DestroyWindow(b);
}

static void bar_open(void) {
    if (g_bar) return;
    g_bar = CreateWindowExW(WS_EX_TOOLWINDOW, L"ExcelCalcBar", L"Excel \u8ba1\u7b97\u5668",
                            WS_POPUP, 0, 0, DP(BAR_W), DP(BAR_H), NULL, NULL, g_hinst, NULL);
    if (!g_bar) return;
    bar_attach();
    ShowWindow(g_bar, SW_SHOWNOACTIVATE);
}

static void do_copy(void) {
    if (!g_last_result[0]) return;
    copy_to_clipboard(g_bar, g_last_result);
    g_copied_tick = GetTickCount();
    InvalidateRect(g_bar, NULL, FALSE);
}

static void do_eval(void) {
    if (!g_edit || !g_result) return;
    wchar_t in[512];
    GetWindowTextW(g_edit, in, 512);
    if (!in[0]) {
        g_last_result[0] = 0;
        SetWindowTextW(g_result, L"");
        return;
    }
    double v;
    if (eval_expression(in, &v)) {
        wchar_t out[96];
        swprintf(out, 96, L"= %.10g", v);
        SetWindowTextW(g_result, out);
        swprintf(g_last_result, 96, L"%.10g", v);
        do_copy(); /* 回车即复制结果 */
        SendMessageW(g_edit, EM_SETSEL, 0, -1); /* 选中算式，直接输入下一个数即替换 */
    } else {
        g_last_result[0] = 0;
        SetWindowTextW(g_result, L"= \u9519\u8bef");
    }
}

static LRESULT CALLBACK edit_proc(HWND h, UINT msg, WPARAM wp, LPARAM lp) {
    if (msg == WM_KEYDOWN && wp == VK_RETURN) { do_eval(); return 0; }
    if (msg == WM_KEYDOWN && wp == VK_ESCAPE) { hide_panel(); return 0; }
    if (msg == WM_CHAR && (wp == L'\r' || wp == L'\n' || wp == 27)) return 0;
    return CallWindowProcW(g_edit_old, h, msg, wp, lp);
}

static void bar_paint(HDC dc, int w, int h) {
    RECT rc = { 0, 0, w, h };
    FillRect(dc, &rc, g_br_bar);
    SetBkMode(dc, TRANSPARENT);

    HFONT f = CreateFontW(-DP(14), 0, 0, 0, FW_NORMAL, 0, 0, 0, DEFAULT_CHARSET,
                          0, 0, CLEARTYPE_QUALITY, 0, L"Microsoft YaHei");
    HGDIOBJ old = SelectObject(dc, f);

    int copy_w = DP(COPY_W);
    int menu_w = DP(MENU_W);
    int copy_x = w - menu_w - copy_w;
    int copied = g_copied_tick && (GetTickCount() - g_copied_tick < 1200);

    /* 复制按钮 */
    SetTextColor(dc, copied ? CLR_OK : CLR_TEXT);
    RECT cr = { copy_x, 0, copy_x + copy_w, h };
    DrawTextW(dc, copied ? L"\u5df2\u590d\u5236" : L"\u590d\u5236", -1, &cr,
              DT_CENTER | DT_VCENTER | DT_SINGLELINE);

    /* 右侧 ≡ */
    SetTextColor(dc, CLR_TEXT);
    RECT mr = { w - menu_w, 0, w, h };
    DrawTextW(dc, L"\u2261", -1, &mr, DT_CENTER | DT_VCENTER | DT_SINGLELINE);

    SelectObject(dc, old);
    DeleteObject(f);

    /* 边框 */
    HPEN pen = CreatePen(PS_SOLID, 1, CLR_BORDER);
    HGDIOBJ oldpen = SelectObject(dc, pen);
    HGDIOBJ oldbr = SelectObject(dc, GetStockObject(NULL_BRUSH));
    Rectangle(dc, 0, 0, w, h);
    SelectObject(dc, oldpen);
    SelectObject(dc, oldbr);
    DeleteObject(pen);
}

static LRESULT CALLBACK bar_proc(HWND hwnd, UINT msg, WPARAM wp, LPARAM lp) {
    switch (msg) {
    case WM_CREATE: {
        g_edit = CreateWindowExW(0, L"EDIT", L"", WS_CHILD | WS_VISIBLE | ES_AUTOHSCROLL | ES_LEFT,
                                 0, 0, 10, 10, hwnd, (HMENU)IDC_BAR_EDIT, g_hinst, NULL);
        SendMessageW(g_edit, WM_SETFONT, (WPARAM)GetStockObject(DEFAULT_GUI_FONT), TRUE);
        g_edit_old = (WNDPROC)SetWindowLongPtrW(g_edit, GWLP_WNDPROC, (LONG_PTR)edit_proc);
        g_result = CreateWindowExW(0, L"STATIC", L"", WS_CHILD | WS_VISIBLE | SS_RIGHT | SS_CENTERIMAGE,
                                   0, 0, 10, 10, hwnd, (HMENU)IDC_BAR_RESULT, g_hinst, NULL);
        SendMessageW(g_result, WM_SETFONT, (WPARAM)GetStockObject(DEFAULT_GUI_FONT), TRUE);
        return 0;
    }
    case WM_SIZE:
        bar_layout();
        return 0;
    case WM_PAINT: {
        PAINTSTRUCT ps;
        HDC dc = BeginPaint(hwnd, &ps);
        RECT rc;
        GetClientRect(hwnd, &rc);
        bar_paint(dc, rc.right, rc.bottom);
        EndPaint(hwnd, &ps);
        return 0;
    }
    case WM_CTLCOLOREDIT: {
        HDC dc = (HDC)wp;
        SetTextColor(dc, RGB(240, 246, 255));
        SetBkColor(dc, CLR_BAR_EDIT);
        return (LRESULT)g_br_edit;
    }
    case WM_CTLCOLORSTATIC: {
        HDC dc = (HDC)wp;
        SetTextColor(dc, CLR_RESULT);
        SetBkColor(dc, CLR_BAR);
        return (LRESULT)g_br_bar;
    }
    case WM_LBUTTONDOWN: {
        int x = GET_X_LPARAM(lp);
        RECT rc;
        GetClientRect(hwnd, &rc);
        int edit_x, edit_w, res_x;
        bar_geom(rc.right, &edit_x, &edit_w, &res_x);
        int copy_x = rc.right - DP(MENU_W) - DP(COPY_W);
        if (x >= rc.right - DP(MENU_W)) {
            show_menu();
        } else if (x >= copy_x) {
            do_copy();
        } else if (x >= res_x) {
            do_copy(); /* 点结果也复制 */
        } else {
            toggle_panel(); /* 点底边栏空白处开合网格 */
        }
        return 0;
    }
    case WM_DESTROY: {
        /* 底边栏窗口可被销毁重建（explorer 重启会连带销毁子窗口），常驻逻辑在 g_app */
        if (hwnd == g_bar) {
            g_bar = NULL;
            g_edit = NULL;
            g_result = NULL;
            g_embedded = 0;
            g_overlay = 0;
            g_taskbar = NULL;
            g_appbar_registered = 0;
        }
        return 0;
    }
    }
    return DefWindowProcW(hwnd, msg, wp, lp);
}

/* ==================== 常驻消息窗（托盘 / 定时器 / AppBar 回调 / 任务栏重建） ==================== */
static LRESULT CALLBACK app_proc(HWND hwnd, UINT msg, WPARAM wp, LPARAM lp) {
    if (msg == WM_APPBAR) {
        if (wp == ABN_POSCHANGED && g_bar && !g_embedded) {
            appbar_dock(g_bar);
            if (g_panel_visible) panel_place();
        }
        return 0;
    }
    if (g_taskbar_created && msg == g_taskbar_created) {
        /* explorer 重启后任务栏窗口重建：旧底边栏已随之销毁，这里重新挂上 */
        bar_close();
        bar_open();
        tray_add();
        return 0;
    }
    switch (msg) {
    case WM_TRAY:
        if (LOWORD(lp) == WM_LBUTTONUP) toggle_panel();
        else if (LOWORD(lp) == WM_RBUTTONUP) show_menu();
        return 0;
    case WM_TIMER:
        if (wp == TIMER_TICK) {
            if (g_copied_tick && GetTickCount() - g_copied_tick >= 1200) {
                g_copied_tick = 0;
                if (g_bar) InvalidateRect(g_bar, NULL, FALSE);
            }
            if (g_overlay) overlay_update();
            if (g_panel_visible) {
                HWND fg = GetForegroundWindow();
                if (fg && IsChild(g_taskbar, fg)) {
                    /* 点在任务栏上：点在我们条内则保留，点任务栏别处则收起 */
                    POINT pt;
                    RECT br;
                    GetCursorPos(&pt);
                    if (g_bar && GetWindowRect(g_bar, &br) && PtInRect(&br, pt)) fg = g_panel;
                }
                if (fg && fg != g_panel && fg != g_bar && !IsChild(g_panel, fg))
                    hide_panel();
            } else if (g_controller && g_last_hide_tick &&
                       GetTickCount() - g_last_hide_tick >= (DWORD)IDLE_RELEASE_MS) {
                release_webview();
            }
            return 0;
        }
        break;
    case WM_DESTROY: {
        KillTimer(hwnd, TIMER_TICK);
        if (g_appbar_registered && g_bar) {
            APPBARDATA abd;
            memset(&abd, 0, sizeof(abd));
            abd.cbSize = sizeof(abd);
            abd.hWnd = g_bar;
            SHAppBarMessage(ABM_REMOVE, &abd);
            g_appbar_registered = 0;
        }
        bar_close();
        if (g_nid.hWnd) {
            Shell_NotifyIconW(NIM_DELETE, &g_nid);
            g_nid.hWnd = NULL;
        }
        release_webview();
        if (g_env) { g_env->lpVtbl->Release(g_env); g_env = NULL; }
        if (g_panel) { DestroyWindow(g_panel); g_panel = NULL; }
        PostQuitMessage(0);
        return 0;
    }
    }
    return DefWindowProcW(hwnd, msg, wp, lp);
}

/* ==================== 弹出面板 ==================== */
static void panel_place(void) {
    if (!g_panel || !g_bar) return;
    RECT br;
    GetWindowRect(g_bar, &br);
    int pw = DP(POP_W), ph = DP(POP_H);
    HMONITOR mon = MonitorFromWindow(g_bar, MONITOR_DEFAULTTONEAREST);
    MONITORINFO mi;
    mi.cbSize = sizeof(mi);
    GetMonitorInfoW(mon, &mi);
    int x = (br.left + br.right) / 2 - pw / 2;
    int y = br.top - ph - DP(8);
    if (y < mi.rcWork.top + DP(4)) y = br.bottom + DP(8);
    if (x < mi.rcWork.left + DP(4)) x = mi.rcWork.left + DP(4);
    if (x + pw > mi.rcWork.right - DP(4)) x = mi.rcWork.right - DP(4) - pw;
    SetWindowPos(g_panel, HWND_TOPMOST, x, y, pw, ph, SWP_NOACTIVATE);
}

static void hide_panel(void) {
    if (!g_panel || !IsWindowVisible(g_panel)) return;
    ShowWindow(g_panel, SW_HIDE);
    g_panel_visible = 0;
    g_last_hide_tick = GetTickCount();
    set_mem_level(1);
}

static void show_panel(void) {
    if (!g_panel) return;
    if (!ensure_webview()) return;
    panel_place();
    ShowWindow(g_panel, SW_SHOW);
    SetForegroundWindow(g_panel);
    if (g_controller)
        g_controller->lpVtbl->MoveFocus(g_controller, COREWEBVIEW2_MOVE_FOCUS_REASON_PROGRAMMATIC);
    g_panel_visible = 1;
    set_mem_level(0);
}

static void toggle_panel(void) {
    if (g_panel_visible) hide_panel(); else show_panel();
}

static LRESULT CALLBACK panel_proc(HWND hwnd, UINT msg, WPARAM wp, LPARAM lp) {
    switch (msg) {
    case WM_ERASEBKGND:
        return 1;
    case WM_PAINT: {
        PAINTSTRUCT ps;
        HDC dc = BeginPaint(hwnd, &ps);
        RECT rc;
        GetClientRect(hwnd, &rc);
        HBRUSH b = CreateSolidBrush(RGB(255, 255, 255));
        FillRect(dc, &rc, b);
        DeleteObject(b);
        HPEN pen = CreatePen(PS_SOLID, 1, RGB(150, 165, 190));
        HGDIOBJ op = SelectObject(dc, pen);
        HGDIOBJ ob = SelectObject(dc, GetStockObject(NULL_BRUSH));
        Rectangle(dc, 0, 0, rc.right, rc.bottom);
        SelectObject(dc, op);
        SelectObject(dc, ob);
        DeleteObject(pen);
        EndPaint(hwnd, &ps);
        return 0;
    }
    case WM_SIZE:
        resize_webview();
        InvalidateRect(hwnd, NULL, TRUE);
        return 0;
    case WM_CLOSE:
        hide_panel();
        return 0;
    }
    return DefWindowProcW(hwnd, msg, wp, lp);
}

static HICON load_icon(int cx, int cy) {
    HICON h = (HICON)LoadImageW(g_hinst, MAKEINTRESOURCEW(1), IMAGE_ICON, cx, cy, 0);
    if (!h) h = LoadIconW(NULL, IDI_APPLICATION);
    return h;
}

/* ==================== 托盘 / 菜单 ==================== */
void tray_add(void) {
    if (!g_app) return;
    if (g_nid.hWnd) Shell_NotifyIconW(NIM_DELETE, &g_nid);
    memset(&g_nid, 0, sizeof(g_nid));
    g_nid.cbSize = sizeof(g_nid);
    g_nid.hWnd = g_app;
    g_nid.uID = 1;
    g_nid.uFlags = NIF_MESSAGE | NIF_ICON | NIF_TIP;
    g_nid.uCallbackMessage = WM_TRAY;
    g_nid.hIcon = load_icon(GetSystemMetrics(SM_CXSMICON), GetSystemMetrics(SM_CYSMICON));
    wcscpy(g_nid.szTip, L"Excel \u8ba1\u7b97\u5668");
    Shell_NotifyIconW(NIM_ADD, &g_nid);
}

static void show_menu(void) {
    HMENU m = CreatePopupMenu();
    AppendMenuW(m, MF_STRING, IDM_TOGGLE,
                g_panel_visible ? L"\u9690\u85cf\u8868\u683c" : L"\u663e\u793a\u8868\u683c");
    AppendMenuW(m, MF_STRING | (autostart_get() ? MF_CHECKED : 0), IDM_AUTOSTART,
                L"\u5f00\u673a\u542f\u52a8");
    AppendMenuW(m, MF_SEPARATOR, 0, NULL);
    AppendMenuW(m, MF_STRING, IDM_EXIT, L"\u9000\u51fa");
    POINT pt;
    GetCursorPos(&pt);
    HWND owner = g_app ? g_app : g_bar;
    SetForegroundWindow(owner);
    int cmd = TrackPopupMenu(m, TPM_RETURNCMD | TPM_RIGHTBUTTON | TPM_LEFTALIGN,
                             pt.x, pt.y, 0, owner, NULL);
    DestroyMenu(m);
    PostMessageW(owner, WM_NULL, 0, 0);
    switch (cmd) {
    case IDM_TOGGLE: toggle_panel(); break;
    case IDM_AUTOSTART: autostart_set(!autostart_get()); break;
    case IDM_EXIT: PostMessageW(owner, WM_CLOSE, 0, 0); break;
    }
}

/* ==================== DPI / 入口 ==================== */
static void enable_dpi_awareness(void) {
    HMODULE u = GetModuleHandleW(L"user32.dll");
    typedef BOOL (WINAPI *SetCtxFn)(HANDLE);
    SetCtxFn f = (SetCtxFn)(void *)GetProcAddress(u, "SetProcessDpiAwarenessContext");
    if (f) {
        if (f((HANDLE)(LONG_PTR)-4)) return;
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

int WINAPI WinMain(HINSTANCE hInst, HINSTANCE hPrev, LPSTR lpCmdLine, int nCmdShow) {
    (void)hPrev; (void)lpCmdLine; (void)nCmdShow;
    g_hinst = hInst;

    HANDLE mtx = CreateMutexW(NULL, TRUE, L"ExcelCalcSingleInstance");
    if (mtx && GetLastError() == ERROR_ALREADY_EXISTS) return 0;

    enable_dpi_awareness();
    init_dpi();
    init_paths();

    if (FAILED(CoInitializeEx(NULL, COINIT_APARTMENTTHREADED))) return 1;

    g_br_bar = CreateSolidBrush(CLR_BAR);
    g_br_edit = CreateSolidBrush(CLR_BAR_EDIT);
    g_taskbar_created = RegisterWindowMessageW(L"TaskbarCreated");

    WNDCLASSEXW wc = { 0 };
    wc.cbSize = sizeof(wc);
    wc.lpfnWndProc = bar_proc;
    wc.hInstance = hInst;
    wc.hCursor = LoadCursor(NULL, IDC_ARROW);
    wc.hIcon = load_icon(GetSystemMetrics(SM_CXICON), GetSystemMetrics(SM_CYICON));
    wc.hIconSm = load_icon(GetSystemMetrics(SM_CXSMICON), GetSystemMetrics(SM_CYSMICON));
    wc.hbrBackground = NULL;
    wc.style = CS_DBLCLKS;
    wc.lpszClassName = L"ExcelCalcBar";
    RegisterClassExW(&wc);

    wc.lpfnWndProc = app_proc;
    wc.style = 0;
    wc.hbrBackground = NULL;
    wc.lpszClassName = L"ExcelCalcApp";
    RegisterClassExW(&wc);

    wc.lpfnWndProc = panel_proc;
    wc.style = CS_DBLCLKS;
    wc.hbrBackground = NULL;
    wc.lpszClassName = L"ExcelCalcPanel";
    RegisterClassExW(&wc);

    /* 常驻消息窗：不显示、不进任务栏；负责托盘、定时器与任务栏重建 */
    g_app = CreateWindowExW(WS_EX_TOOLWINDOW, L"ExcelCalcApp", L"Excel \u8ba1\u7b97\u5668",
                            WS_POPUP, 0, 0, 0, 0, NULL, NULL, hInst, NULL);
    if (!g_app) return 1;

    g_panel = CreateWindowExW(WS_EX_TOOLWINDOW | WS_EX_TOPMOST, L"ExcelCalcPanel", L"Excel \u8ba1\u7b97\u5668",
                              WS_POPUP, 0, 0, 10, 10, NULL, NULL, hInst, NULL);

    bar_open();
    tray_add();
    SetTimer(g_app, TIMER_TICK, 300, NULL);

    MSG msg;
    while (GetMessageW(&msg, NULL, 0, 0)) {
        TranslateMessage(&msg);
        DispatchMessageW(&msg);
    }
    if (g_env) { g_env->lpVtbl->Release(g_env); g_env = NULL; }
    CoUninitialize();
    return 0;
}
