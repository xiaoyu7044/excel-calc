/*
 * host.c — Excel 计算器 v4（点击探出网格 + 可拖动底边栏 + 托盘常驻）
 *
 * 形态：
 *   - 底边栏：无边框小条，左侧圆点拖动，中间一行算式（回车即算），右侧 ≡ 菜单
 *   - 点击底边栏弹出/收起 380x520 的小网格窗口（Luckysheet，WebView2）
 *   - 网格隐藏后按设置闲置释放（默认 5 分钟），不占用 WebView2 内存
 *   - 托盘图标 + 设置窗口（宽度/面板尺寸/闲置释放/开机自启/重置位置）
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
#define BAR_H 44
#define IDC_BAR_EDIT 101
#define IDC_BAR_RESULT 102

#define IDC_BARW 2001
#define IDC_POPW 2002
#define IDC_POPH 2003
#define IDC_IDLE 2004
#define IDC_AUTO 2005
#define IDC_RESET 2006

#define IDM_TOGGLE 3001
#define IDM_SETTINGS 3002
#define IDM_AUTOSTART 3003
#define IDM_EXIT 3004

#define WM_TRAY (WM_APP + 1)
#define TIMER_TICK 1

/* 颜色 */
#define CLR_BAR      RGB(22, 34, 52)
#define CLR_BAR_EDIT RGB(32, 46, 68)
#define CLR_GRIP     RGB(110, 132, 162)
#define CLR_RESULT   RGB(120, 200, 255)
#define CLR_BORDER   RGB(58, 78, 110)

/* ---------------- 全局 ---------------- */
static HINSTANCE g_hinst;
static HWND g_bar, g_panel, g_settings;
static HWND g_edit, g_result;
static WNDPROC g_edit_old;
static HBRUSH g_br_bar, g_br_edit;
static int g_dpi = 96;
static int g_panel_visible = 0;
static int g_dragging = 0;
static int g_drag_offx = 0, g_drag_offy = 0;
static DWORD g_last_hide_tick = 0;
static UINT g_taskbar_created = 0;
static NOTIFYICONDATAW g_nid;

/* 配置 */
static struct {
    int bar_x, bar_y;    /* -1,-1 = 默认（屏幕底部居中） */
    int bar_w;           /* 底边栏宽度（96dpi 像素） */
    int pop_w, pop_h;    /* 弹出面板尺寸 */
    int idle_min;        /* 闲置释放 WebView2 的分钟数，0=不释放 */
} g_cfg = { -1, -1, 340, 380, 520, 5 };

static wchar_t g_data_dir[MAX_PATH * 2];
static wchar_t g_exe[MAX_PATH * 2];
static wchar_t g_page[MAX_PATH * 2];
static wchar_t g_cfg_path[MAX_PATH * 2];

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
static void open_settings(void);
static void panel_place(void);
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

/* ==================== 配置 / 路径 ==================== */
static void init_paths(void) {
    GetModuleFileNameW(NULL, g_exe, MAX_PATH * 2);
    g_exe[MAX_PATH * 2 - 1] = 0;
    wchar_t dir[MAX_PATH * 2];
    wcsncpy(dir, g_exe, MAX_PATH * 2 - 1);
    dir[MAX_PATH * 2 - 1] = 0;
    wchar_t *slash = wcsrchr(dir, L'\\');
    if (slash) *(slash + 1) = 0;
    swprintf(g_page, MAX_PATH * 2, L"%lsapp\\index.html", dir);

    wchar_t la[MAX_PATH] = { 0 };
    if (GetEnvironmentVariableW(L"LOCALAPPDATA", la, MAX_PATH))
        swprintf(g_data_dir, MAX_PATH * 2, L"%ls\\ExcelCalc", la);
    else
        swprintf(g_data_dir, MAX_PATH * 2, L"%ls", dir);
    CreateDirectoryW(g_data_dir, NULL);
    swprintf(g_cfg_path, MAX_PATH * 2, L"%ls\\config.ini", g_data_dir);
}

static void config_load(void) {
    g_cfg.bar_x = GetPrivateProfileIntW(L"ui", L"bar_x", -1, g_cfg_path);
    g_cfg.bar_y = GetPrivateProfileIntW(L"ui", L"bar_y", -1, g_cfg_path);
    g_cfg.bar_w = GetPrivateProfileIntW(L"ui", L"bar_w", 340, g_cfg_path);
    g_cfg.pop_w = GetPrivateProfileIntW(L"panel", L"w", 380, g_cfg_path);
    g_cfg.pop_h = GetPrivateProfileIntW(L"panel", L"h", 520, g_cfg_path);
    g_cfg.idle_min = GetPrivateProfileIntW(L"app", L"idle_min", 5, g_cfg_path);
    if (g_cfg.bar_w < 220) g_cfg.bar_w = 220;
    if (g_cfg.bar_w > 900) g_cfg.bar_w = 900;
    if (g_cfg.pop_w < 300) g_cfg.pop_w = 300;
    if (g_cfg.pop_w > 1200) g_cfg.pop_w = 1200;
    if (g_cfg.pop_h < 360) g_cfg.pop_h = 360;
    if (g_cfg.pop_h > 1000) g_cfg.pop_h = 1000;
    if (g_cfg.idle_min < 0) g_cfg.idle_min = 0;
    if (g_cfg.idle_min > 120) g_cfg.idle_min = 120;
}

static void config_save(void) {
    wchar_t v[32];
    swprintf(v, 32, L"%d", g_cfg.bar_x);
    WritePrivateProfileStringW(L"ui", L"bar_x", v, g_cfg_path);
    swprintf(v, 32, L"%d", g_cfg.bar_y);
    WritePrivateProfileStringW(L"ui", L"bar_y", v, g_cfg_path);
    swprintf(v, 32, L"%d", g_cfg.bar_w);
    WritePrivateProfileStringW(L"ui", L"bar_w", v, g_cfg_path);
    swprintf(v, 32, L"%d", g_cfg.pop_w);
    WritePrivateProfileStringW(L"panel", L"w", v, g_cfg_path);
    swprintf(v, 32, L"%d", g_cfg.pop_h);
    WritePrivateProfileStringW(L"panel", L"h", v, g_cfg_path);
    swprintf(v, 32, L"%d", g_cfg.idle_min);
    WritePrivateProfileStringW(L"app", L"idle_min", v, g_cfg_path);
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
        wchar_t cmd[MAX_PATH * 2 + 4];
        swprintf(cmd, MAX_PATH * 2 + 4, L"\"%ls\"", g_exe);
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
        swprintf(udir, MAX_PATH * 2, L"%ls\\WebView2", g_data_dir);
        CreateDirectoryW(udir, NULL);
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

/* ==================== 底边栏 ==================== */
static void bar_layout(void) {
    if (!g_bar || !g_edit || !g_result) return;
    RECT rc;
    GetClientRect(g_bar, &rc);
    int w = rc.right, h = rc.bottom;
    int x0 = DP(22);
    int right_res = w - DP(32);
    int res_w = DP(140);
    int edit_w = right_res - res_w - DP(6) - x0;
    if (edit_w < DP(60)) edit_w = DP(60);
    MoveWindow(g_edit, x0, DP(8), edit_w, h - DP(16), TRUE);
    MoveWindow(g_result, x0 + edit_w + DP(6), DP(8), res_w, h - DP(18), TRUE);
}

static void bar_place(void) {
    if (!g_bar) return;
    int w = DP(g_cfg.bar_w), h = DP(BAR_H);
    int x = g_cfg.bar_x, y = g_cfg.bar_y;
    if (x < 0 || y < 0) {
        RECT wa;
        SystemParametersInfoW(SPI_GETWORKAREA, 0, &wa, 0);
        x = wa.left + ((wa.right - wa.left) - w) / 2;
        y = wa.bottom - h - DP(6);
    }
    SetWindowPos(g_bar, HWND_TOPMOST, x, y, w, h, SWP_NOACTIVATE);
    bar_layout();
}

static void do_eval(void) {
    if (!g_edit || !g_result) return;
    wchar_t in[512];
    GetWindowTextW(g_edit, in, 512);
    if (!in[0]) { SetWindowTextW(g_result, L""); return; }
    double v;
    if (eval_expression(in, &v)) {
        wchar_t out[96];
        swprintf(out, 96, L"= %.10g", v);
        SetWindowTextW(g_result, out);
    } else {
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
    /* 左侧拖动圆点 */
    HBRUSH gb = CreateSolidBrush(CLR_GRIP);
    for (int i = 0; i < 3; i++) {
        RECT r = { DP(6), h / 2 - DP(10) + i * DP(8), DP(13), h / 2 - DP(7) + i * DP(8) };
        FillRect(dc, &r, gb);
    }
    DeleteObject(gb);
    /* 右侧 ≡ */
    SetBkMode(dc, TRANSPARENT);
    SetTextColor(dc, RGB(200, 214, 235));
    HFONT f = CreateFontW(-DP(16), 0, 0, 0, FW_NORMAL, 0, 0, 0, DEFAULT_CHARSET,
                          0, 0, CLEARTYPE_QUALITY, 0, L"Microsoft YaHei");
    HGDIOBJ old = SelectObject(dc, f);
    RECT mr = { w - DP(30), 0, w, h };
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
    if (g_taskbar_created && msg == g_taskbar_created) {
        tray_add();
        return 0;
    }
    switch (msg) {
    case WM_CREATE:
        g_edit = CreateWindowExW(0, L"EDIT", L"", WS_CHILD | WS_VISIBLE | ES_AUTOHSCROLL | ES_LEFT,
                                 0, 0, 10, 10, hwnd, (HMENU)IDC_BAR_EDIT, g_hinst, NULL);
        SendMessageW(g_edit, WM_SETFONT, (WPARAM)GetStockObject(DEFAULT_GUI_FONT), TRUE);
        g_edit_old = (WNDPROC)SetWindowLongPtrW(g_edit, GWLP_WNDPROC, (LONG_PTR)edit_proc);
        g_result = CreateWindowExW(0, L"STATIC", L"", WS_CHILD | WS_VISIBLE | SS_RIGHT | SS_CENTERIMAGE,
                                   0, 0, 10, 10, hwnd, (HMENU)IDC_BAR_RESULT, g_hinst, NULL);
        SendMessageW(g_result, WM_SETFONT, (WPARAM)GetStockObject(DEFAULT_GUI_FONT), TRUE);
        return 0;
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
        if (x < DP(16)) {
            POINT pt;
            RECT wr;
            GetCursorPos(&pt);
            GetWindowRect(hwnd, &wr);
            g_drag_offx = pt.x - wr.left;
            g_drag_offy = pt.y - wr.top;
            g_dragging = 1;
            SetCapture(hwnd);
            return 0;
        }
        if (x >= rc.right - DP(30)) {
            show_menu();
            return 0;
        }
        toggle_panel();
        return 0;
    }
    case WM_MOUSEMOVE:
        if (g_dragging && (wp & MK_LBUTTON)) {
            POINT pt;
            GetCursorPos(&pt);
            SetWindowPos(hwnd, NULL, pt.x - g_drag_offx, pt.y - g_drag_offy, 0, 0,
                         SWP_NOSIZE | SWP_NOZORDER | SWP_NOACTIVATE);
            if (g_panel_visible) panel_place();
            return 0;
        }
        break;
    case WM_LBUTTONUP:
        if (g_dragging) {
            g_dragging = 0;
            ReleaseCapture();
            RECT wr;
            GetWindowRect(hwnd, &wr);
            g_cfg.bar_x = wr.left;
            g_cfg.bar_y = wr.top;
            config_save();
            if (g_panel_visible) panel_place();
            return 0;
        }
        break;
    case WM_CAPTURECHANGED:
        if (g_dragging) {
            /* 捕获被系统收回（如窗口移动后）：同样保存位置 */
            g_dragging = 0;
            RECT wr;
            GetWindowRect(hwnd, &wr);
            g_cfg.bar_x = wr.left;
            g_cfg.bar_y = wr.top;
            config_save();
        }
        return 0;
    case WM_TRAY:
        if (LOWORD(lp) == WM_LBUTTONUP) toggle_panel();
        else if (LOWORD(lp) == WM_RBUTTONUP) show_menu();
        return 0;
    case WM_TIMER:
        if (wp == TIMER_TICK) {
            if (g_panel_visible) {
                HWND fg = GetForegroundWindow();
                if (fg && fg != g_panel && fg != g_bar && fg != g_settings && !IsChild(g_panel, fg))
                    hide_panel();
            } else if (g_controller && g_cfg.idle_min > 0 &&
                       GetTickCount() - g_last_hide_tick >= (DWORD)g_cfg.idle_min * 60000) {
                release_webview();
            }
            return 0;
        }
        break;
    case WM_DESTROY:
        KillTimer(hwnd, TIMER_TICK);
        if (g_nid.hWnd) {
            Shell_NotifyIconW(NIM_DELETE, &g_nid);
            g_nid.hWnd = NULL;
        }
        release_webview();
        if (g_env) { g_env->lpVtbl->Release(g_env); g_env = NULL; }
        if (g_panel) { DestroyWindow(g_panel); g_panel = NULL; }
        if (g_settings) { DestroyWindow(g_settings); g_settings = NULL; }
        PostQuitMessage(0);
        return 0;
    }
    return DefWindowProcW(hwnd, msg, wp, lp);
}

/* ==================== 弹出面板 ==================== */
static void panel_place(void) {
    if (!g_panel || !g_bar) return;
    RECT br;
    GetWindowRect(g_bar, &br);
    int pw = DP(g_cfg.pop_w), ph = DP(g_cfg.pop_h);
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

/* ==================== 托盘 / 菜单 ==================== */
void tray_add(void) {
    if (!g_bar) return;
    memset(&g_nid, 0, sizeof(g_nid));
    g_nid.cbSize = sizeof(g_nid);
    g_nid.hWnd = g_bar;
    g_nid.uID = 1;
    g_nid.uFlags = NIF_MESSAGE | NIF_ICON | NIF_TIP;
    g_nid.uCallbackMessage = WM_TRAY;
    g_nid.hIcon = LoadIconW(NULL, IDI_APPLICATION);
    wcscpy(g_nid.szTip, L"Excel \u8ba1\u7b97\u5668");
    Shell_NotifyIconW(NIM_ADD, &g_nid);
}

static void show_menu(void) {
    HMENU m = CreatePopupMenu();
    AppendMenuW(m, MF_STRING, IDM_TOGGLE,
                g_panel_visible ? L"\u9690\u85cf\u8868\u683c" : L"\u663e\u793a\u8868\u683c");
    AppendMenuW(m, MF_STRING, IDM_SETTINGS, L"\u8bbe\u7f6e...");
    AppendMenuW(m, MF_STRING | (autostart_get() ? MF_CHECKED : 0), IDM_AUTOSTART,
                L"\u5f00\u673a\u542f\u52a8");
    AppendMenuW(m, MF_SEPARATOR, 0, NULL);
    AppendMenuW(m, MF_STRING, IDM_EXIT, L"\u9000\u51fa");
    POINT pt;
    GetCursorPos(&pt);
    SetForegroundWindow(g_bar);
    int cmd = TrackPopupMenu(m, TPM_RETURNCMD | TPM_RIGHTBUTTON | TPM_LEFTALIGN,
                             pt.x, pt.y, 0, g_bar, NULL);
    DestroyMenu(m);
    PostMessageW(g_bar, WM_NULL, 0, 0);
    switch (cmd) {
    case IDM_TOGGLE: toggle_panel(); break;
    case IDM_SETTINGS: open_settings(); break;
    case IDM_AUTOSTART: autostart_set(!autostart_get()); break;
    case IDM_EXIT: PostMessageW(g_bar, WM_CLOSE, 0, 0); break;
    }
}

/* ==================== 设置窗口 ==================== */
static void apply_settings(HWND h) {
    wchar_t buf[32];
    GetDlgItemTextW(h, IDC_BARW, buf, 32); int bw = _wtoi(buf);
    GetDlgItemTextW(h, IDC_POPW, buf, 32); int pw = _wtoi(buf);
    GetDlgItemTextW(h, IDC_POPH, buf, 32); int ph = _wtoi(buf);
    GetDlgItemTextW(h, IDC_IDLE, buf, 32); int im = _wtoi(buf);
    if (bw < 220) bw = 220;
    if (bw > 900) bw = 900;
    if (pw < 300) pw = 300;
    if (pw > 1200) pw = 1200;
    if (ph < 360) ph = 360;
    if (ph > 1000) ph = 1000;
    if (im < 0) im = 0;
    if (im > 120) im = 120;
    g_cfg.bar_w = bw;
    g_cfg.pop_w = pw;
    g_cfg.pop_h = ph;
    g_cfg.idle_min = im;
    config_save();
    bar_place();
    if (g_panel_visible) panel_place();
    int auto_on = SendDlgItemMessageW(h, IDC_AUTO, BM_GETCHECK, 0, 0) == BST_CHECKED;
    if (auto_on != autostart_get()) autostart_set(auto_on);
}

static HWND mk_ctl(HWND parent, const wchar_t *cls, const wchar_t *txt, DWORD style,
                   int x, int y, int w, int h, int id) {
    HWND c = CreateWindowExW(0, cls, txt, WS_CHILD | WS_VISIBLE | style,
                             x, y, w, h, parent, (HMENU)(INT_PTR)id, g_hinst, NULL);
    SendMessageW(c, WM_SETFONT, (WPARAM)GetStockObject(DEFAULT_GUI_FONT), TRUE);
    return c;
}

static LRESULT CALLBACK settings_proc(HWND hwnd, UINT msg, WPARAM wp, LPARAM lp) {
    switch (msg) {
    case WM_CREATE: {
        wchar_t buf[32];
        mk_ctl(hwnd, L"STATIC", L"\u5e95\u8fb9\u680f\u5bbd\u5ea6\uff08\u50cf\u7d20\uff09", 0,
               DP(16), DP(18), DP(200), DP(20), 0);
        swprintf(buf, 32, L"%d", g_cfg.bar_w);
        mk_ctl(hwnd, L"EDIT", buf, WS_BORDER | ES_NUMBER, DP(230), DP(14), DP(100), DP(24), IDC_BARW);

        mk_ctl(hwnd, L"STATIC", L"\u5f39\u51fa\u9762\u677f\u5c3a\u5bf8 \u5bbd \u00d7 \u9ad8", 0,
               DP(16), DP(54), DP(200), DP(20), 0);
        swprintf(buf, 32, L"%d", g_cfg.pop_w);
        mk_ctl(hwnd, L"EDIT", buf, WS_BORDER | ES_NUMBER, DP(230), DP(50), DP(60), DP(24), IDC_POPW);
        mk_ctl(hwnd, L"STATIC", L"\u00d7", 0, DP(296), DP(54), DP(16), DP(20), 0);
        swprintf(buf, 32, L"%d", g_cfg.pop_h);
        mk_ctl(hwnd, L"EDIT", buf, WS_BORDER | ES_NUMBER, DP(316), DP(50), DP(60), DP(24), IDC_POPH);

        mk_ctl(hwnd, L"STATIC", L"\u7f51\u683c\u95f2\u7f6e\u91ca\u653e\uff08\u5206\u949f\uff0c0 = \u4e0d\u91ca\u653e\uff09", 0,
               DP(16), DP(90), DP(260), DP(20), 0);
        swprintf(buf, 32, L"%d", g_cfg.idle_min);
        mk_ctl(hwnd, L"EDIT", buf, WS_BORDER | ES_NUMBER, DP(316), DP(86), DP(60), DP(24), IDC_IDLE);

        HWND chk = mk_ctl(hwnd, L"BUTTON", L"\u5f00\u673a\u81ea\u542f\u52a8", BS_AUTOCHECKBOX,
                          DP(16), DP(126), DP(200), DP(24), IDC_AUTO);
        SendMessageW(chk, BM_SETCHECK, autostart_get() ? BST_CHECKED : BST_UNCHECKED, 0);

        mk_ctl(hwnd, L"STATIC", L"\u62d6\u52a8\u5e95\u8fb9\u680f\u5de6\u4fa7\u5706\u70b9\u53ef\u79fb\u52a8\u4f4d\u7f6e", 0,
               DP(16), DP(164), DP(330), DP(20), 0);

        mk_ctl(hwnd, L"BUTTON", L"\u6062\u590d\u9ed8\u8ba4\u4f4d\u7f6e", BS_PUSHBUTTON,
               DP(16), DP(220), DP(120), DP(28), IDC_RESET);
        mk_ctl(hwnd, L"BUTTON", L"\u786e\u5b9a", BS_DEFPUSHBUTTON,
               DP(180), DP(220), DP(80), DP(28), IDOK);
        mk_ctl(hwnd, L"BUTTON", L"\u53d6\u6d88", BS_PUSHBUTTON,
               DP(272), DP(220), DP(80), DP(28), IDCANCEL);
        return 0;
    }
    case WM_COMMAND: {
        int id = LOWORD(wp);
        if (id == IDC_RESET) {
            g_cfg.bar_x = -1;
            g_cfg.bar_y = -1;
            config_save();
            bar_place();
            return 0;
        }
        if (id == IDOK) {
            apply_settings(hwnd);
            DestroyWindow(hwnd);
            return 0;
        }
        if (id == IDCANCEL) {
            DestroyWindow(hwnd);
            return 0;
        }
        break;
    }
    case WM_CLOSE:
        DestroyWindow(hwnd);
        return 0;
    case WM_DESTROY:
        g_settings = NULL;
        return 0;
    }
    return DefWindowProcW(hwnd, msg, wp, lp);
}

static void open_settings(void) {
    if (g_settings) {
        ShowWindow(g_settings, SW_SHOW);
        SetForegroundWindow(g_settings);
        return;
    }
    g_settings = CreateWindowExW(WS_EX_APPWINDOW, L"ExcelCalcSettings", L"\u8bbe\u7f6e",
                                 WS_POPUP | WS_CAPTION | WS_SYSMENU | WS_VISIBLE,
                                 CW_USEDEFAULT, CW_USEDEFAULT, DP(400), DP(320),
                                 NULL, NULL, g_hinst, NULL);
    if (g_settings) SetForegroundWindow(g_settings);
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
    config_load();

    if (FAILED(CoInitializeEx(NULL, COINIT_APARTMENTTHREADED))) return 1;

    g_br_bar = CreateSolidBrush(CLR_BAR);
    g_br_edit = CreateSolidBrush(CLR_BAR_EDIT);
    g_taskbar_created = RegisterWindowMessageW(L"TaskbarCreated");

    WNDCLASSW wc = { 0 };
    wc.lpfnWndProc = bar_proc;
    wc.hInstance = hInst;
    wc.hCursor = LoadCursor(NULL, IDC_ARROW);
    wc.hIcon = LoadIconW(NULL, IDI_APPLICATION);
    wc.hbrBackground = NULL;
    wc.lpszClassName = L"ExcelCalcBar";
    RegisterClassW(&wc);

    wc.lpfnWndProc = panel_proc;
    wc.hbrBackground = NULL;
    wc.style = CS_DBLCLKS;
    wc.lpszClassName = L"ExcelCalcPanel";
    RegisterClassW(&wc);

    wc.lpfnWndProc = settings_proc;
    wc.style = 0;
    wc.hbrBackground = (HBRUSH)(COLOR_BTNFACE + 1);
    wc.lpszClassName = L"ExcelCalcSettings";
    RegisterClassW(&wc);

    g_bar = CreateWindowExW(WS_EX_TOOLWINDOW | WS_EX_TOPMOST, L"ExcelCalcBar", L"Excel \u8ba1\u7b97\u5668",
                            WS_POPUP, 0, 0, 10, 10, NULL, NULL, hInst, NULL);
    if (!g_bar) return 1;

    g_panel = CreateWindowExW(WS_EX_TOOLWINDOW | WS_EX_TOPMOST, L"ExcelCalcPanel", L"Excel \u8ba1\u7b97\u5668",
                              WS_POPUP, 0, 0, 10, 10, NULL, NULL, hInst, NULL);

    tray_add();
    bar_place();
    SetTimer(g_bar, TIMER_TICK, 300, NULL);
    ShowWindow(g_bar, SW_SHOWNOACTIVATE);

    MSG msg;
    while (GetMessageW(&msg, NULL, 0, 0)) {
        TranslateMessage(&msg);
        DispatchMessageW(&msg);
    }
    if (g_env) { g_env->lpVtbl->Release(g_env); g_env = NULL; }
    CoUninitialize();
    return 0;
}
