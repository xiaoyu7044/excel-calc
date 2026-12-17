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
#include <shlwapi.h>
#include <commdlg.h>
#include <wchar.h>
#include <wctype.h>
#include <stdio.h>
#include <stdlib.h>
#include <string.h>
#include <math.h>
#include "WebView2.h"

/* ---------------- 常量 ---------------- */
#define BAR_H 40
#define POP_W 460
#define POP_H 560
#define IDLE_RELEASE_MS (5 * 60 * 1000)
#define IDC_BAR_EDIT 101
#define IDC_BAR_RESULT 102

#define IDM_TOGGLE 3001
#define IDM_AUTOSTART 3003
#define IDM_EXIT 3004

#define WM_TRAY (WM_APP + 1)
#define WM_APPBAR (WM_APP + 2)
#define WM_APP_SAVE (WM_APP + 3)
#define WM_APP_OPEN (WM_APP + 4)
#define TIMER_TICK 1
#define TIMER_SYNC 2

/* ---------------- 主题（跟随 Windows 任务栏深浅色 + 系统强调色） ---------------- */
typedef struct {
    int dark;
    COLORREF bar;          /* 任务栏底色 */
    COLORREF edit_bg;      /* 输入框底色 */
    COLORREF edit_border;
    COLORREF text;
    COLORREF muted;
    COLORREF border;
    COLORREF hover;        /* 按钮悬停底色（任务栏按钮同款） */
    COLORREF accent;       /* 系统强调色 */
    COLORREF ok;           /* 「已复制」提示 */
    COLORREF panel_bg;
    COLORREF panel_border;
} Theme;
static Theme g_theme;
static HBRUSH g_br_bar, g_br_edit;

/* 底边栏各区域宽度（96dpi） */
#define GRIP_W 14      /* 左侧拖动点：按住可把底栏拖到任意屏幕 */
#define TBL_W 32
#define RES_W 100
#define COPY_W 56
#define MENU_W 34
#define BAR_W 560      /* 嵌入/覆盖任务栏时的逻辑宽度 */
#define MIN_BAR_W 280  /* 再窄就让位改走 AppBar，避免各区块叠在一起 */
#define EDIT_MIN_W 60  /* 输入框最小宽（极限情况） */
#define EDIT_KEEP_W 160 /* 变窄时先压结果区，保住输入框至少这么宽 */
#define RES_MIN_W 60   /* 结果区最小宽 */
#define UI_FONT_PX 15  /* 底栏文字/输入框字号（96dpi） */
#define CFG_KEY L"Software\\ExcelCalc"

/* ---------------- 全局 ---------------- */
static HINSTANCE g_hinst;
static HWND g_app; /* 隐藏的常驻消息窗（托盘/定时器/任务栏重建消息都挂在它上面） */
static HWND g_bar, g_panel;
static HWND g_edit, g_result;
static WNDPROC g_edit_old;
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
static wchar_t g_page_url[MAX_PATH * 6];
static int g_hover = 0;             /* 0 无 / 1 表格 / 2 复制 / 3 菜单 */
static int g_tracking = 0;          /* TrackMouseEvent 已注册 */
static wchar_t *g_pend_b64 = NULL;  /* 待保存的 xlsx base64（由页面消息排队到消息循环里处理） */
static wchar_t g_pend_name[128] = L"";
static int g_timer_div = 0;
static int g_sync_dirty = 0;   /* 底栏输入有未推给表格的内容 */
static int g_sync_timer_on = 0;
static HFONT g_font_ui = NULL;      /* 底栏统一字体（随 DPI 重建） */
static int g_hit_grip = 0;
static int g_drag_pending = 0;      /* 按住拖动点，尚未移动 */
static int g_drag_active = 0;       /* 正在拖动底栏 */
static POINT g_drag_off;            /* 光标相对底栏左上角的偏移 */
static POINT g_drag_start;
static wchar_t g_mon_device[64] = L""; /* 目标屏幕设备名（空 = 主屏） */
static HMONITOR g_target_mon = NULL;
static HMODULE g_shcore = NULL;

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

/* ==================== 主题 ==================== */
static int reg_read_dword(const wchar_t *sub, const wchar_t *name, DWORD *out) {
    HKEY k;
    DWORD v = 0, sz = sizeof(v), type = 0;
    if (RegOpenKeyExW(HKEY_CURRENT_USER, sub, 0, KEY_READ, &k) != ERROR_SUCCESS) return 0;
    LONG r = RegQueryValueExW(k, name, NULL, &type, (BYTE *)&v, &sz);
    RegCloseKey(k);
    if (r != ERROR_SUCCESS || type != REG_DWORD) return 0;
    *out = v;
    return 1;
}

static int color_lum(COLORREF c) {
    return (GetRValue(c) * 299 + GetGValue(c) * 587 + GetBValue(c) * 114) / 1000;
}

/* 强调色直接当文字色时保证对比度：深色主题提亮、浅色主题压暗 */
static COLORREF accent_text_color(void) {
    COLORREF a = g_theme.accent;
    int r = GetRValue(a), g = GetGValue(a), b = GetBValue(a);
    if (g_theme.dark) {
        while ((r * 299 + g * 587 + b * 114) / 1000 < 150) {
            r += (255 - r + 2) / 3; g += (255 - g + 2) / 3; b += (255 - b + 2) / 3;
        }
    } else {
        while ((r * 299 + g * 587 + b * 114) / 1000 > 110) {
            r = r * 3 / 4; g = g * 3 / 4; b = b * 3 / 4;
        }
    }
    return RGB(r, g, b);
}

static void theme_load(void) {
    DWORD light = 1;
    if (!reg_read_dword(L"Software\\Microsoft\\Windows\\CurrentVersion\\Themes\\Personalize",
                        L"SystemUsesLightTheme", &light))
        light = 1;
    int dark = (light == 0);

    /* 系统强调色：HKCU\Software\Microsoft\Windows\DWM\AccentColor = 0xAABBGGRR */
    COLORREF accent = RGB(0, 120, 212);
    DWORD acc = 0;
    if (reg_read_dword(L"Software\\Microsoft\\Windows\\DWM", L"AccentColor", &acc)) {
        int r = acc & 0xFF, g = (acc >> 8) & 0xFF, b = (acc >> 16) & 0xFF;
        if ((r | g | b) && !(r == g && g == b && r > 200)) accent = RGB(r, g, b);
    }

    Theme t;
    memset(&t, 0, sizeof(t));
    t.dark = dark;
    t.accent = accent;
    if (dark) {
        t.bar = RGB(32, 32, 32);
        t.edit_bg = RGB(43, 43, 43);
        t.edit_border = RGB(66, 66, 66);
        t.text = RGB(255, 255, 255);
        t.muted = RGB(160, 160, 160);
        t.border = RGB(56, 56, 56);
        t.hover = RGB(58, 58, 58);
        t.ok = RGB(108, 203, 95);
        t.panel_bg = RGB(32, 32, 32);
        t.panel_border = RGB(72, 72, 72);
    } else {
        t.bar = RGB(243, 243, 243);
        t.edit_bg = RGB(255, 255, 255);
        t.edit_border = RGB(205, 205, 205);
        t.text = RGB(26, 26, 26);
        t.muted = RGB(95, 95, 95);
        t.border = RGB(216, 216, 216);
        t.hover = RGB(229, 229, 229);
        t.ok = RGB(16, 124, 16);
        t.panel_bg = RGB(243, 243, 243);
        t.panel_border = RGB(200, 200, 200);
    }
    g_theme = t;
}

static void brushes_update(void) {
    HBRUSH nb = CreateSolidBrush(g_theme.bar);
    HBRUSH ne = CreateSolidBrush(g_theme.edit_bg);
    if (g_br_bar) DeleteObject(g_br_bar);
    if (g_br_edit) DeleteObject(g_br_edit);
    g_br_bar = nb;
    g_br_edit = ne;
}

/* 前向声明（主题同步到页面） */
static void webview_exec(const wchar_t *js);

static void theme_push_page(void) {
    wchar_t js[160];
    swprintf(js, 160, L"window.__setTheme && window.__setTheme(%d,\"%02x%02x%02x\")",
             g_theme.dark,
             GetRValue(g_theme.accent), GetGValue(g_theme.accent), GetBValue(g_theme.accent));
    webview_exec(js);
}

static int theme_refresh(void) {
    Theme old = g_theme;
    theme_load();
    if (memcmp(&old, &g_theme, sizeof(Theme)) == 0) return 0;
    brushes_update();
    if (g_bar) {
        InvalidateRect(g_bar, NULL, TRUE);
        if (g_edit) InvalidateRect(g_edit, NULL, TRUE);
        if (g_result) InvalidateRect(g_result, NULL, TRUE);
    }
    if (g_panel) InvalidateRect(g_panel, NULL, TRUE);
    theme_push_page();
    return 1;
}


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
        if (c == L'\u00d7' || c == L'\u2217' || c == L'\uff0a') c = L'*';
        else if (c == L'\u00f7' || c == L'\uff0f') c = L'/';
        else if (c == L'\uff08') c = L'(';
        else if (c == L'\uff09') c = L')';
        else if (c == L'\uff0b') c = L'+';
        else if (c == L'\uff0d' || c == L'\u2212') c = L'-';
        else if (c == L'\u3000') c = L' ';
        else if (c == L'\uff05') c = L'%';
        else if (c == L'\uff3e') c = L'^';
        else if (c == L'\uff0e') c = L'.';
        else if (c == L'\uff0c') c = L',';
        else if (c >= L'\uff10' && c <= L'\uff19') c = (wchar_t)(c - 0xfee0);
        else if (c >= L'\uff21' && c <= L'\uff3a') c = (wchar_t)(c - 0xfee0);
        else if (c >= L'\uff41' && c <= L'\uff5a') c = (wchar_t)(c - 0xfee0);
        else if (c == L'=' || c == L'\uff1d') continue;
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
    g_page_url[0] = 0;
    {
        DWORD cch = MAX_PATH * 6;
        wchar_t tmp[MAX_PATH * 6];
        if (SUCCEEDED(UrlCreateFromPathW(g_page, tmp, &cch, 0)))
            wcsncpy(g_page_url, tmp, MAX_PATH * 6 - 1);
        else
            swprintf(g_page_url, MAX_PATH * 6, L"file:///%ls", g_page);
        g_page_url[MAX_PATH * 6 - 1] = 0;
        /* 给 file:// URL 加文件时间戳，避免 WebView2 复用旧缓存页面（换新版后仍显示旧界面） */
        WIN32_FILE_ATTRIBUTE_DATA fad;
        if (g_page_url[0] && GetFileAttributesExW(g_page, GetFileExInfoStandard, &fad)) {
            wchar_t bust[MAX_PATH * 6 + 40];
            swprintf(bust, MAX_PATH * 6 + 40, L"%ls?v=%08x%08x", g_page_url,
                     (unsigned)fad.ftLastWriteTime.dwHighDateTime,
                     (unsigned)fad.ftLastWriteTime.dwLowDateTime);
            wcsncpy(g_page_url, bust, MAX_PATH * 6 - 1);
            g_page_url[MAX_PATH * 6 - 1] = 0;
        }
    }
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

/* ExecuteScript 完成回调（结果不用，只需一个合法 COM 对象） */
struct ExecHandler { const void **vtbl; long refs; };
static HRESULT STDMETHODCALLTYPE ex_qry(struct ExecHandler *s, REFIID iid, void **out);
static ULONG STDMETHODCALLTYPE ex_add(struct ExecHandler *s) { return (ULONG)++s->refs; }
static ULONG STDMETHODCALLTYPE ex_rel(struct ExecHandler *s) { return (ULONG)--s->refs; }
static HRESULT STDMETHODCALLTYPE ex_inv(struct ExecHandler *s, HRESULT hr, LPCWSTR json) {
    (void)s; (void)hr; (void)json;
    return S_OK;
}
static const void *exec_vtbl[4] = { (const void *)ex_qry, (const void *)ex_add,
                                    (const void *)ex_rel, (const void *)ex_inv };
static HRESULT STDMETHODCALLTYPE ex_qry(struct ExecHandler *s, REFIID iid, void **out) {
    static const GUID IID_IU = { 0, 0, 0, { 0xC0, 0, 0, 0, 0, 0, 0, 0x46 } };
    if (!out) return E_POINTER;
    if (memcmp(iid, &IID_IU, sizeof(GUID)) == 0) { *out = s; ex_add(s); return S_OK; }
    *out = NULL;
    return E_NOINTERFACE;
}
static struct ExecHandler g_exech = { exec_vtbl, 1 };

/* WebMessageReceived：页面 → 宿主（取主题 / 保存 xlsx） */
static void handle_web_message(const wchar_t *msg);
struct MsgHandler { const void **vtbl; long refs; };
static HRESULT STDMETHODCALLTYPE ms_qry(struct MsgHandler *s, REFIID iid, void **out);
static ULONG STDMETHODCALLTYPE ms_add(struct MsgHandler *s) { return (ULONG)++s->refs; }
static ULONG STDMETHODCALLTYPE ms_rel(struct MsgHandler *s) { return (ULONG)--s->refs; }
static HRESULT STDMETHODCALLTYPE ms_inv(struct MsgHandler *s, ICoreWebView2 *sender,
                                        ICoreWebView2WebMessageReceivedEventArgs *args) {
    (void)s; (void)sender;
    LPWSTR msg = NULL;
    if (args && SUCCEEDED(args->lpVtbl->TryGetWebMessageAsString(args, &msg)) && msg) {
        handle_web_message(msg);
        CoTaskMemFree(msg);
    }
    return S_OK;
}
static const void *msg_vtbl[4] = { (const void *)ms_qry, (const void *)ms_add,
                                   (const void *)ms_rel, (const void *)ms_inv };
static HRESULT STDMETHODCALLTYPE ms_qry(struct MsgHandler *s, REFIID iid, void **out) {
    static const GUID IID_IU = { 0, 0, 0, { 0xC0, 0, 0, 0, 0, 0, 0, 0x46 } };
    if (!out) return E_POINTER;
    if (memcmp(iid, &IID_IU, sizeof(GUID)) == 0) { *out = s; ms_add(s); return S_OK; }
    *out = NULL;
    return E_NOINTERFACE;
}
static struct MsgHandler g_msgh = { msg_vtbl, 1 };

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

static void webview_exec(const wchar_t *js) {
    if (!g_webview || !js) return;
    g_webview->lpVtbl->ExecuteScript(g_webview, js,
        (ICoreWebView2ExecuteScriptCompletedHandler *)&g_exech);
}

/* ---------- 保存 xlsx（页面 base64 → 另存为对话框 → 写文件 → 回执给页面） ---------- */
static int b64val(wchar_t c) {
    if (c >= L'A' && c <= L'Z') return (int)(c - L'A');
    if (c >= L'a' && c <= L'z') return (int)(c - L'a') + 26;
    if (c >= L'0' && c <= L'9') return (int)(c - L'0') + 52;
    if (c == L'+') return 62;
    if (c == L'/') return 63;
    return -1;
}

static unsigned char *b64_decode(const wchar_t *s, size_t *outlen) {
    size_t n = wcslen(s);
    unsigned char *out = (unsigned char *)malloc(n / 4 * 3 + 8);
    if (!out) return NULL;
    size_t o = 0;
    int acc = 0, bits = 0;
    for (size_t i = 0; i < n; i++) {
        wchar_t c = s[i];
        if (c == L'=') break;
        int v = b64val(c);
        if (v < 0) continue;
        acc = ((acc << 6) | v) & 0xFFFFFF;
        bits += 6;
        if (bits >= 8) {
            bits -= 8;
            out[o++] = (unsigned char)((acc >> bits) & 0xFF);
        }
    }
    *outlen = o;
    return out;
}

static void js_escape(const wchar_t *in, wchar_t *out, size_t cch) {
    size_t o = 0;
    for (; in && *in && o + 3 < cch; in++) {
        wchar_t c = *in;
        if (c == L'\\' || c == L'"') {
            out[o++] = L'\\';
            out[o++] = c;
        } else if (c == L'\n' || c == L'\r' || c == L'\t') {
            out[o++] = L' ';
        } else {
            out[o++] = c;
        }
    }
    out[o] = 0;
}

static void save_feedback(int ok, const wchar_t *text) {
    wchar_t esc[1200], js[1400];
    js_escape(text ? text : L"", esc, 1200);
    swprintf(js, 1400, L"window.__onSaveResult && window.__onSaveResult(%d,\"%ls\")", ok, esc);
    webview_exec(js);
}

static void do_save_pending(void) {
    if (!g_pend_b64) return;
    size_t len = 0;
    unsigned char *bytes = b64_decode(g_pend_b64, &len);
    free(g_pend_b64);
    g_pend_b64 = NULL;
    if (!bytes || len == 0) {
        free(bytes);
        save_feedback(0, L"导出内容为空");
        return;
    }

    wchar_t file[MAX_PATH * 2];
    wcsncpy(file, g_pend_name[0] ? g_pend_name : L"计算表.xlsx", MAX_PATH * 2 - 1);
    file[MAX_PATH * 2 - 1] = 0;

    OPENFILENAMEW ofn;
    memset(&ofn, 0, sizeof(ofn));
    ofn.lStructSize = sizeof(ofn);
    ofn.hwndOwner = g_panel ? g_panel : NULL;
    ofn.lpstrFilter = L"Excel 工作簿 (*.xlsx)\0*.xlsx\0所有文件 (*.*)\0*.*\0";
    ofn.lpstrFile = file;
    ofn.nMaxFile = MAX_PATH * 2;
    ofn.lpstrDefExt = L"xlsx";
    ofn.lpstrTitle = L"保存为 Excel 文件";
    ofn.Flags = OFN_OVERWRITEPROMPT | OFN_PATHMUSTEXIST | OFN_NOCHANGEDIR | OFN_EXPLORER;
    if (!GetSaveFileNameW(&ofn)) {
        free(bytes);
        save_feedback(0, L"已取消保存");
        return;
    }

    int ok = 0;
    HANDLE f = CreateFileW(file, GENERIC_WRITE, 0, NULL, CREATE_ALWAYS,
                           FILE_ATTRIBUTE_NORMAL, NULL);
    if (f != INVALID_HANDLE_VALUE) {
        DWORD written = 0;
        if (WriteFile(f, bytes, (DWORD)len, &written, NULL) && written == (DWORD)len) ok = 1;
        CloseHandle(f);
    }
    free(bytes);
    wchar_t msg[600];
    if (ok) swprintf(msg, 600, L"已保存：%ls", file);
    else swprintf(msg, 600, L"保存失败，无法写入：%ls", file);
    save_feedback(ok, msg);
}

/* ---------- 底栏输入同步到表格：防抖 120ms，合并连续按键只推最后一次 ---------- */
static void sync_push_now(void) {
    if (!g_edit) return;
    wchar_t in[512];
    GetWindowTextW(g_edit, in, 512);
    if (!g_webview) { g_sync_dirty = 1; return; }
    wchar_t esc[1200], js[1400];
    js_escape(in, esc, 1200);
    swprintf(js, 1400, L"window.__syncInput && window.__syncInput(\"%ls\")", esc);
    webview_exec(js);
    g_sync_dirty = 0;
}

static void sync_schedule(void) {
    g_sync_dirty = 1;
    if (!g_sync_timer_on && g_app) {
        g_sync_timer_on = 1;
        SetTimer(g_app, TIMER_SYNC, 120, NULL);
    }
}

/* ---------- 打开 Excel 文件：选文件 → 读盘 → base64 → 交给页面解析 ---------- */
static void open_feedback(int ok, const wchar_t *text) {
    wchar_t esc[600], js[800];
    js_escape(text ? text : L"", esc, 600);
    swprintf(js, 800, L"window.__onOpenResult && window.__onOpenResult(%d,\"%ls\")", ok, esc);
    webview_exec(js);
}

static void do_open_pending(void) {
    if (!g_webview) return;
    wchar_t file[MAX_PATH * 2] = L"";
    OPENFILENAMEW ofn;
    memset(&ofn, 0, sizeof(ofn));
    ofn.lStructSize = sizeof(ofn);
    ofn.hwndOwner = g_panel ? g_panel : NULL;
    ofn.lpstrFilter = L"Excel 工作簿 (*.xlsx;*.xlsm;*.xls;*.csv)\0*.xlsx;*.xlsm;*.xls;*.csv\0所有文件 (*.*)\0*.*\0";
    ofn.lpstrFile = file;
    ofn.nMaxFile = MAX_PATH * 2;
    ofn.lpstrTitle = L"打开 Excel 文件";
    ofn.Flags = OFN_FILEMUSTEXIST | OFN_PATHMUSTEXIST | OFN_NOCHANGEDIR | OFN_EXPLORER;
    if (!GetOpenFileNameW(&ofn)) {
        open_feedback(0, L"已取消打开");
        return;
    }

    HANDLE f = CreateFileW(file, GENERIC_READ, FILE_SHARE_READ, NULL, OPEN_EXISTING,
                           FILE_ATTRIBUTE_NORMAL, NULL);
    if (f == INVALID_HANDLE_VALUE) {
        open_feedback(0, L"无法读取文件");
        return;
    }
    LARGE_INTEGER sz;
    if (!GetFileSizeEx(f, &sz) || sz.QuadPart <= 0 || sz.QuadPart > 20LL * 1024 * 1024) {
        CloseHandle(f);
        open_feedback(0, L"文件为空或超过 20MB，暂不支持");
        return;
    }
    DWORD n = (DWORD)sz.QuadPart;
    unsigned char *buf = (unsigned char *)malloc(n);
    DWORD got = 0;
    int ok = buf && ReadFile(f, buf, n, &got, NULL) && got == n;
    CloseHandle(f);
    if (!ok) {
        free(buf);
        open_feedback(0, L"读取文件失败");
        return;
    }

    static const wchar_t T[] = L"ABCDEFGHIJKLMNOPQRSTUVWXYZabcdefghijklmnopqrstuvwxyz0123456789+/";
    size_t blen = ((size_t)(n + 2) / 3) * 4;
    wchar_t *b64 = (wchar_t *)malloc((blen + 1) * sizeof(wchar_t));
    if (!b64) {
        free(buf);
        open_feedback(0, L"内存不足");
        return;
    }
    size_t o = 0;
    for (DWORD i = 0; i < n; i += 3) {
        unsigned int v = (unsigned int)buf[i] << 16;
        if (i + 1 < n) v |= (unsigned int)buf[i + 1] << 8;
        if (i + 2 < n) v |= (unsigned int)buf[i + 2];
        b64[o++] = T[(v >> 18) & 63];
        b64[o++] = T[(v >> 12) & 63];
        b64[o++] = (i + 1 < n) ? T[(v >> 6) & 63] : L'=';
        b64[o++] = (i + 2 < n) ? T[v & 63] : L'=';
    }
    b64[o] = 0;
    free(buf);

    const wchar_t *base = file;
    for (const wchar_t *p = file; *p; p++) if (*p == L'\\' || *p == L'/') base = p + 1;
    wchar_t escn[600];
    js_escape(base, escn, 600);
    size_t jslen = o + 600;
    wchar_t *js = (wchar_t *)malloc((jslen + 1) * sizeof(wchar_t));
    if (!js) {
        free(b64);
        open_feedback(0, L"内存不足");
        return;
    }
    swprintf(js, jslen, L"window.__loadWorkbook && window.__loadWorkbook(\"%ls\",\"", escn);
    wcscat(js, b64);
    wcscat(js, L"\")");
    webview_exec(js);
    free(js);
    free(b64);
}

static void handle_web_message(const wchar_t *msg) {
    if (!msg) return;
    if (!wcscmp(msg, L"get-theme")) {
        theme_push_page();
        return;
    }
    if (!wcscmp(msg, L"get-mirror")) {
        /* 页面（重新）加载后补推一次当前输入，避免面板闲置释放 WebView 后丢同步 */
        if (g_sync_dirty || (g_edit && GetWindowTextLengthW(g_edit) > 0)) sync_push_now();
        return;
    }
    if (!wcscmp(msg, L"open-xlsx")) {
        if (g_app) PostMessageW(g_app, WM_APP_OPEN, 0, 0);
        return;
    }
    if (wcsncmp(msg, L"save-xlsx|", 10) == 0) {
        const wchar_t *p = msg + 10;
        const wchar_t *sep = wcschr(p, L'|');
        if (!sep) return;
        size_t nl = (size_t)(sep - p);
        if (nl >= 128) nl = 127;
        wcsncpy(g_pend_name, p, nl);
        g_pend_name[nl] = 0;
        const wchar_t *data = sep + 1;
        size_t dl = wcslen(data);
        wchar_t *copy = (wchar_t *)malloc((dl + 1) * sizeof(wchar_t));
        if (!copy) return;
        memcpy(copy, data, (dl + 1) * sizeof(wchar_t));
        free(g_pend_b64);
        g_pend_b64 = copy;
        if (g_app) PostMessageW(g_app, WM_APP_SAVE, 0, 0);
        return;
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
    {
        EventRegistrationToken tok;
        memset(&tok, 0, sizeof(tok));
        g_webview->lpVtbl->add_WebMessageReceived(g_webview,
            (ICoreWebView2WebMessageReceivedEventHandler *)&g_msgh, &tok);
    }
    /* 必须给合法的 file:/// URL；裸 Windows 路径 Navigate 会静默失败 → 面板空白 */
    if (!g_page_url[0]) swprintf(g_page_url, MAX_PATH * 6, L"file:///%ls", g_page);
    g_webview->lpVtbl->Navigate(g_webview, g_page_url);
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

/* ==================== 多屏：目标屏 / DPI / 配置 ==================== */
typedef HRESULT (WINAPI *GetDpiForMonitorFn)(HMONITOR, int, UINT *, UINT *);

static void ui_fonts_update(void) {
    if (g_font_ui) { DeleteObject(g_font_ui); g_font_ui = NULL; }
    g_font_ui = CreateFontW(-DP(UI_FONT_PX), 0, 0, 0, FW_NORMAL, 0, 0, 0, DEFAULT_CHARSET,
                            0, 0, CLEARTYPE_QUALITY, 0, L"Microsoft YaHei");
    if (g_edit) SendMessageW(g_edit, WM_SETFONT, (WPARAM)g_font_ui, TRUE);
    if (g_result) SendMessageW(g_result, WM_SETFONT, (WPARAM)g_font_ui, TRUE);
    if (g_bar) InvalidateRect(g_bar, NULL, FALSE);
}

static int monitor_dpi(HMONITOR mon) {
    if (!mon) return g_dpi;
    if (!g_shcore) g_shcore = LoadLibraryW(L"shcore.dll");
    if (g_shcore) {
        GetDpiForMonitorFn f = (GetDpiForMonitorFn)(void *)GetProcAddress(g_shcore, "GetDpiForMonitor");
        UINT x = 96, y = 96;
        if (f && SUCCEEDED(f(mon, 0, &x, &y)) && x >= 96) return (int)x;
    }
    return g_dpi;
}

typedef struct { const wchar_t *dev; HMONITOR hit; } MonFind;
static BOOL CALLBACK mon_enum_proc(HMONITOR mon, HDC dc, LPRECT r, LPARAM lp) {
    (void)dc; (void)r;
    MonFind *f = (MonFind *)lp;
    MONITORINFOEXW mi;
    mi.cbSize = sizeof(mi);
    if (GetMonitorInfoW(mon, (MONITORINFO *)&mi) && !wcscmp(mi.szDevice, f->dev)) {
        f->hit = mon;
        return FALSE;
    }
    return TRUE;
}
static HMONITOR monitor_by_device(const wchar_t *dev) {
    if (!dev || !dev[0]) return NULL;
    MonFind f;
    f.dev = dev;
    f.hit = NULL;
    EnumDisplayMonitors(NULL, NULL, mon_enum_proc, (LPARAM)&f);
    return f.hit;
}

static void cfg_save_monitor(const wchar_t *dev) {
    HKEY k;
    if (RegCreateKeyExW(HKEY_CURRENT_USER, CFG_KEY, 0, NULL, 0, KEY_SET_VALUE, NULL, &k, NULL) != ERROR_SUCCESS)
        return;
    if (dev && dev[0])
        RegSetValueExW(k, L"Monitor", 0, REG_SZ, (const BYTE *)dev, (DWORD)((wcslen(dev) + 1) * sizeof(wchar_t)));
    else
        RegDeleteValueW(k, L"Monitor");
    RegCloseKey(k);
}

static void cfg_load_monitor(void) {
    HKEY k;
    g_mon_device[0] = 0;
    if (RegOpenKeyExW(HKEY_CURRENT_USER, CFG_KEY, 0, KEY_READ, &k) != ERROR_SUCCESS) return;
    DWORD type = 0, sz = sizeof(g_mon_device);
    if (RegQueryValueExW(k, L"Monitor", NULL, &type, (BYTE *)g_mon_device, &sz) != ERROR_SUCCESS || type != REG_SZ)
        g_mon_device[0] = 0;
    g_mon_device[63] = 0;
    RegCloseKey(k);
}

static void refresh_target_monitor(void) {
    HMONITOR m = monitor_by_device(g_mon_device);
    if (!m) {
        POINT o = { 0, 0 };
        m = MonitorFromPoint(o, MONITOR_DEFAULTTOPRIMARY);
    }
    g_target_mon = m;
    int d = monitor_dpi(m);
    if (d >= 96 && d != g_dpi) {
        g_dpi = d;
        ui_fonts_update();
    }
}

/* 目标屏上的任务栏（主屏是 Shell_TrayWnd，副屏是 Shell_SecondaryTrayWnd） */
typedef struct { HMONITOR mon; HWND hit; } TbFind;
static BOOL CALLBACK tb_enum_proc(HWND h, LPARAM lp) {
    TbFind *f = (TbFind *)lp;
    wchar_t cls[64];
    if (!GetClassNameW(h, cls, 64)) return TRUE;
    if (wcscmp(cls, L"Shell_TrayWnd") && wcscmp(cls, L"Shell_SecondaryTrayWnd")) return TRUE;
    if (MonitorFromWindow(h, MONITOR_DEFAULTTONEAREST) == f->mon) {
        f->hit = h;
        return FALSE;
    }
    return TRUE;
}
static HWND taskbar_for_monitor(HMONITOR mon) {
    if (!mon) return NULL;
    TbFind f;
    f.mon = mon;
    f.hit = NULL;
    EnumWindows(tb_enum_proc, (LPARAM)&f);
    return f.hit;
}

/* ==================== 底边栏（AppBar） ==================== */
/* 宽度不够时优先保输入框（至少 EDIT_MIN_W），把结果区压窄；两处尺寸都由这里算，绘制/布局/点击共用 */
static void bar_geom(int w, int *tbl_x, int *edit_x, int *edit_w, int *res_x, int *res_w) {
    *tbl_x = DP(4) + DP(GRIP_W) + DP(2);
    *edit_x = *tbl_x + DP(TBL_W) + DP(4);
    int copy_x = w - DP(MENU_W) - DP(COPY_W);
    int rw = DP(RES_W);
    int ew = copy_x - DP(4) - rw - DP(6) - *edit_x;
    if (ew < DP(EDIT_KEEP_W)) {
        /* 先压结果区，保住输入框；结果区压到下限后再让输入框缩小 */
        rw -= DP(EDIT_KEEP_W) - ew;
        if (rw < DP(RES_MIN_W)) rw = DP(RES_MIN_W);
        ew = copy_x - DP(4) - rw - DP(6) - *edit_x;
        if (ew < 0) ew = 0;
    }
    *res_w = rw;
    *res_x = copy_x - DP(4) - rw;
    *edit_w = ew;
}

/* 悬停命中：1=表格 2=复制 3=菜单 0=其它 */
static int bar_hit_button(int w, int x) {
    if (x >= DP(4) && x < DP(4) + DP(GRIP_W)) return 4;
    if (x >= w - DP(MENU_W)) return 3;
    if (x >= w - DP(MENU_W) - DP(COPY_W)) return 2;
    int tbl_x = DP(4) + DP(GRIP_W) + DP(2);
    if (x >= tbl_x && x < tbl_x + DP(TBL_W)) return 1;
    return 0;
}

static void bar_layout(void) {
    if (!g_bar || !g_edit || !g_result) return;
    RECT rc;
    GetClientRect(g_bar, &rc);
    int w = rc.right, h = rc.bottom;
    int tbl_x, edit_x, edit_w, res_x, res_w;
    bar_geom(w, &tbl_x, &edit_x, &edit_w, &res_x, &res_w);
    MoveWindow(g_edit, edit_x, DP(7), edit_w, h - DP(14), TRUE);
    MoveWindow(g_result, res_x, DP(8), res_w, h - DP(16), TRUE);
    /* 子窗口一移动，父窗口空出来的区域不会自动重绘，必须整条作废重画，否则留下旧位置残影 */
    InvalidateRect(g_bar, NULL, TRUE);
}

/* 覆盖任务栏时做 Win11 任务栏同款圆角（嵌进任务栏时保持直角条带） */
static void bar_round_region(void) {
    if (!g_bar) return;
    RECT rc;
    GetClientRect(g_bar, &rc);
    if (g_overlay && rc.right > 0 && rc.bottom > 0) {
        int r = DP(16);
        HRGN rgn = CreateRoundRectRgn(0, 0, rc.right + 1, rc.bottom + 1, r, r);
        if (rgn) SetWindowRgn(g_bar, rgn, TRUE);
    } else {
        SetWindowRgn(g_bar, NULL, TRUE);
    }
}

/* AppBar：贴住主屏底边（任务栏那一侧），Windows 会自动把它排在任务栏上方并让出工作区 */
static void appbar_dock(HWND hwnd) {
    POINT origin = { 0, 0 };
    HMONITOR mon = g_target_mon ? g_target_mon : MonitorFromPoint(origin, MONITOR_DEFAULTTOPRIMARY);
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
static int taskbar_try_embed(HWND hwnd, HWND tb) {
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
    if (w < DP(MIN_BAR_W)) return 0; /* 横向放不下，交给 AppBar 整条铺开 */

    LONG_PTR st = GetWindowLongPtrW(hwnd, GWL_STYLE);
    st = (st & ~WS_POPUP) | WS_CHILD | WS_CLIPSIBLINGS | WS_CLIPCHILDREN;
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
        if (start_left - lb >= DP(MIN_BAR_W)) {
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
    if (w < DP(MIN_BAR_W)) return 0;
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
    if (g_target_mon && mon != g_target_mon) return 0; /* 别的屏幕上的全屏程序不影响本屏底栏 */
    MONITORINFO mi;
    mi.cbSize = sizeof(mi);
    if (!GetMonitorInfoW(mon, &mi)) return 0;
    return r.left <= mi.rcMonitor.left && r.top <= mi.rcMonitor.top &&
           r.right >= mi.rcMonitor.right && r.bottom >= mi.rcMonitor.bottom;
}

/* 每 300ms 跟着任务栏走：位置/显隐（任务栏自动隐藏）、全屏程序时让位 */
static void overlay_update(void) {
    if (!g_overlay || !g_bar) return;
    HWND tb = taskbar_for_monitor(g_target_mon);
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
        if (!same || !IsWindowVisible(g_bar) || covered) {
            SetWindowPos(g_bar, HWND_TOPMOST, want.left, want.top,
                         want.right - want.left, want.bottom - want.top,
                         SWP_NOACTIVATE | SWP_SHOWWINDOW);
            bar_round_region();
            /* 任务栏/通知区宽度变了就会改条宽：整条连子窗口一起重画，清掉旧尺寸的残影 */
            RedrawWindow(g_bar, NULL, NULL,
                         RDW_INVALIDATE | RDW_ERASE | RDW_ALLCHILDREN | RDW_UPDATENOW);
        }
    } else if (IsWindowVisible(g_bar)) {
        ShowWindow(g_bar, SW_HIDE);
    }
}

static void bar_attach(void) {
    if (!g_bar) return;
    /* 幂等：已挂在旧任务栏/旧 AppBar 上时先摘下来，再按当前目标屏重新挂 */
    if (g_appbar_registered) {
        APPBARDATA abd;
        memset(&abd, 0, sizeof(abd));
        abd.cbSize = sizeof(abd);
        abd.hWnd = g_bar;
        SHAppBarMessage(ABM_REMOVE, &abd);
        g_appbar_registered = 0;
    }
    if (g_embedded) {
        LONG_PTR st = GetWindowLongPtrW(g_bar, GWL_STYLE);
        st = (st & ~WS_CHILD) | WS_POPUP;
        SetWindowLongPtrW(g_bar, GWL_STYLE, st);
        SetParent(g_bar, NULL);
        g_embedded = 0;
    }
    LONG_PTR ex0 = GetWindowLongPtrW(g_bar, GWL_EXSTYLE);
    if (ex0 & WS_EX_LAYERED) {
        SetLayeredWindowAttributes(g_bar, 0, 255, LWA_ALPHA);
        SetWindowLongPtrW(g_bar, GWL_EXSTYLE, ex0 & ~WS_EX_LAYERED);
    }
    g_overlay = 0;
    g_taskbar = NULL;
    HWND tb = taskbar_for_monitor(g_target_mon);
    if (tb) {
        if (!taskbar_is_xaml(tb) && taskbar_try_embed(g_bar, tb)) {
            bar_round_region();
            return;
        }
        RECT want;
        if (overlay_rect(tb, &want)) {
            g_overlay = 1;
            g_taskbar = tb;
            SetWindowPos(g_bar, HWND_TOPMOST, want.left, want.top,
                         want.right - want.left, want.bottom - want.top,
                         SWP_NOACTIVATE | SWP_SHOWWINDOW);
            bar_round_region();
            return;
        }
    }
    /* 目标屏没有任务栏（或竖排/放不下）：用该屏底边的 AppBar 兜底 */
    APPBARDATA abd;
    memset(&abd, 0, sizeof(abd));
    abd.cbSize = sizeof(abd);
    abd.hWnd = g_bar;
    abd.uCallbackMessage = WM_APPBAR;
    SHAppBarMessage(ABM_NEW, &abd);
    g_appbar_registered = 1;
    appbar_dock(g_bar);
}

/* ---- 拖动换屏：按住左侧拖动点，拖到哪块屏就挂到那块屏的任务栏 ---- */
static void bar_detach_for_drag(void) {
    if (!g_bar) return;
    if (g_appbar_registered) {
        APPBARDATA abd;
        memset(&abd, 0, sizeof(abd));
        abd.cbSize = sizeof(abd);
        abd.hWnd = g_bar;
        SHAppBarMessage(ABM_REMOVE, &abd);
        g_appbar_registered = 0;
    }
    if (g_embedded) {
        LONG_PTR st = GetWindowLongPtrW(g_bar, GWL_STYLE);
        st = (st & ~WS_CHILD) | WS_POPUP;
        SetWindowLongPtrW(g_bar, GWL_STYLE, st);
        SetParent(g_bar, NULL);
        g_embedded = 0;
    }
    g_overlay = 0;
    g_taskbar = NULL;
    SetWindowRgn(g_bar, NULL, TRUE);
    /* 拖动中半透明，看得出脱离了任务栏 */
    LONG_PTR ex = GetWindowLongPtrW(g_bar, GWL_EXSTYLE);
    SetWindowLongPtrW(g_bar, GWL_EXSTYLE, ex | WS_EX_LAYERED | WS_EX_TOPMOST);
    SetLayeredWindowAttributes(g_bar, 0, 205, LWA_ALPHA);
    SetWindowPos(g_bar, HWND_TOPMOST, 0, 0, 0, 0,
                 SWP_NOMOVE | SWP_NOSIZE | SWP_NOACTIVATE | SWP_FRAMECHANGED | SWP_SHOWWINDOW);
    InvalidateRect(g_bar, NULL, TRUE);
}

static void bar_drop(int moved) {
    if (!g_bar || !moved) return;
    POINT pt;
    GetCursorPos(&pt);
    HMONITOR mon = MonitorFromPoint(pt, MONITOR_DEFAULTTONEAREST);
    MONITORINFOEXW mi;
    mi.cbSize = sizeof(mi);
    if (mon && GetMonitorInfoW(mon, (MONITORINFO *)&mi)) {
        wcsncpy(g_mon_device, mi.szDevice, 63);
        g_mon_device[63] = 0;
        cfg_save_monitor(g_mon_device);
    }
    LONG_PTR ex = GetWindowLongPtrW(g_bar, GWL_EXSTYLE);
    SetWindowLongPtrW(g_bar, GWL_EXSTYLE, ex & ~WS_EX_LAYERED);
    refresh_target_monitor(); /* 同时切到目标屏的 DPI */
    bar_attach();
    if (g_panel_visible) panel_place();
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
                            WS_POPUP | WS_CLIPCHILDREN, 0, 0, DP(BAR_W), DP(BAR_H), NULL, NULL, g_hinst, NULL);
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

static void fill_round(HDC dc, RECT *r, COLORREF fill, int radius, int border, COLORREF border_color) {
    HBRUSH br = CreateSolidBrush(fill);
    HPEN pen = border ? CreatePen(PS_SOLID, 1, border_color) : (HPEN)GetStockObject(NULL_PEN);
    HGDIOBJ ob = SelectObject(dc, br);
    HGDIOBJ op = SelectObject(dc, pen);
    RoundRect(dc, r->left, r->top, r->right, r->bottom, radius, radius);
    SelectObject(dc, op);
    SelectObject(dc, ob);
    if (border) DeleteObject(pen);
    DeleteObject(br);
}

static void bar_paint(HDC dc, int w, int h) {
    RECT rc = { 0, 0, w, h };
    FillRect(dc, &rc, g_br_bar);
    SetBkMode(dc, TRANSPARENT);

    int tbl_x, edit_x, edit_w, res_x, res_w;
    bar_geom(w, &tbl_x, &edit_x, &edit_w, &res_x, &res_w);
    int copy_w = DP(COPY_W), menu_w = DP(MENU_W);
    int copy_x = w - menu_w - copy_w;
    int copied = g_copied_tick && (GetTickCount() - g_copied_tick < 1200);

    /* 输入框底衬：圆角深/浅底，和任务栏搜索框一致 */
    RECT er = { edit_x - DP(5), DP(6), edit_x + edit_w + DP(5), h - DP(6) };
    fill_round(dc, &er, g_theme.edit_bg, DP(12), 1, g_theme.edit_border);

    /* 悬停底色（任务栏按钮 hover 同款） */
    if (g_hover) {
        RECT hr;
        if (g_hover == 1) { hr.left = tbl_x; hr.right = tbl_x + DP(TBL_W); }
        else if (g_hover == 2) { hr.left = copy_x; hr.right = copy_x + copy_w; }
        else if (g_hover == 4) { hr.left = DP(4); hr.right = DP(4) + DP(GRIP_W); }
        else { hr.left = w - menu_w; hr.right = w; }
        hr.top = DP(5); hr.bottom = h - DP(5);
        fill_round(dc, &hr, g_theme.hover, DP(10), 0, 0);
    }

    /* 左侧拖动点：2 列 x 3 行 小圆点（按住可拖到别的屏幕的任务栏） */
    {
        HBRUSH gb = CreateSolidBrush(g_theme.muted);
        int gcx = DP(4) + DP(GRIP_W) / 2;
        int gcy = h / 2;
        int dot = DP(2), step = DP(5);
        int x0 = gcx - step / 2, y0 = gcy - step - dot / 2;
        for (int c = 0; c < 2; c++) {
            for (int r = 0; r < 3; r++) {
                int dx = x0 + c * step, dy = y0 + r * step;
                RECT dr = { dx, dy, dx + dot, dy + dot };
                FillRect(dc, &dr, gb);
            }
        }
        DeleteObject(gb);
    }

    /* 左侧「表格」按钮：3x3 网格图标，点击开合表格面板 */
    int cx = tbl_x + DP(TBL_W) / 2;
    int cy = h / 2 - (g_panel_visible ? DP(2) : 0);
    int cell = DP(4), gap = DP(2);
    int total = cell * 3 + gap * 2;
    int ox = cx - total / 2, oy = cy - total / 2;
    HBRUSH ib = CreateSolidBrush(g_panel_visible ? g_theme.accent : g_theme.text);
    for (int r = 0; r < 3; r++) {
        for (int c = 0; c < 3; c++) {
            RECT cr = { ox + c * (cell + gap), oy + r * (cell + gap),
                        ox + c * (cell + gap) + cell, oy + r * (cell + gap) + cell };
            FillRect(dc, &cr, ib);
        }
    }
    DeleteObject(ib);

    /* 面板打开：按钮下方强调色指示条（任务栏活动应用同款） */
    if (g_panel_visible) {
        RECT ar = { cx - DP(8), h - DP(5), cx + DP(8), h - DP(3) };
        fill_round(dc, &ar, g_theme.accent, DP(3), 0, 0);
    }

    HGDIOBJ old = SelectObject(dc, g_font_ui ? g_font_ui : GetStockObject(DEFAULT_GUI_FONT));

    /* 复制按钮 */
    SetTextColor(dc, copied ? g_theme.ok : g_theme.text);
    RECT cr = { copy_x, 0, copy_x + copy_w, h };
    DrawTextW(dc, copied ? L"\u5df2\u590d\u5236" : L"\u590d\u5236", -1, &cr,
              DT_CENTER | DT_VCENTER | DT_SINGLELINE);

    /* 右侧 ≡ */
    SetTextColor(dc, g_theme.text);
    RECT mr = { w - menu_w, 0, w, h };
    DrawTextW(dc, L"\u2261", -1, &mr, DT_CENTER | DT_VCENTER | DT_SINGLELINE);

    SelectObject(dc, old);

    /* 边框 */
    HPEN pen = CreatePen(PS_SOLID, 1, g_theme.border);
    HGDIOBJ oldpen = SelectObject(dc, pen);
    HGDIOBJ oldbr = SelectObject(dc, GetStockObject(NULL_BRUSH));
    if (g_overlay) RoundRect(dc, 0, 0, w, h, DP(16), DP(16));
    else Rectangle(dc, 0, 0, w, h);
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
        ui_fonts_update();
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
        SetTextColor(dc, g_theme.text);
        SetBkColor(dc, g_theme.edit_bg);
        return (LRESULT)g_br_edit;
    }
    case WM_CTLCOLORSTATIC: {
        HDC dc = (HDC)wp;
        SetTextColor(dc, accent_text_color());
        SetBkColor(dc, g_theme.bar);
        return (LRESULT)g_br_bar;
    }
    case WM_MOUSEMOVE: {
        if (g_drag_pending || g_drag_active) {
            POINT p;
            GetCursorPos(&p);
            if (!g_drag_active) {
                if (abs(p.x - g_drag_start.x) > DP(4) || abs(p.y - g_drag_start.y) > DP(4)) {
                    g_drag_active = 1;
                    bar_detach_for_drag();
                }
            }
            if (g_drag_active) {
                SetWindowPos(hwnd, HWND_TOPMOST, p.x - g_drag_off.x, p.y - g_drag_off.y, 0, 0,
                             SWP_NOSIZE | SWP_NOACTIVATE);
            }
            return 0;
        }
        RECT rc;
        GetClientRect(hwnd, &rc);
        int hv = bar_hit_button(rc.right, GET_X_LPARAM(lp));
        if (hv != g_hover) {
            g_hover = hv;
            InvalidateRect(hwnd, NULL, FALSE);
        }
        if (!g_tracking) {
            TRACKMOUSEEVENT tme;
            memset(&tme, 0, sizeof(tme));
            tme.cbSize = sizeof(tme);
            tme.dwFlags = TME_LEAVE;
            tme.hwndTrack = hwnd;
            TrackMouseEvent(&tme);
            g_tracking = 1;
        }
        return 0;
    }
    case WM_MOUSELEAVE:
        g_tracking = 0;
        if (g_hover) {
            g_hover = 0;
            InvalidateRect(hwnd, NULL, FALSE);
        }
        return 0;
    case WM_LBUTTONDOWN: {
        int x = GET_X_LPARAM(lp);
        RECT rc;
        GetClientRect(hwnd, &rc);
        int tbl_x, edit_x, edit_w, res_x, res_w;
        bar_geom(rc.right, &tbl_x, &edit_x, &edit_w, &res_x, &res_w);
        int copy_x = rc.right - DP(MENU_W) - DP(COPY_W);
        if (x >= DP(4) && x < DP(4) + DP(GRIP_W)) {
            /* 按住拖动点：拖到别的屏幕即挂到那块屏的任务栏 */
            g_drag_pending = 1;
            g_drag_active = 0;
            GetCursorPos(&g_drag_start);
            RECT br;
            GetWindowRect(hwnd, &br);
            g_drag_off.x = g_drag_start.x - br.left;
            g_drag_off.y = g_drag_start.y - br.top;
            SetCapture(hwnd);
            return 0;
        }
        if (x >= rc.right - DP(MENU_W)) {
            show_menu();
        } else if (x >= copy_x) {
            do_copy();
        } else if (x >= tbl_x && x < tbl_x + DP(TBL_W)) {
            toggle_panel(); /* 表格按钮 */
        } else if (x >= res_x) {
            toggle_panel(); /* 点结果区也开合表格（复制有专门按钮，且回车已自动复制） */
        } else {
            toggle_panel();
        }
        return 0;
    }
    case WM_LBUTTONUP:
        if (g_drag_pending || g_drag_active) {
            int a = g_drag_active;
            g_drag_pending = 0;
            g_drag_active = 0;
            ReleaseCapture();
            if (a) bar_drop(1);
        }
        return 0;
    case WM_CAPTURECHANGED:
        if (g_drag_pending || g_drag_active) {
            int a = g_drag_active;
            g_drag_pending = 0;
            g_drag_active = 0;
            bar_drop(a);
        }
        return 0;
    case WM_SETCURSOR:
        if (LOWORD(lp) == HTCLIENT) {
            POINT p;
            GetCursorPos(&p);
            ScreenToClient(hwnd, &p);
            if (p.x >= DP(4) && p.x < DP(4) + DP(GRIP_W) && !g_drag_active) {
                SetCursor(LoadCursorW(NULL, IDC_SIZEALL));
                return TRUE;
            }
        }
        break;
    case WM_COMMAND:
        if (LOWORD(wp) == IDC_BAR_EDIT && HIWORD(wp) == EN_CHANGE) sync_schedule();
        return 0;
    case WM_SETTINGCHANGE:
        if (!lp || !wcscmp((const wchar_t *)lp, L"ImmersiveColorSet")) theme_refresh();
        return 0;
    case WM_DWMCOLORIZATIONCOLORCHANGED:
    case WM_THEMECHANGED:
        theme_refresh();
        return 0;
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
    case WM_APP_SAVE:
        do_save_pending();
        return 0;
    case WM_APP_OPEN:
        do_open_pending();
        return 0;
    case WM_SETTINGCHANGE:
        if (!lp || !wcscmp((const wchar_t *)lp, L"ImmersiveColorSet")) theme_refresh();
        return 0;
    case WM_DWMCOLORIZATIONCOLORCHANGED:
    case WM_THEMECHANGED:
        theme_refresh();
        return 0;
    case WM_DISPLAYCHANGE:
        refresh_target_monitor(); /* 屏幕增删/分辨率变化：目标屏可能失效，回退主屏 */
        if (g_bar && !g_drag_active) {
            bar_attach();
            if (g_panel_visible) panel_place();
        }
        return 0;
    case WM_TIMER:
        if (wp == TIMER_SYNC) {
            KillTimer(hwnd, TIMER_SYNC);
            g_sync_timer_on = 0;
            sync_push_now();
            return 0;
        }
        if (wp == TIMER_TICK) {
            if (g_copied_tick && GetTickCount() - g_copied_tick >= 1200) {
                g_copied_tick = 0;
                if (g_bar) InvalidateRect(g_bar, NULL, FALSE);
            }
            if (++g_timer_div >= 10) { /* 3 秒兜底轮询一次主题，防漏广播 */
                g_timer_div = 0;
                theme_refresh();
            }
            if (g_overlay) overlay_update();
            if (g_panel_visible) {
                HWND fg = GetForegroundWindow();
                int ours = fg && (fg == g_panel || fg == g_bar || IsChild(g_panel, fg) ||
                                  (g_bar && IsChild(g_bar, fg)));
                if (!ours && fg && IsChild(g_taskbar, fg)) {
                    /* 点在任务栏上：点在我们条内则保留，点任务栏别处则收起 */
                    POINT pt;
                    RECT br;
                    GetCursorPos(&pt);
                    if (g_bar && GetWindowRect(g_bar, &br) && PtInRect(&br, pt)) ours = 1;
                }
                if (fg && !ours) hide_panel();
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
    if (g_bar) InvalidateRect(g_bar, NULL, FALSE);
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
    if (g_bar) InvalidateRect(g_bar, NULL, FALSE);
    theme_push_page();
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
        HBRUSH b = CreateSolidBrush(g_theme.panel_bg);
        FillRect(dc, &rc, b);
        DeleteObject(b);
        HPEN pen = CreatePen(PS_SOLID, 1, g_theme.panel_border);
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
    wcscpy(g_nid.szTip, L"Excel \u8ba1\u7b97\u5668 v4.1");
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
    if (mtx && GetLastError() == ERROR_ALREADY_EXISTS) {
        /* 已有实例常驻：若不提示，用户会以为自己启动的是新解压的这份，看到的却是旧进程的窗口 */
        wchar_t oldpath[MAX_PATH * 2] = L"（未能读取路径）";
        HWND existing = FindWindowW(L"ExcelCalcBar", NULL);
        if (!existing) existing = FindWindowW(L"ExcelCalcPanel", NULL);
        if (existing) {
            DWORD pid = 0;
            GetWindowThreadProcessId(existing, &pid);
            HANDLE hp = OpenProcess(PROCESS_QUERY_LIMITED_INFORMATION, FALSE, pid);
            if (hp) {
                DWORD n = MAX_PATH * 2;
                if (!QueryFullProcessImageNameW(hp, 0, oldpath, &n)) oldpath[0] = 0;
                CloseHandle(hp);
            }
        }
        wchar_t msg[MAX_PATH * 4];
        swprintf(msg, MAX_PATH * 4,
                 L"Excel 计算器已经有一个实例在运行：\n%ls\n\n正在显示的是上面这个旧实例的窗口。\n请先右键托盘图标 → 退出（或在任务管理器结束 ExcelCalc.exe），再启动本程序（%ls）。",
                 oldpath, g_page);
        MessageBoxW(NULL, msg, L"Excel 计算器", MB_OK | MB_ICONINFORMATION | MB_SETFOREGROUND);
        return 0;
    }

    enable_dpi_awareness();
    init_dpi();
    init_paths();
    cfg_load_monitor();

    if (FAILED(CoInitializeEx(NULL, COINIT_APARTMENTTHREADED))) return 1;

    theme_load();
    brushes_update();
    refresh_target_monitor();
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
