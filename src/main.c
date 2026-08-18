/*
 * main.c — Word 表格计算域外置工具（悬浮窗）
 *
 * 功能：
 *   - 200ms 轮询 Word 当前选区 → 实时显示「表·行·列」
 *   - 输入公式（免等号，支持单元格引用 + 命名变量）→ 实时预览
 *   - 点「填入」→ 结果写入 Word 当前单元格
 *   - 变量管理：WT/g 等命名参数
 *
 * 编译（Linux 交叉编译）：
 *   x86_64-w64-mingw32-gcc -O2 -mwindows -D_WIN32_WINNT=0x0A00 \
 *     main.c word_com.c formula.c -o WordCalc.exe \
 *     -lgdi32 -luser32 -lole32 -loleaut32 -luuid -static
 */
#define WIN32_LEAN_AND_MEAN
#define UNICODE
#define _UNICODE
#include <windows.h>
#include <windowsx.h>
#include <stdio.h>
#include <stdlib.h>
#include <string.h>
#include <math.h>
#include "word_com.h"
#include "formula.h"

/* ---------------- 常量 ---------------- */
#define TITLEBAR_H 34
#define ID_BTN_PIN   1001
#define ID_BTN_MIN   1002
#define ID_BTN_CLOSE 1003
#define ID_BTN_FILL  1004
#define ID_BTN_VAR   1005
#define ID_BTN_SEL   1007
#define ID_BTN_DIAG  1008
#define ID_EDIT_FX   1006
#define ID_TIMER_POLL 1
#define ID_TIMER_PREV 2

#define MAX_VARS 64

/* ---------------- 全局 ---------------- */
static HWND g_hwnd, g_edit_fx, g_static_pos, g_static_prev, g_static_status;
static HFONT g_font, g_font_bold;
static int g_pinned = 0, g_hover_btn = 0, g_mouse_in = 0;
static int g_connected = 0;
static struct WordSel g_sel = { 0 };
static int g_sel_valid = 0;

/* 变量表 */
struct Var { char name[24]; double value; };
static struct Var g_vars[MAX_VARS];
static int g_nvars = 0;

/* ---------------- 变量管理 ---------------- */
static int var_find(const char *name) {
    for (int i = 0; i < g_nvars; i++)
        if (_stricmp(g_vars[i].name, name) == 0) return i;
    return -1;
}
static void var_set(const char *name, double v) {
    int i = var_find(name);
    if (i >= 0) { g_vars[i].value = v; return; }
    if (g_nvars < MAX_VARS) {
        strncpy(g_vars[g_nvars].name, name, 23);
        g_vars[g_nvars].name[23] = 0;
        g_vars[g_nvars].value = v;
        g_nvars++;
    }
}
static int var_get(void *ud, const char *name, double *out) {
    (void)ud;
    int i = var_find(name);
    if (i >= 0) { *out = g_vars[i].value; return 1; }
    return 0;
}
static void var_load_defaults(void) {
    var_set("g", 9.81);        /* 重力加速度 */
    var_set("PI", 3.141592653589793);
}

/* ---------------- 单元格取值回调（读 Word 表格） ---------------- */
static void get_cell_cb(void *ud, int row, int col, struct CellVal *out) {
    (void)ud;
    out->is_num = 0;
    out->num = 0;
    out->text[0] = 0;
    /* row/col 是 0-based → 转 1-based 读 Word */
    wchar_t wbuf[64];
    if (word_get_cell_value(row + 1, col + 1, wbuf, 64)) {
        char buf[64];
        WideCharToMultiByte(CP_ACP, 0, wbuf, -1, buf, sizeof buf, NULL, NULL);
        /* 尝试转数值 */
        char *end;
        double v = strtod(buf, &end);
        if (end != buf && *end == 0) {
            out->is_num = 1;
            out->num = v;
        } else {
            strncpy(out->text, buf, 127);
            out->text[127] = 0;
        }
    }
}

/* ---------------- 公式求值预览 ---------------- */
static void update_preview(void) {
    wchar_t wbuf[256];
    GetWindowTextW(g_edit_fx, wbuf, 256);
    char buf[256];
    WideCharToMultiByte(CP_ACP, 0, wbuf, -1, buf, sizeof buf, NULL, NULL);
    if (!buf[0]) {
        SetWindowTextW(g_static_prev, L"");
        return;
    }
    struct FormulaCtx ctx = { 0 };
    ctx.get_cell = get_cell_cb;
    ctx.get_var = var_get;
    ctx.ud = NULL;
    double result = 0;
    char out[128];
    enum FormulaErr e = formula_eval_text(buf, &ctx, out, sizeof out);
    wchar_t wout[160];
    if (e == FORMULA_OK) {
        swprintf(wout, 160, L"\u7ed3\u679c: %S", out);
    } else {
        swprintf(wout, 160, L"\u9519\u8bef: %S", formula_err_str(e));
    }
    SetWindowTextW(g_static_prev, wout);
}

/* ---------------- 轮询 Word 选区 ---------------- */
static void poll_word(void) {
    if (!g_connected) {
        g_connected = word_connect();
        if (g_connected) {
            SetWindowTextW(g_static_status, L"\u5df2\u8fde\u63a5 Word");
        } else {
            /* 显示连接失败的具体原因 */
            const wchar_t *err = word_last_error();
            SetWindowTextW(g_static_status, err && err[0] ? err : L"\u8fde\u63a5\u5931\u8d25");
        }
    }
    if (!g_connected) return;
    struct WordSel sel;
    if (word_get_selection(&sel)) {
        g_sel = sel;
        g_sel_valid = 1;
        wchar_t wbuf[160];
        /* 列号转字母（A=1） */
        wchar_t colname[8] = L"";
        int c = sel.col;
        int i = 0;
        while (c > 0 && i < 6) {
            colname[i++] = (wchar_t)(L'A' + (c - 1) % 26);
            c = (c - 1) / 26;
        }
        colname[i] = 0;
        /* 反转 */
        for (int j = 0; j < i / 2; j++) {
            wchar_t t = colname[j];
            colname[j] = colname[i - 1 - j];
            colname[i - 1 - j] = t;
        }
        swprintf(wbuf, 160, L"\u5f53\u524d: \u7b2c%ld\u884c \u7b2c%ld\u5217  (%ls%ld)",
                 sel.row, sel.col, colname, sel.row);
        SetWindowTextW(g_static_pos, wbuf);
    } else {
        g_sel_valid = 0;
        /* 有错误则显示具体原因，否则提示点击 */
        const wchar_t *err = word_last_error();
        if (err && err[0]) {
            SetWindowTextW(g_static_pos, err);
        } else {
            SetWindowTextW(g_static_pos, L"\u5f53\u524d: \u8bf7\u5728 Word \u8868\u683c\u4e2d\u70b9\u51fb\u5355\u5143\u683c");
        }
    }
}

/* ---------------- 填入 Word ---------------- */
static void do_fill(void) {
    if (!g_sel_valid) {
        MessageBoxW(g_hwnd, L"\u8bf7\u5148\u5728 Word \u8868\u683c\u4e2d\u70b9\u51fb\u76ee\u6807\u5355\u5143\u683c\u3002",
                    L"Word \u8ba1\u7b97\u5668", MB_OK | MB_ICONWARNING);
        return;
    }
    wchar_t wbuf[256];
    GetWindowTextW(g_edit_fx, wbuf, 256);
    char buf[256];
    WideCharToMultiByte(CP_ACP, 0, wbuf, -1, buf, sizeof buf, NULL, NULL);
    if (!buf[0]) return;
    struct FormulaCtx ctx = { 0 };
    ctx.get_cell = get_cell_cb;
    ctx.get_var = var_get;
    double result = 0;
    char out[128];
    enum FormulaErr e = formula_eval_text(buf, &ctx, out, sizeof out);
    if (e != FORMULA_OK) {
        wchar_t werr[200];
        swprintf(werr, 200, L"\u516c\u5f0f\u9519\u8bef: %S", formula_err_str(e));
        MessageBoxW(g_hwnd, werr, L"Word \u8ba1\u7b97\u5668", MB_OK | MB_ICONWARNING);
        return;
    }
    wchar_t wout[128];
    MultiByteToWideChar(CP_ACP, 0, out, -1, wout, 128);
    if (word_set_cell_text(wout)) {
        SetWindowTextW(g_static_status, L"\u5df2\u586b\u5165 \u2713");
    } else {
        SetWindowTextW(g_static_status, L"\u586b\u5165\u5931\u8d25\uff1a\u65e0\u6cd5\u8fde\u63a5 Word");
    }
}

/* ---------------- 变量管理对话框 ---------------- */
/* 简单编辑：一个多行 EDIT 框，格式 "名=值" 每行一个 */
static HWND g_dlg_edit;
static INT_PTR CALLBACK var_dlg_proc(HWND hwnd, UINT msg, WPARAM wp, LPARAM lp) {
    switch (msg) {
    case WM_INITDIALOG: {
        char content[4096] = "";
        int len = 0;
        for (int i = 0; i < g_nvars; i++) {
            len += snprintf(content + len, sizeof content - len, "%s=%.6g\n",
                            g_vars[i].name, g_vars[i].value);
        }
        wchar_t wc[4096];
        MultiByteToWideChar(CP_ACP, 0, content, -1, wc, 4096);
        g_dlg_edit = GetDlgItem(hwnd, 101);
        SetWindowTextW(g_dlg_edit, wc);
        return TRUE;
    }
    case WM_COMMAND:
        if (LOWORD(wp) == IDOK) {
            wchar_t wc[4096];
            GetWindowTextW(g_dlg_edit, wc, 4096);
            char content[4096];
            WideCharToMultiByte(CP_ACP, 0, wc, -1, content, sizeof content, NULL, NULL);
            /* 解析：每行 "名=值" */
            g_nvars = 0;
            char *line = strtok(content, "\r\n");
            while (line && g_nvars < MAX_VARS) {
                char *eq = strchr(line, '=');
                if (eq && eq > line) {
                    *eq = 0;
                    char *name = line;
                    double v = atof(eq + 1);
                    var_set(name, v);
                }
                line = strtok(NULL, "\r\n");
            }
            if (var_find("g") < 0) var_set("g", 9.81);
            EndDialog(hwnd, IDOK);
            return TRUE;
        }
        if (LOWORD(wp) == IDCANCEL) { EndDialog(hwnd, IDCANCEL); return TRUE; }
        break;
    }
    return FALSE;
}


/* 变量对话框子窗口过程（静态，避免嵌套函数） */
static HWND g_var_dlg = NULL;
static LRESULT CALLBACK var_dlg_sub_proc(HWND h, UINT m, WPARAM w, LPARAM l) {
    if (m == WM_COMMAND) {
        if (LOWORD(w) == 1) {
            HWND e = GetDlgItem(h, 101);
            wchar_t wbuf[4096];
            GetWindowTextW(e, wbuf, 4096);
            char buf[4096];
            WideCharToMultiByte(CP_ACP, 0, wbuf, -1, buf, sizeof buf, NULL, NULL);
            g_nvars = 0;
            char *line = strtok(buf, "\r\n");
            while (line && g_nvars < MAX_VARS) {
                char *eq = strchr(line, '=');
                if (eq && eq > line) {
                    *eq = 0;
                    var_set(line, atof(eq + 1));
                }
                line = strtok(NULL, "\r\n");
            }
            if (var_find("g") < 0) var_set("g", 9.81);
            DestroyWindow(h);
            g_var_dlg = NULL;
            update_preview();
            return 0;
        }
        if (LOWORD(w) == 2) { DestroyWindow(h); g_var_dlg = NULL; return 0; }
        if (LOWORD(w) == 101 && HIWORD(w) == EN_CHANGE) return 0;
    }
    return DefWindowProcW(h, m, w, l);
}

static void show_var_dialog(void) {
    /* 用 DialogBoxIndirect 构建内存对话框：EDIT(101) + OK(1) + Cancel(2) */
    /* DLGTEMPLATE 内存布局 */
    struct { 
        DLGTEMPLATE t;
        WORD extra[1];
    } tmpl = { 0 };
    tmpl.t.style = DS_MODALFRAME | DS_SETFONT | WS_POPUP | WS_CAPTION | WS_SYSMENU;
    tmpl.t.cdit = 3;
    tmpl.t.x = 0; tmpl.t.y = 0; tmpl.t.cx = 56; tmpl.t.cy = 24;
    /* 标题 + 字体（需在模板后附加）—— 简化：标题用空 */
    /* 构建完整模板太繁琐，改用 CreateDialogIndirect 复杂；直接手写简易方案：
       用一个临时子窗口 EDIT + 按钮，模态循环。 */
    /* 更简单可靠的方案：复用主窗口的临时状态，弹出可编辑子窗口 */
    if (g_var_dlg) { SetForegroundWindow(g_var_dlg); return; }
    g_var_dlg = CreateWindowExW(WS_EX_DLGMODALFRAME, L"#32770", L"\u53d8\u91cf\u8bbe\u7f6e",
        WS_POPUP | WS_CAPTION | WS_SYSMENU | WS_VISIBLE,
        CW_USEDEFAULT, CW_USEDEFAULT, 340, 260, g_hwnd, NULL, GetModuleHandle(NULL), NULL);
    if (!g_var_dlg) return;
    /* 多行编辑框 */
    HWND edit = CreateWindowExW(WS_EX_CLIENTEDGE, L"EDIT", L"",
        WS_CHILD | WS_VISIBLE | ES_MULTILINE | ES_AUTOVSCROLL | WS_VSCROLL | ES_WANTRETURN,
        10, 10, 304, 180, g_var_dlg, (HMENU)101, GetModuleHandle(NULL), NULL);
    SendMessageW(edit, WM_SETFONT, (WPARAM)g_font, TRUE);
    /* 填充当前变量 */
    char content[4096] = "";
    int len = 0;
    for (int i = 0; i < g_nvars; i++) {
        len += snprintf(content + len, sizeof content - len, "%s=%.6g\n",
                        g_vars[i].name, g_vars[i].value);
    }
    wchar_t wc[4096];
    MultiByteToWideChar(CP_ACP, 0, content, -1, wc, 4096);
    SetWindowTextW(edit, wc);
    /* 按钮 */
    HWND ok = CreateWindowExW(0, L"BUTTON", L"\u4fdd\u5b58",
        WS_CHILD | WS_VISIBLE | BS_PUSHBUTTON, 120, 200, 90, 28, g_var_dlg, (HMENU)1, GetModuleHandle(NULL), NULL);
    SendMessageW(ok, WM_SETFONT, (WPARAM)g_font, TRUE);
    HWND cancel = CreateWindowExW(0, L"BUTTON", L"\u53d6\u6d88",
        WS_CHILD | WS_VISIBLE | BS_PUSHBUTTON, 220, 200, 90, 28, g_var_dlg, (HMENU)2, GetModuleHandle(NULL), NULL);
    SendMessageW(cancel, WM_SETFONT, (WPARAM)g_font, TRUE);

    SetWindowTextW(edit, wc);
    /* 子窗口处理 */
    SetWindowLongPtrW(g_var_dlg, GWLP_WNDPROC, (LONG_PTR)var_dlg_sub_proc);
}

/* ---------------- 标题栏绘制 ---------------- */
#define CLR_TITLE     RGB(22, 34, 52)
#define CLR_TITLE_HOT RGB(40, 60, 90)
#define CLR_CLOSE_HOT RGB(200, 50, 50)

static void draw_titlebar(HDC dc) {
    RECT client;
    GetClientRect(g_hwnd, &client);
    RECT rc = { 0, 0, client.right, TITLEBAR_H };
    HBRUSH b = CreateSolidBrush(CLR_TITLE);
    FillRect(dc, &rc, b);
    DeleteObject(b);
    SetBkMode(dc, TRANSPARENT);
    SetTextColor(dc, RGB(230, 238, 248));
    HFONT tf = CreateFont(-14, 0, 0, 0, FW_SEMIBOLD, 0, 0, 0, DEFAULT_CHARSET,
                          0, 0, CLEARTYPE_QUALITY, 0, L"Microsoft YaHei");
    HGDIOBJ old = SelectObject(dc, tf);
    RECT tr = { 12, 0, client.right - 130, TITLEBAR_H };
    DrawTextW(dc, L"Word \u8ba1\u7b97\u5668", -1, &tr, DT_LEFT | DT_VCENTER | DT_SINGLELINE);
    SelectObject(dc, old);
    DeleteObject(tf);

    /* 置顶 */
    RECT pr = { client.right - 120, 6, client.right - 88, TITLEBAR_H - 6 };
    HBRUSH pb = CreateSolidBrush(g_hover_btn == 1 ? CLR_TITLE_HOT : CLR_TITLE);
    FillRect(dc, &pr, pb);
    DeleteObject(pb);
    SetTextColor(dc, g_pinned ? RGB(120, 200, 255) : RGB(200, 210, 225));
    DrawTextW(dc, L"\u9876\u7f6e", -1, &pr, DT_CENTER | DT_VCENTER | DT_SINGLELINE);

    RECT mr = { client.right - 84, 6, client.right - 52, TITLEBAR_H - 6 };
    HBRUSH mb = CreateSolidBrush(g_hover_btn == 2 ? CLR_TITLE_HOT : CLR_TITLE);
    FillRect(dc, &mr, mb);
    DeleteObject(mb);
    SetTextColor(dc, RGB(200, 210, 225));
    DrawTextW(dc, L"\u2014", -1, &mr, DT_CENTER | DT_VCENTER | DT_SINGLELINE);

    RECT cr = { client.right - 48, 6, client.right - 12, TITLEBAR_H - 6 };
    HBRUSH cb = CreateSolidBrush(g_hover_btn == 3 ? CLR_CLOSE_HOT : CLR_TITLE);
    FillRect(dc, &cr, cb);
    DeleteObject(cb);
    SetTextColor(dc, RGB(230, 240, 250));
    DrawTextW(dc, L"X", -1, &cr, DT_CENTER | DT_VCENTER | DT_SINGLELINE);

    HPEN pen = CreatePen(PS_SOLID, 1, RGB(45, 62, 88));
    HGDIOBJ op = SelectObject(dc, pen);
    MoveToEx(dc, 0, TITLEBAR_H - 1, NULL);
    LineTo(dc, client.right, TITLEBAR_H - 1);
    SelectObject(dc, op);
    DeleteObject(pen);
}

/* ---------------- 窗口过程 ---------------- */
static LRESULT CALLBACK wnd_proc(HWND hwnd, UINT msg, WPARAM wp, LPARAM lp) {
    switch (msg) {
    case WM_PAINT: {
        PAINTSTRUCT ps;
        HDC dc = BeginPaint(hwnd, &ps);
        draw_titlebar(dc);
        EndPaint(hwnd, &ps);
        return 0;
    }
    case WM_TIMER:
        if (wp == ID_TIMER_POLL) { poll_word(); return 0; }
        if (wp == ID_TIMER_PREV) { update_preview(); return 0; }
        break;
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
        if (g_hover_btn) { g_hover_btn = 0; InvalidateRect(hwnd, NULL, TRUE); }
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
    case WM_COMMAND:
        if (LOWORD(wp) == ID_BTN_FILL) { do_fill(); return 0; }
        if (LOWORD(wp) == ID_BTN_VAR) { show_var_dialog(); return 0; }
        if (LOWORD(wp) == ID_BTN_SEL) {
            if (!g_sel_valid) {
                MessageBoxW(g_hwnd, L"\u8bf7\u5148\u5728 Word \u8868\u683c\u4e2d\u70b9\u51fb\u76ee\u6807\u5355\u5143\u683c\u3002",
                            L"Word \u8ba1\u7b97\u5668", MB_OK | MB_ICONWARNING);
                return 0;
            }
            if (word_select_current_cell()) {
                SetWindowTextW(g_static_status, L"\u5df2\u9ad8\u4eae\u9009\u4e2d\u5355\u5143\u683c");
            } else {
                SetWindowTextW(g_static_status, L"\u9ad8\u4eae\u5931\u8d25\uff1a\u65e0\u6cd5\u8fde\u63a5 Word");
            }
            return 0;
        }
        if (LOWORD(wp) == ID_BTN_DIAG) {
            /* 诊断：使用公开 API 逐步测试 */
            wchar_t buf[1024];
            int len = 0;
            len += swprintf(buf + len, 1024 - len, L"1. \u8fde\u63a5: %s\n",
                            word_connect() ? L"OK" : L"FAIL");
            if (word_connected()) {
                struct WordSel sel;
                int got = word_get_selection(&sel);
                if (got) {
                    len += swprintf(buf + len, 1024 - len, L"2. \u9009\u533a: \u7b2c%ld\u884c \u7b2c%ld\u5217\n",
                                    sel.row, sel.col);
                } else {
                    const wchar_t *err = word_last_error();
                    len += swprintf(buf + len, 1024 - len, L"2. \u9009\u533a\u8bc6\u522b: \u672a\u83b7\u5f97 (%ls)\n",
                                    err && err[0] ? err : L"\u4e0d\u5728\u8868\u683c\u6216 Cells \u5931\u8d25");
                }
                /* 尝试读单元格值验证 COM 深度 */
                wchar_t val[64];
                if (word_get_cell_value(1, 1, val, 64)) {
                    len += swprintf(buf + len, 1024 - len, L"3. \u8bfb A1: %ls\n", val);
                } else {
                    len += swprintf(buf + len, 1024 - len, L"3. \u8bfb A1: \u5931\u8d25\n");
                }
            } else {
                const wchar_t *err = word_last_error();
                len += swprintf(buf + len, 1024 - len, L"2. \u8fde\u63a5\u8be6\u60c5: %ls\n",
                                err && err[0] ? err : L"\u672a\u77e5");
            }
            MessageBoxW(g_hwnd, buf, L"\u8bca\u65ad\u7ed3\u679c", MB_OK | MB_ICONINFORMATION);
            return 0;
        }
        break;
    case WM_DESTROY:
        word_disconnect();
        PostQuitMessage(0);
        return 0;
    }
    return DefWindowProc(hwnd, msg, wp, lp);
}

/* ---------------- 入口 ---------------- */
int WINAPI WinMain(HINSTANCE hInst, HINSTANCE hPrev, LPSTR lpCmdLine, int nCmdShow) {
    (void)hPrev; (void)lpCmdLine;

    var_load_defaults();

    WNDCLASS wc = { 0 };
    wc.style = CS_HREDRAW | CS_VREDRAW;
    wc.lpfnWndProc = wnd_proc;
    wc.hInstance = hInst;
    wc.hCursor = LoadCursor(NULL, IDC_ARROW);
    wc.hbrBackground = (HBRUSH)(COLOR_BTNFACE + 1);
    wc.lpszClassName = L"WordCalcFloat";
    RegisterClass(&wc);

    g_hwnd = CreateWindowExW(
        WS_EX_APPWINDOW,
        L"WordCalcFloat", L"Word \u8ba1\u7b97\u5668",
        WS_POPUP | WS_VISIBLE,
        CW_USEDEFAULT, CW_USEDEFAULT, 470, 250,
        NULL, NULL, hInst, NULL);
    if (!g_hwnd) return 1;

    g_font = CreateFont(-13, 0, 0, 0, FW_NORMAL, 0, 0, 0, DEFAULT_CHARSET,
                        0, 0, CLEARTYPE_QUALITY, 0, L"Microsoft YaHei");
    g_font_bold = CreateFont(-13, 0, 0, 0, FW_BOLD, 0, 0, 0, DEFAULT_CHARSET,
                             0, 0, CLEARTYPE_QUALITY, 0, L"Microsoft YaHei");

    /* 控件 */
    g_static_pos = CreateWindowExW(0, L"STATIC", L"\u5f53\u524d: \u8bf7\u5728 Word \u8868\u683c\u4e2d\u70b9\u51fb\u5355\u5143\u683c",
        WS_CHILD | WS_VISIBLE | SS_LEFT, 12, 42, 330, 20, g_hwnd, NULL, hInst, NULL);
    SendMessageW(g_static_pos, WM_SETFONT, (WPARAM)g_font_bold, TRUE);

    /* 高亮选中按钮（Excel 式视觉反馈） */
    CreateWindowExW(0, L"BUTTON", L"\u9009\u4e2d\u5355\u5143\u683c",
        WS_CHILD | WS_VISIBLE | BS_PUSHBUTTON,
        346, 40, 100, 22, g_hwnd, (HMENU)ID_BTN_SEL, hInst, NULL);

    CreateWindowExW(0, L"STATIC", L"\u516c\u5f0f:",
        WS_CHILD | WS_VISIBLE, 12, 70, 44, 20, g_hwnd, NULL, hInst, NULL);
    g_edit_fx = CreateWindowExW(WS_EX_CLIENTEDGE, L"EDIT", L"",
        WS_CHILD | WS_VISIBLE | ES_AUTOHSCROLL | ES_LEFT,
        56, 68, 280, 24, g_hwnd, (HMENU)ID_EDIT_FX, hInst, NULL);
    SendMessageW(g_edit_fx, WM_SETFONT, (WPARAM)g_font, TRUE);

    CreateWindowExW(0, L"BUTTON", L"\u586b\u5165",
        WS_CHILD | WS_VISIBLE | BS_PUSHBUTTON,
        344, 68, 64, 24, g_hwnd, (HMENU)ID_BTN_FILL, hInst, NULL);

    g_static_prev = CreateWindowExW(0, L"STATIC", L"",
        WS_CHILD | WS_VISIBLE | SS_LEFT, 56, 96, 350, 20, g_hwnd, NULL, hInst, NULL);
    SendMessageW(g_static_prev, WM_SETFONT, (WPARAM)g_font, TRUE);

    CreateWindowExW(0, L"BUTTON", L"\u53d8\u91cf\u8bbe\u7f6e",
        WS_CHILD | WS_VISIBLE | BS_PUSHBUTTON,
        12, 120, 100, 24, g_hwnd, (HMENU)ID_BTN_VAR, hInst, NULL);

    g_static_status = CreateWindowExW(0, L"STATIC", L"\u672a\u8fde\u63a5 Word\uff08\u8bf7\u5148\u6253\u5f00\u6587\u6863\uff09",
        WS_CHILD | WS_VISIBLE | SS_LEFT, 120, 124, 280, 18, g_hwnd, NULL, hInst, NULL);
    SendMessageW(g_static_status, WM_SETFONT, (WPARAM)g_font, TRUE);

    /* 诊断按钮 */
    CreateWindowExW(0, L"BUTTON", L"\u8bca\u65ad",
        WS_CHILD | WS_VISIBLE | BS_PUSHBUTTON,
        12, 150, 70, 24, g_hwnd, (HMENU)ID_BTN_DIAG, hInst, NULL);

    /* 定时器 */
    SetTimer(g_hwnd, ID_TIMER_POLL, 200, NULL);
    SetTimer(g_hwnd, ID_TIMER_PREV, 300, NULL);

    ShowWindow(g_hwnd, nCmdShow);
    UpdateWindow(g_hwnd);
    /* 默认置顶 */
    g_pinned = 1;
    SetWindowPos(g_hwnd, HWND_TOPMOST, 0, 0, 0, 0, SWP_NOMOVE | SWP_NOSIZE);

    MSG msg;
    while (GetMessage(&msg, NULL, 0, 0)) {
        TranslateMessage(&msg);
        DispatchMessage(&msg);
    }
    return 0;
}
