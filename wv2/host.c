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
#include <winhttp.h>
#include <bcrypt.h>
#include <dbghelp.h>

/* v5.26 诊断日志/上报（定义在后，供早期函数前向声明） */
static void diag_log(const wchar_t *fmt, ...);
static void diag_open_logs(void);
static void diag_send_manual(void);
/* v5.29：--diag-winrust 专用诊断（winrust-diag.log，定义在诊断区） */
static void wr_diag(const wchar_t *fmt, ...);
static int g_wr_diag_on;


/* ---------------- 常量 ---------------- */
#define BAR_H 34
#define BAR_H2 42  /* 双行模式：AppBar 兜底/初始窗口逻辑高度（覆盖任务栏时仍贴任务栏条带） */
#define POP_W 460
#define POP_H 560
#define PANEL_MIN_W 380  /* 表格面板最小逻辑宽度（96dpi）：再窄顶栏按钮放不下 */
#define PANEL_MIN_H 260  /* 表格面板最小逻辑高度 */
#define IDLE_RELEASE_MS (5 * 60 * 1000)
#define IDC_BAR_EDIT 101

#define IDM_TOGGLE 3001
#define IDM_AUTOSTART 3003
#define IDM_EXIT 3004
#define IDM_CHECK_UPD 3005
#define IDM_HELP 3006
#define IDM_EDIT_DICT 3007   /* 编辑单位词典（UnitConvEditor.exe / unitconv.json） */
#define IDM_OPEN_LOGS 3008   /* v5.26：打开本地诊断日志目录 */
#define IDM_SEND_DIAG 3009   /* v5.26：发送诊断信息（用户确认后才上传） */
/* 设置子菜单：显示行数 / 字号 / 底栏位置 */
#define IDM_ROWS_1 3101
#define IDM_ROWS_2 3102
#define IDM_FONT_AUTO 3110
#define IDM_FONT_11 3111
#define IDM_FONT_13 3112
#define IDM_FONT_15 3113
#define IDM_POS_AUTO 3120
#define IDM_POS_LEFT 3121
#define IDM_POS_RIGHT 3122
#define IDM_RECENT 3200      /* 最近打开：3200 + 序号（最多 8 个） */
#define RECENT_MAX 8
#define IDM_PREC_10 3130
#define IDM_PREC_12 3131
#define IDM_PREC_15 3132
#define IDM_GROUP 3133
/* v5.30：结果格式（自动 / 分数 / 科学计数） */
#define IDM_FMT_AUTO 3134
#define IDM_FMT_FRAC 3135
#define IDM_FMT_SCI 3136
/* v5.30：累计器 Σ */
#define IDM_SUM_ADD 3140
#define IDM_SUM_COPY 3141
#define IDM_SUM_CLEAR 3142
#define IDM_HIST 3300        /* 计算历史：3300 + 序号（最多 HIST_MENU_MAX 个） */
#define IDM_HIST_CLEAR 3399
#define HIST_MAX 200         /* v6.3：历史容量（保留条数在 20~200 间可调） */
#define HIST_MENU_MAX 30     /* 右键菜单最多列出的条数，更多在工具面板里搜 */
#define HIST_CAP_DEF 50
#define HIST_STAR_MAX 200

#define WM_TRAY (WM_APP + 1)
#define WM_APPBAR (WM_APP + 2)
#define WM_APP_SAVE (WM_APP + 3)
#define WM_APP_OPEN (WM_APP + 4)
#define WM_APP_UPD (WM_APP + 5)
#define TIMER_TICK 1
#define TIMER_SYNC 2
#define TIMER_PREVIEW 3
#define TIMER_SUM 4          /* v5.30：累计器 Σ 的短暂提示到点后恢复结果行 */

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
    COLORREF err;          /* 算式/换算出错时的结果文字 */
    COLORREF panel_bg;
    COLORREF panel_border;
} Theme;
static Theme g_theme;
static HBRUSH g_br_bar, g_br_edit;

/* 底边栏各区域尺寸（96dpi） */
#define FIELD_H 30     /* 输入框（视觉）高度；窗口高度仍与任务栏条带对齐 */
#define EDIT_H 22      /* 原生 EDIT 控件高度 */
#define RES_W 128
#define COPY_W 48
#define BAR_W 380      /* 单行：嵌入/覆盖任务栏时的逻辑宽度 */
#define BAR_W2 300     /* 双行：上下两行更紧凑，宽度更窄 */
#define MIN_BAR_W 260  /* 单行：再窄就让位改走 AppBar，避免各区块叠在一起 */
#define MIN_BAR_W2 180 /* 双行：输入框独占一行，可以更窄 */
#define EDIT_MIN_W 60  /* 输入框最小宽（极限情况） */
#define EDIT_KEEP_W 150 /* 变窄时先压结果区，保住输入框至少这么宽 */
#define RES_MIN_W 56   /* 结果区最小宽 */
#define UI_FONT_PX 15  /* 底栏单行默认字号（96dpi） */
#define UI_FONT_PX2 12 /* 底栏双行默认字号：上行输入、下行结果，字更小 */
#define FONT_PX_MIN 9
#define FONT_PX_MAX 20
#define CFG_KEY L"Software\\ExcelCalc"

/* ---------------- 全局 ---------------- */
static HINSTANCE g_hinst;
static HWND g_app; /* 隐藏的常驻消息窗（托盘/定时器/任务栏重建消息都挂在它上面） */
static HWND g_bar, g_panel;
static HWND g_edit;               /* 底栏只有一个原生 EDIT，结果和按钮都是自绘 */
static WNDPROC g_edit_old;
static int g_dpi = 96;
static int g_embedded = 0;         /* 1 = 已嵌进任务栏 */
static int g_overlay = 0;          /* 1 = 顶层置顶窗盖在任务栏条带上（Win11 XAML 任务栏用） */
static int g_appbar_registered = 0;
static HWND g_taskbar = NULL;       /* 嵌入/覆盖时的任务栏窗口（Shell_TrayWnd / WinRust 的 topbar） */
static HWND g_attach_host = NULL;   /* 上一次 bar_attach 时的任务栏宿主：宿主换了（WinRust 启停）就重挂 */
static int g_panel_visible = 0;
static int g_panel_wl = POP_W, g_panel_hl = POP_H; /* 表格面板逻辑尺寸（96dpi，拖边缘可改，存注册表 PanelW/PanelH） */
static int g_rz_on = 0, g_rz_flags = 0;            /* 面板缩放拖动：1 左 2 右 4 上 8 下 */
static POINT g_rz_cur;                             /* 开始拖动时的光标屏幕坐标 */
static RECT g_rz_rect;                             /* 开始拖动时的面板窗口矩形 */
static HANDLE g_dict_proc = NULL;                  /* 单位词典编辑器进程（退出后重推词典） */
static DWORD g_last_hide_tick = 0;
static DWORD g_copied_tick = 0;
static UINT g_taskbar_created = 0;
static UINT g_msg_wr_style = 0;   /* WinRust 换样式/配色时广播的注册消息 */
static NOTIFYICONDATAW g_nid;
static wchar_t g_last_result[96] = L"";
static wchar_t g_result_text[96] = L""; /* 自绘的结果文字（含「= 错误」） */
static wchar_t g_result_echo[240] = L""; /* 算式回显：算式 = 结果（放得下才显示） */
static wchar_t g_hist[HIST_MAX][160];   /* 计算历史：最新在前 */
static wchar_t g_hist_star[HIST_STAR_MAX][160]; /* v6.3：收藏（⭐）的历史条目 */
static int g_hist_star_n = 0;
static int g_hist_cap = HIST_CAP_DEF;   /* v6.3：保留条数上限（HistCap） */
static int g_hist_n = 0;
static int g_hist_idx = -1;             /* ↑/↓ 翻历史时的位置，-1 = 当前输入 */
static wchar_t g_hist_draft[160] = L"";
static int g_prec = 10;                 /* 结果有效位：10 / 12 / 15 */
static int g_group = 0;                 /* 结果是否千分位分隔 */
static int g_fmt = 0;                   /* v5.30：结果显示格式 0=自动 1=分数 2=科学计数 */
static int g_dec = -1;                  /* v6.0：结果固定小数位 -1=自动 0..8 */
static double g_sum = 0.0;              /* v5.30：累计器 Σ 的值 */
static int g_sum_on = 0;                /* 1=Σ 里有数（即使和为 0 也算） */
static DWORD g_sum_tick = 0;            /* 点击 Σ/累加后的短暂提示起始 tick */
static wchar_t g_func_use[200] = L"";   /* v5.30：函数使用记录（最近使用在前，逗号分隔） */
static wchar_t g_exe_dir[MAX_PATH * 2];        /* exe 所在目录（带结尾反斜杠），init_paths 里只算一次 */
static wchar_t g_dict_path[MAX_PATH * 2 + 32]; /* <exe 目录>\unitconv.json */
static wchar_t g_page[MAX_PATH * 2];
static wchar_t g_page_url[MAX_PATH * 6];
static int g_hover = 0;             /* 0 无 / 2 复制 / 3 结果区 / 5 Σ / 4 可拖动区 */
static int g_tracking = 0;          /* TrackMouseEvent 已注册 */
static wchar_t *g_pend_b64 = NULL;  /* 待保存的 xlsx base64（由页面消息排队到消息循环里处理） */
static wchar_t g_pend_name[128] = L"";
static int g_pend_kind = 0;         /* 0 = xlsx，1 = csv */
static wchar_t g_recent[RECENT_MAX][MAX_PATH * 2];
static int g_recent_n = 0;
static int g_page_ready = 0;        /* 页面脚本已就绪（init 时 post get-recent） */
static wchar_t g_pend_open_path[MAX_PATH * 2] = L"";  /* 页面未就绪时暂存的「最近打开」路径 */
static int g_pend_help = 0;                         /* 页面未就绪时暂存的「打开帮助」 */
static wchar_t g_last_dir[MAX_PATH * 2] = L"";  /* 最近打开/保存对话框所在目录，下次默认回到这里 */
static int g_timer_div = 0;
static int g_sync_dirty = 0;   /* 底栏输入有未推给表格的内容 */
static int g_sync_timer_on = 0;
static HFONT g_font_ui = NULL;      /* 底栏统一字体（随 DPI/行数/字号重建） */
static int g_font_eff_px = 0;       /* g_font_ui 实际生效的字号（逻辑 px，受行高收敛后） */
static int g_drag_pending = 0;      /* 按住底栏（非输入框处），尚未移动 */
static int g_drag_active = 0;       /* 正在拖动底栏 */
static POINT g_drag_off;            /* 光标相对底栏左上角的偏移 */
static POINT g_drag_start;
static wchar_t g_mon_device[64] = L""; /* 目标屏幕设备名（空 = 主屏） */
static HMONITOR g_target_mon = NULL;
static int g_bar_side = 0;          /* 底栏落位侧：0=自动（首次选一次后写入） 1=左侧空区 2=通知区左侧 */
static int g_side_lock = 0;         /* 1=用户在设置里明确指定了左右侧（放不下也留在该侧）；0=自动 */
static int g_rows = 2;              /* 底栏显示行数：1=单行（输入+结果同行） 2=双行（上行输入、下行结果） */
static int g_font_px = 0;           /* 底栏字号（96dpi 逻辑 px）：0=自动（单行 15 / 双行 12） */
static int g_overlay_applied = 0;   /* 覆盖层是否已首次就位（首次立即应用，之后新位置需稳定 1 秒） */
static RECT g_ov_cand;              /* 待稳定确认的候选位置 */
static DWORD g_ov_cand_tick = 0;
static int g_ov_cand_valid = 0;
static HMODULE g_shcore = NULL;
static int g_pinned = 0;            /* 图钉：钉住后点其他窗口/切到别的屏幕不自动收起 */
static DWORD g_last_click_tick = 0; /* 底栏双击判定（覆盖输入框等全部区域） */
static POINT g_last_click_pt;
static HWND g_last_click_hwnd = NULL;

/* WebView2 */
typedef HRESULT (STDMETHODCALLTYPE *CreateEnvFn)(
    PCWSTR, PCWSTR, ICoreWebView2EnvironmentOptions *,
    ICoreWebView2CreateCoreWebView2EnvironmentCompletedHandler *);
static CreateEnvFn g_create_env = NULL;
static HMODULE g_loader = NULL;
static ICoreWebView2Environment *g_env = NULL;
static ICoreWebView2Controller *g_controller = NULL;
static ICoreWebView2Controller2 *g_ctrl2 = NULL; /* 用 DefaultBackgroundColor 避免深色主题下加载闪白 */
static ICoreWebView2 *g_webview = NULL;
static ICoreWebView2_19 *g_webview19 = NULL;
static int g_webview_busy = 0;

/* 前向声明 */
static void toggle_panel(void);
static void hide_panel(void);
static void show_menu(void);
static void show_help(void);
static void panel_place(void);
static void panel_resize_msg(const wchar_t *msg);
static void dict_editor_poll(void);
static void appbar_dock(HWND hwnd);
/* 底栏输入联想（候选窗 + 匹配），实现在 fill_round 之后 */
static void ac_update(void);
static void ac_hide(void);
static void ac_move(int dir);
static void ac_scroll(int rows);
static void ac_accept(void);
static int ac_visible(void);
static void funcuse_push(const wchar_t *ins);   /* v5.30：函数使用记录 */
static void bar_open(void);
static void bar_close(void);
static void bar_attach(void);
static void cfg_save_pin(int on);
static int taskbar_covered(HWND tb);
static HWND taskbar_for_monitor(HMONITOR mon);
static HWND bar_host_for_monitor(HMONITOR mon);
static HWND winrust_bar_for_monitor(HMONITOR mon);
static int winrust_is_host(HWND h);
void tray_add(void);

static int DP(int v) { return MulDiv(v, g_dpi, 96); }

/* 底栏当前形态（显示行数 / 字号 / 宽度）——布局、绘制、落位共用 */
static int bar_rows(void) { return g_rows == 1 ? 1 : 2; }
static int bar_font_px(void) {
    int px = g_font_px > 0 ? g_font_px : (bar_rows() == 2 ? UI_FONT_PX2 : UI_FONT_PX);
    if (px < FONT_PX_MIN) px = FONT_PX_MIN;
    if (px > FONT_PX_MAX) px = FONT_PX_MAX;
    return px;
}
static int bar_w_base(void) { return bar_rows() == 2 ? BAR_W2 : BAR_W; }
static int bar_min_w(void) { return bar_rows() == 2 ? MIN_BAR_W2 : MIN_BAR_W; }
static int bar_h_base(void) { return bar_rows() == 2 ? BAR_H2 : BAR_H; }

/* 双行要在一个任务栏条带里塞进输入行+结果行：字号超过可用高度时按行高收敛 */
static int bar_fit_font_px(int h) {
    int px = bar_font_px();
    if (bar_rows() != 2 || h <= 0) return px;
    int total = (h - 2 * DP(2)) - 4 - DP(1); /* 圆角框内可用高度（物理 px） */
    while (px > FONT_PX_MIN &&
           (DP(px + 8) + DP((px * 12 + 9) / 10) + DP(1)) > total)
        px--;
    return px;
}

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
        t.err = RGB(255, 138, 128);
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
        t.err = RGB(185, 28, 28);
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

/* 采样到的任务栏左右两端实际底色（0xFFFFFFFF = 未采到） */
static COLORREF g_tb_l = 0, g_tb_r = 0;
static int g_tb_valid = 0;

static COLORREF mix_color(COLORREF base, COLORREF other, int pct) {
    int r = GetRValue(base) + (GetRValue(other) - GetRValue(base)) * pct / 100;
    int g = GetGValue(base) + (GetGValue(other) - GetGValue(base)) * pct / 100;
    int b = GetBValue(base) + (GetBValue(other) - GetBValue(base)) * pct / 100;
    if (r < 0) r = 0; if (r > 255) r = 255;
    if (g < 0) g = 0; if (g > 255) g = 255;
    if (b < 0) b = 0; if (b > 255) b = 255;
    return RGB(r, g, b);
}

/* ---------- WinRust 主题 ----------
 * 读 %ProgramData%\WinRust 下的 style.txt / colors.txt，按 WinRust 自家调色表
 * （common/src/style/palette.rs 的 14 套）和派生规则（改过 bg/text 时 line/hover/active/dim 由二者混出）
 * 算出同色配色，底栏与条带完全同色、不再靠抓屏采样（bar-opacity 不跟，底栏始终实底）。
 * windows-looks.txt 启用两套内置样式/保存的主题时，按 Windows 明暗选同一套。 */
typedef struct { COLORREF bg, line, hover, active, accent, text, dim; } WrPal;

/* 与 WinRust PALS 同序：normal/terminal/dock/tiling/road/ruby/win98/win7/win7-dark/
   win11-light/win11-dark/oxid/sakura/lagoon；0xRRGGBB = {bg,line,hover,active,accent,text,dim} */
static const unsigned WR_PALS[14][7] = {
    { 0x161618, 0x2E2E32, 0x242428, 0x2C2C31, 0x0A84FF, 0xF5F5F7, 0x8E8E93 },
    { 0x080B09, 0x1E3023, 0x101C14, 0x16261B, 0x4ADE80, 0xCCE8D4, 0x62846C },
    { 0x111219, 0x282A38, 0x1D1F2A, 0x252836, 0x7C86FF, 0xF0F1F6, 0x8A8EA0 },
    { 0x101114, 0x26282E, 0x1B1D22, 0x23252B, 0xF5B652, 0xE0E2E7, 0x787D8A },
    { 0xF7F5F0, 0xE2DCCF, 0xEEE9DE, 0xE8E1D2, 0xB08634, 0x1C1A16, 0x7C7568 },
    { 0x1A070D, 0x481624, 0x2E0D18, 0x3C111F, 0xE83454, 0xFCEEF1, 0xB27E8B },
    { 0xC0C0C0, 0x808080, 0xD4D0C8, 0xA0A0A0, 0x000080, 0x000000, 0x404040 },
    { 0x263E5C, 0x5C7A9E, 0x3A5A80, 0x4E739E, 0x70C8FF, 0xFFFFFF, 0xB8C9DE },
    { 0x12141A, 0x2E333F, 0x21252F, 0x2D3341, 0x589CFF, 0xF3F5F9, 0x969EAE },
    { 0xF3F3F3, 0xE5E5E5, 0xEAEAEA, 0xD6D6D6, 0x0067C0, 0x1A1A1A, 0x616161 },
    { 0x202020, 0x3B3B3B, 0x2A2A2A, 0x333333, 0x60CDFF, 0xFFFFFF, 0x9D9D9D },
    { 0x1E1E20, 0x3E3E42, 0x323236, 0x404044, 0x0A84FF, 0xF2F2F7, 0x98989E },
    { 0xFDF0F5, 0xF3CDDC, 0xF9E2EC, 0xF4D4E2, 0xD63379, 0x3A1828, 0x8E5C70 },
    { 0x061E22, 0x184A50, 0x0C3036, 0x123E45, 0x2DD4BF, 0xE2FAF7, 0x80B0B2 },
};
static const char *const WR_STYLES[14] = {
    "normal", "terminal", "dock", "tiling", "road", "ruby", "win98", "win7",
    "win7-dark", "win11-light", "win11-dark", "oxid", "sakura", "lagoon"
};

static COLORREF wr_c(unsigned v) { return RGB((v >> 16) & 0xFF, (v >> 8) & 0xFF, v & 0xFF); }

static int wr_read_file(const wchar_t *path, char *buf, int cap) {
    DWORD n = 0;
    if (cap <= 4) return -1;
    HANDLE h = CreateFileW(path, GENERIC_READ, FILE_SHARE_READ | FILE_SHARE_WRITE | FILE_SHARE_DELETE,
                           NULL, OPEN_EXISTING, FILE_ATTRIBUTE_NORMAL, NULL);
    if (h == INVALID_HANDLE_VALUE) return -1;
    BOOL ok = ReadFile(h, buf, (DWORD)(cap - 1), &n, NULL);
    CloseHandle(h);
    if (!ok) return -1;
    if (n > (DWORD)(cap - 1)) n = (DWORD)(cap - 1);
    buf[n] = 0;
    if ((unsigned char)buf[0] == 0xEF && (unsigned char)buf[1] == 0xBB && (unsigned char)buf[2] == 0xBF)
        memmove(buf, buf + 3, (size_t)n - 2);
    return (int)strlen(buf);
}

static int wr_ci_eq(const char *a, const char *b) {
    while (*a == ' ' || *a == '\t' || *a == '\r' || *a == '\n') a++;
    while (*b) {
        char ca = *a, cb = *b;
        if (ca >= 'A' && ca <= 'Z') ca += 32;
        if (cb >= 'A' && cb <= 'Z') cb += 32;
        if (ca != cb) return 0;
        a++; b++;
    }
    while (*a == ' ' || *a == '\t' || *a == '\r' || *a == '\n') a++;
    return *a == 0;
}

static int wr_style_idx(const char *name) {
    int i;
    if (wr_ci_eq(name, "macos")) return 11;
    for (i = 0; i < 14; i++) if (wr_ci_eq(name, WR_STYLES[i])) return i;
    return 0;
}

static int wr_hexval(char c) {
    if (c >= '0' && c <= '9') return c - '0';
    if (c >= 'a' && c <= 'f') return c - 'a' + 10;
    if (c >= 'A' && c <= 'F') return c - 'A' + 10;
    return -1;
}

/* 解析 colors.txt / themes.txt 里的 `bg=RRGGBB;text=RRGGBB;...`；未出现的项 = 0xFFFFFFFF */
static void wr_parse_colors(const char *text, unsigned over[8]) {
    static const char *const names[8] = { "bg", "line", "hover", "active", "accent", "text", "dim", "icon" };
    int i;
    for (i = 0; i < 8; i++) over[i] = 0xFFFFFFFFu;
    while (text && *text) {
        const char *eol = text;
        const char *eq = text;
        while (*eol && *eol != '\n' && *eol != ';') eol++;
        while (eq < eol && *eq != '=') eq++;
        if (eq < eol) {
            const char *k = text, *ke = eq, *v = eq + 1, *ve = eol;
            while (k < ke && (*k == ' ' || *k == '\t' || *k == '\r')) k++;
            while (ke > k && (ke[-1] == ' ' || ke[-1] == '\t' || ke[-1] == '\r')) ke--;
            while (v < ve && (*v == ' ' || *v == '\t' || *v == '\r')) v++;
            while (ve > v && (ve[-1] == ' ' || ve[-1] == '\t' || ve[-1] == '\r')) ve--;
            int ki = -1;
            for (i = 0; i < 8; i++) {
                size_t nl = strlen(names[i]);
                if ((size_t)(ke - k) == nl && !strncmp(k, names[i], nl)) { ki = i; break; }
            }
            if (ki >= 0) {
                unsigned v32 = 0;
                int nd = 0, ok = 1;
                for (; v < ve; v++) {
                    int d = wr_hexval(*v);
                    if (d < 0 || nd >= 6) { ok = 0; break; }
                    v32 = (v32 << 4) | (unsigned)d;
                    nd++;
                }
                if (ok && nd >= 1) over[ki] = v32;
            }
        }
        text = *eol ? eol + 1 : eol;
    }
}

static COLORREF wr_mix(COLORREF a, COLORREF b, double t) {
    double r = GetRValue(a) + (GetRValue(b) - GetRValue(a)) * t;
    double g = GetGValue(a) + (GetGValue(b) - GetGValue(a)) * t;
    double bl = GetBValue(a) + (GetBValue(b) - GetBValue(a)) * t;
    int ir = (int)(r + 0.5), ig = (int)(g + 0.5), ib = (int)(bl + 0.5);
    if (ir < 0) ir = 0; if (ir > 255) ir = 255;
    if (ig < 0) ig = 0; if (ig > 255) ig = 255;
    if (ib < 0) ib = 0; if (ib > 255) ib = 255;
    return RGB(ir, ig, ib);
}

static void wr_build_pal(const unsigned pal[7], const unsigned over[8], WrPal *out) {
    WrPal base;
    base.bg = wr_c(pal[0]);
    base.line = wr_c(pal[1]);
    base.hover = wr_c(pal[2]);
    base.active = wr_c(pal[3]);
    base.accent = wr_c(pal[4]);
    base.text = wr_c(pal[5]);
    base.dim = wr_c(pal[6]);
    COLORREF bg = over[0] != 0xFFFFFFFFu ? wr_c(over[0]) : base.bg;
    COLORREF text = over[5] != 0xFFFFFFFFu ? wr_c(over[5]) : base.text;
    int derive = over[0] != 0xFFFFFFFFu || over[5] != 0xFFFFFFFFu;
    out->bg = bg;
    out->text = text;
    out->line = over[1] != 0xFFFFFFFFu ? wr_c(over[1]) : (derive ? wr_mix(bg, text, 0.12) : base.line);
    out->hover = over[2] != 0xFFFFFFFFu ? wr_c(over[2]) : (derive ? wr_mix(bg, text, 0.07) : base.hover);
    out->active = over[3] != 0xFFFFFFFFu ? wr_c(over[3]) : (derive ? wr_mix(bg, text, 0.12) : base.active);
    out->accent = over[4] != 0xFFFFFFFFu ? wr_c(over[4]) : base.accent;
    out->dim = over[6] != 0xFFFFFFFFu ? wr_c(over[6]) : (derive ? wr_mix(bg, text, 0.55) : base.dim);
}

/* themes.txt：`name<TAB>style<TAB>opacity<TAB>colors`，按名字找保存的主题（windows-looks 引用时用） */
static int wr_find_theme(const char *text, const char *name, int *style_idx, unsigned over[8]) {
    size_t nl = strlen(name);
    while (text && *text) {
        const char *eol = text;
        const char *f1 = text, *f1e = text;
        while (*eol && *eol != '\n') eol++;
        while (f1e < eol && *f1e != '\t') f1e++;
        const char *f2 = f1e < eol ? f1e + 1 : eol, *f2e = f2;
        while (f2e < eol && *f2e != '\t') f2e++;
        const char *f3 = f2e < eol ? f2e + 1 : eol, *f3e = f3;
        while (f3e < eol && *f3e != '\t') f3e++;
        const char *f4 = f3e < eol ? f3e + 1 : eol;
        const char *ne = f1e;
        while (ne > f1 && ne[-1] == '\r') ne--;
        if ((size_t)(ne - f1) == nl && !strncmp(f1, name, nl)) {
            char st[64];
            int sl = (int)(f2e - f2);
            if (sl > 63) sl = 63;
            if (sl < 0) sl = 0;
            memcpy(st, f2, (size_t)sl);
            st[sl] = 0;
            wr_parse_colors(f4, over);
            *style_idx = wr_style_idx(st);
            return 1;
        }
        text = *eol ? eol + 1 : eol;
    }
    return 0;
}

/* ---------- WinRust 布局/外观设置（与上游 common/src/style/*.rs 同口径） ----------
 * 上游把设置写在 %ProgramData%\WinRust\ 的小文本文件里（每秒重读）：
 *   style.txt / side.txt / floating.txt / autohide.txt / align-left.txt / start-left.txt /
 *   corners.txt / bar-size.txt / topbar-no-gear.txt / glass.txt（appearance=）；
 * 天气配色 atmosphere.txt 在 %APPDATA%\WinRust\（仅 normal 样式、preset 1..4 有效）。
 * 这里跟着每秒重读一次，底栏的落位区域、圆角、上下内边距、配色都按它来。 */
typedef struct {
    DWORD tick;
    int ok;
    int style;          /* 0..13，同 WR_STYLES */
    int side;           /* 0 下 1 左 2 右 3 上 */
    int floating, autohide, align_left, start_left;
    int corners;        /* 0 样式自带 1 round 2 square */
    int bar_size;       /* 0 小 1 标准 2 大 3 极小 */
    int gear;           /* 1 = 齿轮在条带上（win7 无齿轮 / topbar-no-gear.txt=1 时不在） */
    int square;         /* 1 = 直角（win98 恒直角；corners.txt 可强改） */
    int inset_dp;       /* 按钮上下内边距：win7 5dp，其余 4dp */
    int radius_dp;      /* 圆角半径：win7 7dp，其余 8dp */
    int mac_light;      /* 1 = macOS(oxid) 浅色玻璃 */
    int atmos;          /* 0 无，1..4 天气配色预设 */
    int float_dock;     /* topbar-float-dock.txt=1：条带浮在全屏窗口上（胶囊） */
    wchar_t dir[MAX_PATH];
} WrCfg;
static WrCfg g_wr;
static unsigned g_wr_cfg_gen;

static void wr_cfg_trim(const char *src, char *dst, int cap) {
    int n;
    while (*src == ' ' || *src == '\t' || *src == '\r' || *src == '\n') src++;
    n = (int)strlen(src);
    while (n > 0 && (src[n - 1] == ' ' || src[n - 1] == '\t' || src[n - 1] == '\r' || src[n - 1] == '\n')) n--;
    if (n > cap - 1) n = cap - 1;
    if (n < 0) n = 0;
    memcpy(dst, src, (size_t)n);
    dst[n] = 0;
}
static int wr_cfg_get(const wchar_t *name, char *out, int cap) { /* 1 = 读到了（已去首尾空白） */
    wchar_t p[MAX_PATH];
    char buf[4096];
    swprintf(p, MAX_PATH, L"%ls%ls", g_wr.dir, name);
    if (wr_read_file(p, buf, sizeof(buf)) < 0) return 0;
    wr_cfg_trim(buf, out, cap);
    return 1;
}
static int wr_cfg_flag(const wchar_t *name, int def) {
    char b[64];
    if (!wr_cfg_get(name, b, sizeof(b))) return def;
    return !strcmp(b, "1");
}
static int wr_cfg_num(const wchar_t *name, int def) {
    char b[64];
    if (!wr_cfg_get(name, b, sizeof(b))) return def;
    if (b[0] < '0' || b[0] > '9') return def;
    return atoi(b);
}
static int wr_cfg_kv_int(const wchar_t *name, const char *key, int def) { /* glass.txt 的 appearance= */
    char b[4096];
    size_t kl = strlen(key);
    const char *s;
    if (!wr_cfg_get(name, b, sizeof(b))) return def;
    s = b;
    while (*s) {
        const char *e = s;
        while (*e && *e != '\n') e++;
        if ((size_t)(e - s) > kl && !strncmp(s, key, kl) && s[kl] == '=') return atoi(s + kl + 1);
        s = *e ? e + 1 : e;
    }
    return def;
}
static int wr_cfg_atmos(void) {
    wchar_t ad[MAX_PATH], p[MAX_PATH];
    char b[2048];
    int preset = 0, transp = 0, grain = 25;
    const char *s;
    DWORD n = GetEnvironmentVariableW(L"APPDATA", ad, MAX_PATH);
    if (n == 0 || n >= MAX_PATH - 16) return 0;
    if (ad[0] && ad[wcslen(ad) - 1] != L'\\') wcscat(ad, L"\\");
    swprintf(p, MAX_PATH, L"%lsWinRust\\atmosphere.txt", ad);
    if (wr_read_file(p, b, sizeof(b)) < 0) return 0;
    s = b;
    while (*s) {
        const char *e = s;
        while (*e && *e != '\n') e++;
        if (!strncmp(s, "theme=", 6)) preset = atoi(s + 6);
        else if (!strncmp(s, "transparency=", 13)) transp = atoi(s + 13);
        else if (!strncmp(s, "grain=", 6)) grain = atoi(s + 6);
        s = *e ? e + 1 : e;
    }
    if (preset < 1 || preset > 4 || transp < 0 || transp > 35 || grain < 0 || grain > 500) return 0;
    return preset;
}

static void wr_cfg_load(int force) {
    DWORD now = GetTickCount(), tk;
    WrCfg n;
    char b[128];
    int idx, win7, ch;

    if (!force && g_wr.ok && (DWORD)(now - g_wr.tick) < 1000) return;
    memset(&n, 0, sizeof(n));
    n.ok = 1;
    {
        DWORD dn = GetEnvironmentVariableW(L"ProgramData", n.dir, MAX_PATH);
        if (!dn || dn >= MAX_PATH - 16) { wcsncpy(n.dir, L"C:\\ProgramData", MAX_PATH - 1); n.dir[MAX_PATH - 1] = 0; }
        if (n.dir[0] && n.dir[wcslen(n.dir) - 1] != L'\\') wcscat(n.dir, L"\\");
        wcscat(n.dir, L"WinRust\\");
    }
    memcpy(g_wr.dir, n.dir, sizeof(n.dir));   /* wr_cfg_get() 用 g_wr.dir 拼路径，先放进去（首次加载时它还是空的） */
    idx = 0;
    if (wr_cfg_get(L"style.txt", b, sizeof(b))) idx = wr_style_idx(b);
    {
        wchar_t envs[64];
        DWORD en = GetEnvironmentVariableW(L"WINRUST_STYLE", envs, 64);
        if (en > 0 && en < 64) {
            char sn[64];
            WideCharToMultiByte(CP_UTF8, 0, envs, -1, sn, sizeof(sn), NULL, NULL);
            idx = wr_style_idx(sn);
        }
    }
    n.style = idx;
    n.side = 0;
    if (wr_cfg_get(L"side.txt", b, sizeof(b))) {
        if (!_stricmp(b, "left")) n.side = 1;
        else if (!_stricmp(b, "right")) n.side = 2;
        else if (!_stricmp(b, "top")) n.side = 3;
    }
    win7 = idx == 7 || idx == 8;
    n.floating = wr_cfg_flag(L"floating.txt", 0);
    n.float_dock = wr_cfg_flag(L"topbar-float-dock.txt", 0);
    n.autohide = wr_cfg_num(L"autohide.txt", 0);
    if (n.autohide < 0) n.autohide = 0;
    if (n.autohide > 2) n.autohide = 2;
    n.align_left = wr_cfg_flag(L"align-left.txt", win7 ? 1 : 0);
    n.start_left = wr_cfg_flag(L"start-left.txt", win7 ? 1 : 0);
    n.corners = 0;
    if (wr_cfg_get(L"corners.txt", b, sizeof(b))) {
        if (!_stricmp(b, "round")) n.corners = 1;
        else if (!_stricmp(b, "square")) n.corners = 2;
    }
    n.bar_size = wr_cfg_num(L"bar-size.txt", 1);
    if (n.bar_size < 0 || n.bar_size > 3) n.bar_size = 1;
    n.square = idx == 6 ? 1 : (n.corners == 2 ? 1 : (n.corners == 1 ? 0 : (idx == 1 ? 1 : 0)));
    n.gear = !win7 && !wr_cfg_flag(L"topbar-no-gear.txt", 0);
    n.inset_dp = win7 ? 5 : 4;
    n.radius_dp = win7 ? 7 : 8;
    n.mac_light = 0;
    if (idx == 11) {
        int app = wr_cfg_kv_int(L"glass.txt", "appearance", 2);
        if (app == 0) n.mac_light = 1;
        else if (app == 1) n.mac_light = 0;
        else {
            DWORD lv = 1;
            reg_read_dword(L"Software\\Microsoft\\Windows\\CurrentVersion\\Themes\\Personalize", L"AppsUseLightTheme", &lv);
            n.mac_light = lv ? 1 : 0;
        }
    }
    n.atmos = idx == 0 ? wr_cfg_atmos() : 0;

    tk = g_wr.tick; (void)tk;
    g_wr.tick = 0;
    ch = !g_wr.ok || memcmp(&g_wr, &n, sizeof(WrCfg)) != 0;
    n.tick = now;
    g_wr = n;
    if (ch) {
        g_wr_cfg_gen++;
        wr_diag(L"[cfg] style=%d(%hs) side=%d floating=%d float_dock=%d autohide=%d align_left=%d start_left=%d corners=%d square=%d bar_size=%d gear=%d inset=%d radius=%d mac_light=%d atmos=%d",
                idx, WR_STYLES[idx], n.side, n.floating, n.float_dock, n.autohide, n.align_left, n.start_left, n.corners, n.square,
                n.bar_size, n.gear, n.inset_dp, n.radius_dp, n.mac_light, n.atmos);
    }
}

/* macOS(oxid) 浅色玻璃调色（上游 palette.rs MAC_LIGHT）与天气配色 4 套（atmos/mod.rs THEMES），
   顺序同 WR_PALS：bg,line,hover,active,accent,text,dim */
static const unsigned WR_PAL_MACLIGHT[7] = { 0xECEEF2, 0xCCCED4, 0xE0E2E7, 0xD4D7DD, 0x007AFF, 0x1C1C1E, 0x62646C };
static const unsigned WR_PAL_ATMOS[4][7] = {
    { 0x2B2B2B, 0x465048, 0x384139, 0x405344, 0x53B559, 0xB8FFCA, 0x90BB9B },
    { 0x1A222C, 0x394857, 0x293D4F, 0x34536B, 0x66B7EE, 0xC1E8FF, 0x92B4C9 },
    { 0x2B2521, 0x524535, 0x463929, 0x5D452B, 0xE9A94C, 0xFFE0A6, 0xCAB08B },
    { 0x25222F, 0x494257, 0x3D344D, 0x504366, 0xB192EE, 0xE6D7FF, 0xB7A9CE },
};
static int g_wr_pal_src; /* 0 内置调色 / 1 windows-looks / 2 天气配色 / 3 mac 浅色玻璃 */

/* 读 WinRust 的当前样式与配色；文件不存在时按 WinRust 默认（normal 调色）来 */
static void wr_load_pal(WrPal *out, int *light_out) {
    wchar_t dir[MAX_PATH], path[MAX_PATH];
    static char cbuf[16384], tbuf[16384], lbuf[2048];
    static unsigned over[8];
    int i, idx, wl_active = 0;
    const unsigned *base = NULL;

    wr_cfg_load(0);
    wcscpy(dir, g_wr.dir);
    idx = g_wr.style;
    g_wr_pal_src = 0;

    for (i = 0; i < 8; i++) over[i] = 0xFFFFFFFFu;

    wcscpy(path, dir); wcscat(path, L"windows-looks.txt");
    if (wr_read_file(path, lbuf, sizeof(lbuf)) >= 0) {
        char ln[128] = "", dn[128] = "";
        const char *s = lbuf;
        while (*s) {
            const char *e = s;
            const char *v = NULL;
            int vlen;
            while (*e && *e != '\n') e++;
            if (!strncmp(s, "light=", 6)) v = s + 6;
            else if (!strncmp(s, "dark=", 5)) v = s + 5;
            if (v) {
                const char *ve = e;
                /* 与 WinRust 同口径：值原样取 '=' 之后（内置样式名以 \t 开头，不能吞空白），只去行尾 \r */
                while (ve > v && ve[-1] == '\r') ve--;
                vlen = (int)(ve - v);
                if (vlen > 127) vlen = 127;
                if (s[0] == 'l') { memcpy(ln, v, (size_t)vlen); ln[vlen] = 0; }
                else { memcpy(dn, v, (size_t)vlen); dn[vlen] = 0; }
            }
            s = *e ? e + 1 : e;
        }
        /* 与 WinRust 同规则：两套都得解析得出才生效；WINRUST_STYLE 预览时不跟随 */
        wchar_t envs[8];
        DWORD en = GetEnvironmentVariableW(L"WINRUST_STYLE", envs, 8);
        if (ln[0] && dn[0] && en == 0) {
            int idxs[2] = { -1, -1 };
            unsigned overs[2][8];
            int which, ok2 = 1;
            for (which = 0; which < 2; which++) {
                const char *name = which ? dn : ln;
                int j;
                for (j = 0; j < 8; j++) overs[which][j] = 0xFFFFFFFFu;
                if (name[0] == '\t') {
                    int si = wr_style_idx(name + 1);
                    if (si == 0 && !wr_ci_eq(name + 1, "normal")) ok2 = 0;
                    idxs[which] = si;
                } else {
                    wcscpy(path, dir); wcscat(path, L"themes.txt");
                    if (wr_read_file(path, tbuf, sizeof(tbuf)) >= 0 && wr_find_theme(tbuf, name, &idxs[which], overs[which])) {
                        /* ok */
                    } else ok2 = 0;
                }
            }
            if (ok2) {
                DWORD lv = 1;
                int pick;
                reg_read_dword(L"Software\\Microsoft\\Windows\\CurrentVersion\\Themes\\Personalize", L"AppsUseLightTheme", &lv);
                pick = lv ? 0 : 1;
                idx = idxs[pick];
                memcpy(over, overs[pick], sizeof(over));
                wl_active = 1;
                g_wr_pal_src = 1;
            }
        }
    }
    if (!wl_active) {
        for (i = 0; i < 8; i++) over[i] = 0xFFFFFFFFu;
        wcscpy(path, dir); wcscat(path, L"colors.txt");
        if (wr_read_file(path, cbuf, sizeof(cbuf)) >= 0) wr_parse_colors(cbuf, over);
    }
    base = WR_PALS[idx];
    if (idx == 11 && g_wr.mac_light) { base = WR_PAL_MACLIGHT; g_wr_pal_src = 3; }
    if (g_wr.atmos && idx == 0) {
        /* 天气配色只认 normal 样式，且压过 colors.txt（上游 custom_colors 同理返回 None） */
        base = WR_PAL_ATMOS[g_wr.atmos - 1];
        for (i = 0; i < 8; i++) over[i] = 0xFFFFFFFFu;
        g_wr_pal_src = 2;
    }
    wr_build_pal(base, over, out);
    *light_out = color_lum(out->bg) >= 128 ? 1 : 0;
}

/* WinRust 条带在管时，底栏配色直接采用它的调色（不抓屏）；返回 0 = 交给抓屏采样 */
static int winrust_theme_apply(void) {
    WrPal p;
    int light = 0;
    HWND wr = g_target_mon ? winrust_bar_for_monitor(g_target_mon) : NULL;
    if (!wr && !(g_taskbar && winrust_is_host(g_taskbar))) return 0;
    wr_load_pal(&p, &light);
    {
        static unsigned long long last_sig = 0;
        unsigned long long sig = (unsigned long long)g_wr_pal_src |
                                 ((unsigned long long)g_wr.style << 3) | ((unsigned long long)g_wr.atmos << 8) |
                                 ((unsigned long long)(p.bg & 0xFFFFFF) << 12) |
                                 ((unsigned long long)(p.accent & 0xFFFFFF) << 38);
        if (sig != last_sig) {
            last_sig = sig;
            wr_diag(L"[theme] src=%d style=%d(%hs) wl=%d atmos=%d mac_light=%d bg=%02lX%02lX%02lX accent=%02lX%02lX%02lX light=%d",
                    g_wr_pal_src, g_wr.style, WR_STYLES[g_wr.style], g_wr_pal_src == 1, g_wr.atmos, g_wr.mac_light,
                    (unsigned long)GetRValue(p.bg), (unsigned long)GetGValue(p.bg), (unsigned long)GetBValue(p.bg),
                    (unsigned long)GetRValue(p.accent), (unsigned long)GetGValue(p.accent), (unsigned long)GetBValue(p.accent),
                    light);
        }
    }
    g_theme.bar = p.bg;
    g_theme.dark = !light;
    g_theme.accent = p.accent;
    g_theme.text = p.text;
    g_theme.muted = p.dim;
    g_theme.border = p.line;
    g_theme.hover = p.hover;
    g_theme.edit_bg = light ? RGB(255, 255, 255) : mix_color(p.bg, p.text, 6);
    g_theme.edit_border = p.line;
    g_theme.ok = light ? RGB(16, 124, 16) : RGB(48, 209, 88);
    g_theme.err = light ? RGB(185, 28, 28) : RGB(255, 69, 58);
    g_theme.panel_bg = light ? RGB(255, 255, 255) : mix_color(p.bg, p.text, 6);
    g_theme.panel_border = p.line;
    g_tb_l = p.bg;
    g_tb_r = p.bg;
    g_tb_valid = 1;
    return 1;
}

/* 由任务栏实际底色派生整条底栏的配色：深浅/文字/描边/悬停都跟着走，不再写死白底或黑底 */
static void bar_colors_from_taskbar(COLORREF l, COLORREF r) {
    COLORREF bg = RGB((GetRValue(l) + GetRValue(r)) / 2,
                      (GetGValue(l) + GetGValue(r)) / 2,
                      (GetBValue(l) + GetBValue(r)) / 2);
    int lum = color_lum(bg);
    COLORREF white = RGB(255, 255, 255);
    g_theme.bar = bg;
    g_theme.dark = lum < 128;
    g_theme.text = g_theme.dark ? RGB(244, 244, 244) : RGB(20, 20, 20);
    g_theme.muted = mix_color(g_theme.text, bg, 55);
    g_theme.hover = mix_color(bg, g_theme.text, 12);
    g_theme.edit_bg = g_theme.dark ? mix_color(bg, white, 7) : mix_color(bg, white, 70);
    g_theme.edit_border = mix_color(g_theme.edit_bg, g_theme.text, 16);
    g_theme.border = g_theme.edit_border;
    g_theme.ok = g_theme.dark ? RGB(108, 203, 95) : RGB(16, 124, 16);
    g_theme.err = g_theme.dark ? RGB(255, 138, 128) : RGB(185, 28, 28);
    g_theme.panel_bg = g_theme.dark ? RGB(32, 32, 32) : RGB(243, 243, 243);
    g_theme.panel_border = g_theme.dark ? RGB(72, 72, 72) : RGB(200, 200, 200);
}

/* 抓屏取任务栏底色：在底栏左右两侧各取若干列、靠任务栏上下边缘的像素（避开中间图标），
 * 按颜色分桶取占票最多的色块求平均——这样偶发的图标/文字/气泡等杂色像素不会污染结果。
 * 取不到（全屏/隐藏/拖动中/全是杂色）返回 0，配色退回系统主题默认值。 */
static int tb_side_color(HDC sdc, const RECT *tr, const int *ys, int startx, int dir,
                         int lo, int hi, COLORREF *out, int *out_votes) {
    static int cnt[4096];
    static long sr[4096], sg[4096], sb[4096];
    static const int offs[5] = { 3, 6, 10, 15, 22 };
    int i, j, q, best = -1, bestv = 0;
    memset(cnt, 0, sizeof(cnt));
    memset(sr, 0, sizeof(sr)); memset(sg, 0, sizeof(sg)); memset(sb, 0, sizeof(sb));
    for (i = 0; i < 5; i++) {
        int x = startx + dir * offs[i];
        if (x < lo || x > hi) continue;
        for (j = 0; j < 2; j++) {
            int y = ys[j];
            if (y <= tr->top + 1 || y >= tr->bottom - 1) continue;
            COLORREF c = GetPixel(sdc, x, y);
            if (c == CLR_INVALID) continue;
            q = ((GetRValue(c) >> 4) << 8) | ((GetGValue(c) >> 4) << 4) | (GetBValue(c) >> 4);
            cnt[q]++;
            sr[q] += GetRValue(c); sg[q] += GetGValue(c); sb[q] += GetBValue(c);
        }
    }
    for (q = 0; q < 4096; q++) if (cnt[q] > bestv) { bestv = cnt[q]; best = q; }
    if (best < 0 || bestv < 3) return 0;
    *out = RGB(sr[best] / bestv, sg[best] / bestv, sb[best] / bestv);
    if (out_votes) *out_votes = bestv;
    return 1;
}

/* 抓屏取任务栏底色（左右两侧各一个代表色）；返回 0 表示没采到 */
static int taskbar_sample_colors(COLORREF *out_l, COLORREF *out_r) {
    if (!g_bar || g_drag_active || !(g_overlay || g_embedded)) return 0;
    if (!IsWindowVisible(g_bar)) return 0;
    HWND tb = g_taskbar ? g_taskbar : bar_host_for_monitor(g_target_mon);
    if (!tb || !IsWindowVisible(tb)) return 0;
    RECT tr, br;
    if (!GetWindowRect(tb, &tr) || !GetWindowRect(g_bar, &br)) return 0;
    if (br.right <= br.left || tr.bottom - tr.top < 16) return 0;
    HDC sdc = GetDC(NULL);
    if (!sdc) return 0;
    int ys[2] = { tr.top + 4, tr.bottom - 4 };
    COLORREF l = 0, r = 0;
    int vl = 0, vr = 0;
    int ok_l = tb_side_color(sdc, &tr, ys, br.left, -1, tr.left + 2, br.left - 1, &l, &vl);
    int ok_r = tb_side_color(sdc, &tr, ys, br.right, +1, br.right, tr.right - 3, &r, &vr);
    ReleaseDC(NULL, sdc);
    if (!ok_l && !ok_r) return 0;
    if (ok_l && ok_r) {
        int d = abs((int)GetRValue(l) - (int)GetRValue(r)) + abs((int)GetGValue(l) - (int)GetGValue(r)) +
                abs((int)GetBValue(l) - (int)GetBValue(r));
        if (d > 24) { /* 左右差得多：多半一侧被图标/文字污染，信票数多的一侧 */
            if (vl >= vr) r = l; else l = r;
        }
    } else if (ok_l) r = l; else l = r;
    *out_l = l;
    *out_r = r;
    return 1;
}

/* 让 WebView2 的默认背景色跟主题一致（不然深色主题下页面加载/切换时会闪白） */
static void webview_bg_update(void) {
    if (!g_ctrl2) return;
    COREWEBVIEW2_COLOR c;
    c.A = 255;
    c.R = GetRValue(g_theme.panel_bg);
    c.G = GetGValue(g_theme.panel_bg);
    c.B = GetBValue(g_theme.panel_bg);
    g_ctrl2->lpVtbl->put_DefaultBackgroundColor(g_ctrl2, c);
}

static int theme_refresh(void) {
    Theme old = g_theme;
    theme_load();
    COLORREF l, r;
    if (winrust_theme_apply()) {
        /* WinRust 条带在管：配色直接读它自己的调色文件（不抓屏，不跟 bar-opacity） */
    } else if (taskbar_sample_colors(&l, &r)) {
        g_tb_l = l;
        g_tb_r = r;
        g_tb_valid = 1;
        bar_colors_from_taskbar(l, r);
    } else if (g_tb_valid) {
        /* 这次没采到（拖动中/任务栏隐藏/全屏覆盖）：只要上次采到的底色与当前系统深浅属于同一类，
           就继续沿用，避免条的颜色在「采样色 ↔ 默认色」之间来回跳 */
        COLORREF bg = RGB((GetRValue(g_tb_l) + GetRValue(g_tb_r)) / 2,
                          (GetGValue(g_tb_l) + GetGValue(g_tb_r)) / 2,
                          (GetBValue(g_tb_l) + GetBValue(g_tb_r)) / 2);
        if ((color_lum(bg) < 128) == g_theme.dark) bar_colors_from_taskbar(g_tb_l, g_tb_r);
    }
    if (memcmp(&old, &g_theme, sizeof(Theme)) == 0) return 0;
    brushes_update();
    if (g_bar) {
        InvalidateRect(g_bar, NULL, TRUE);
        if (g_edit) InvalidateRect(g_edit, NULL, TRUE);
    }
    if (g_panel) InvalidateRect(g_panel, NULL, TRUE);
    webview_bg_update();
    theme_push_page();
    return 1;
}

/* 每 3 秒一次的兜底轮询：重新读深浅色/强调色并采样任务栏底色（现在采样是分桶取众数，很轻）；
   平时颜色变了有系统广播，这里兜住漏广播的情况（例如换壁纸后任务栏底色变了）。 */
static void theme_poll(void) {
    theme_refresh();
}


/* ==================== 算式解析 ==================== */
/* ==== EXPR PARSER (START) ==== */
/* v6.0 量纲：dl=长度、dm=质量、dt=时间；全 0 = 无量纲。
   v=数值（有量纲时以 SI 基准单位存，如 N / Pa / J / m），unit=显示首选单位（词典下标，-1 无） */
typedef struct { double v; signed char dl, dm, dt; short unit; signed char radix; double pref; } Q;

typedef struct {
    const wchar_t *s;
    int ok;
    int pct;            /* 刚解析出的因子是「百分数」（值已除以 100），用于 a±b% 语义 */
    int errset;
    const wchar_t *errpos;  /* 首个错误在归一化输入里的位置（指向出错 token） */
    wchar_t err[64];    /* 首个出错原因 */
} ExprParser;

static void xerr(ExprParser *p, const wchar_t *msg) {
    p->ok = 0;
    if (!p->errset) {
        p->errset = 1;
        if (!p->errpos) p->errpos = p->s;
        wcsncpy(p->err, msg, 63);
        p->err[63] = 0;
    }
}

static void xskip(ExprParser *p) { while (*p->s == L' ' || *p->s == L'\t') p->s++; }

static Q xexpr(ExprParser *p);
static int xbit_int(ExprParser *p, const wchar_t *what, Q a, long long *o);
static int uc_hint_unit(const wchar_t *nm);   /* 单位换算区提供：这个名字是不是词典里的单位 */
/* v6.0：单位词典区提供的量纲/换算访问器（单位词典在文件后部定义，这里先声明） */
static int uc_q_find_at(const wchar_t *s, int *ulen);
/* ==== v6.0 常数库（constants.txt，可在「工具 → 常数」里改，保存即生效） ====
   文件格式：每行  name=数值,dl,dm,dt   （逗号分隔；数值以 SI 基准单位计）
   例：g0=9.80665,1,0,-2        长度^1 质量^0 时间^-2 → m/s² */
static Q q_mk(double v, int dl, int dm, int dt, int unit);
static void q_display(const Q *q, wchar_t *plain, int pcap, wchar_t *grp, int gcap, wchar_t *uname, int ucap);
#define CST_MAX 40
typedef struct { wchar_t name[24]; Q q; } Cst;
static Cst g_cst[CST_MAX];
static int g_cst_n = 0, g_cst_loaded = 0;
static const wchar_t *g_cst_def[] = {
    L"g0=9.80665,1,0,-2",        /* 标准重力加速度 m/s² */
    L"rho_steel=7850,-3,1,0",    /* 钢材密度 kg/m³ */
    L"e_steel=2.06e11,-1,1,-2",  /* 钢材弹性模量 Pa */
    L"gan_steel=7.9e10,-1,1,-2", /* 钢材剪切模量 Pa */
    L"e_conc=3.0e10,-1,1,-2",    /* 混凝土弹性模量 Pa */
    L"rho_conc=2500,-3,1,0",     /* 混凝土密度 kg/m³ */
    L"rho_water=1000,-3,1,0",    /* 水密度 kg/m³ */
    L"rho_sea=1025,-3,1,0",      /* 海水密度 kg/m³ */
    L"patm=101325,-1,1,-2",      /* 标准大气压 Pa */
    L"c0=299792458,1,0,-1",      /* 光速 m/s */
    L"rg=8.3144626,2,1,-2",      /* 气体常数 J/(mol·K)，mol 不计入量纲 */
    L"na=6.02214076e23,0,0,0",   /* 阿伏伽德罗常数 */
    L"kb=1.380649e-23,0,0,0",    /* 玻尔兹曼常数 */
    L"hpl=6.62607015e-34,0,0,0", /* 普朗克常数 */
    NULL
};
static void cst_parse_line(const wchar_t *line) {
    if (!line || !line[0] || line[0] == L'#') return;
    const wchar_t *eq = wcschr(line, L'=');
    if (!eq || eq == line) return;
    wchar_t nm[24];
    size_t nl = (size_t)(eq - line);
    if (nl >= 24) return;
    wcsncpy(nm, line, nl); nm[nl] = 0;
    while (nl && (nm[nl - 1] == L' ' || nm[nl - 1] == L'\t')) nm[--nl] = 0;
    for (size_t k2 = 0; k2 < nl; k2++) nm[k2] = (wchar_t)towlower((wint_t)nm[k2]);   /* 常数名不区分大小写 */
    if (!nm[0] || g_cst_n >= CST_MAX) return;
    wchar_t *e2 = NULL;
    double v = wcstod(eq + 1, &e2);
    if (e2 == eq + 1) return;
    const wchar_t *end = e2;
    int d[3] = { 0, 0, 0 };
    for (int k = 0; k < 3; k++) {
        const wchar_t *c = wcschr(end, L',');
        if (!c) break;
        d[k] = (int)wcstol(c + 1, &e2, 10);
        if (e2 == c + 1) break;
        end = e2;
    }
    /* 同名覆盖 */
    for (int i = 0; i < g_cst_n; i++) {
        if (!wcscmp(g_cst[i].name, nm)) { g_cst[i].q = q_mk(v, d[0], d[1], d[2], -1); return; }
    }
    wcscpy(g_cst[g_cst_n].name, nm);
    g_cst[g_cst_n].q = q_mk(v, d[0], d[1], d[2], -1);
    g_cst_n++;
}
static void cst_load(void) {
    if (g_cst_loaded) return;
    g_cst_loaded = 1;
    g_cst_n = 0;
    for (int i = 0; g_cst_def[i]; i++) cst_parse_line(g_cst_def[i]);
    if (!g_dict_path[0]) return;
    wchar_t p[MAX_PATH * 2 + 64];
    wcsncpy(p, g_dict_path, MAX_PATH * 2 + 30);
    p[MAX_PATH * 2 + 30] = 0;
    wchar_t *sl = wcsrchr(p, L'\\');
    if (sl) sl[1] = 0; else p[0] = 0;
    if (!p[0]) return;
    wcscat(p, L"constants.txt");
    FILE *f = _wfopen(p, L"rb");
    if (!f) return;
    char buf[8192];
    size_t n = fread(buf, 1, sizeof(buf) - 1, f);
    fclose(f);
    if (!n) return;
    buf[n] = 0;
    wchar_t wb[8192];
    int wn = MultiByteToWideChar(CP_UTF8, 0, buf, (int)n, wb, 8191);
    if (wn <= 0) return;
    wb[wn] = 0;
    wchar_t *ctx = NULL;
    for (wchar_t *ln = wcstok(wb, L"\r\n", &ctx); ln; ln = wcstok(NULL, L"\r\n", &ctx)) {
        if (ln[0] == 0xFEFF) ln++;
        cst_parse_line(ln);
    }
}
static Q *cst_find(const wchar_t *nm) {
    cst_load();
    for (int i = g_cst_n - 1; i >= 0; i--) if (!wcscmp(g_cst[i].name, nm)) return &g_cst[i].q;
    return NULL;
}

static int uc_q_dim(int idx, signed char *dl, signed char *dm, signed char *dt);
static double uc_q_mul(int idx);
static double uc_q_add(int idx);
static int uc_q_n(void);
static const wchar_t *uc_q_name(int idx);
static Q xunary(ExprParser *p);
static Q xpower(ExprParser *p);
static int eval_q(const wchar_t *in, Q *out, wchar_t *err, int errcap, int *errpos, int *errlen);

/* ---- Q 基本运算 ---- */
static Q q_mk(double v, int dl, int dm, int dt, int unit) {
    Q q;
    q.v = v; q.dl = (signed char)dl; q.dm = (signed char)dm; q.dt = (signed char)dt; q.unit = (short)unit;
    q.radix = 0;
    q.pref = 0;   /* v6.0：用户输入里带的单位因子（mm^2 → 1e-6），显示优先用它 */
    return q;
}
static Q q_num(double v) { return q_mk(v, 0, 0, 0, -1); }
static int q_dimless(Q a) { return a.dl == 0 && a.dm == 0 && a.dt == 0; }
static int q_samedim(Q a, Q b) { return a.dl == b.dl && a.dm == b.dm && a.dt == b.dt; }
static Q q_mulq(Q a, Q b) {
    int hasd = a.dl || a.dm || a.dt;
    int u = hasd ? a.unit : ((b.dl || b.dm || b.dt) ? b.unit : -1);
    return q_mk(a.v * b.v, a.dl + b.dl, a.dm + b.dm, a.dt + b.dt, u);
}
static Q q_divq(Q a, Q b) {
    int u = (a.dl || a.dm || a.dt) ? a.unit : -1;
    return q_mk(a.v / b.v, a.dl - b.dl, a.dm - b.dm, a.dt - b.dt, u);
}
/* 单位本身的量（1 m、1 kN…） */
static Q q_unit(int idx) {
    return q_mk(uc_q_mul(idx), 0, 0, 0, idx);  /* 量纲在调用处补 */
}

/* ---- 变量 / 参数 / 自定义函数 ---- */
#define VAR_MAX 24
#define VAR_NLEN 24
typedef struct { wchar_t name[VAR_NLEN]; Q q; wchar_t def[96]; } Var;
static Var g_vars[VAR_MAX];
static int g_vars_n = 0;

#define PAR_MAX 8
typedef struct { wchar_t name[20]; Q q; } Par;
static Par g_pars[PAR_MAX];
static int g_pars_n = 0;

#define DEF_MAX 12
#define DEF_NP 4
typedef struct { wchar_t name[20]; wchar_t par[DEF_NP][16]; int np; wchar_t body[220]; } UserFn;
static UserFn g_defs[DEF_MAX];
static int g_defs_n = 0;
static int g_def_depth = 0;
static int g_solve_depth = 0;

static Q *var_find(const wchar_t *nm) {
    for (int i = g_pars_n - 1; i >= 0; i--) if (!wcscmp(g_pars[i].name, nm)) return &g_pars[i].q;
    for (int i = g_vars_n - 1; i >= 0; i--) if (!wcscmp(g_vars[i].name, nm)) return &g_vars[i].q;
    return NULL;
}
static int var_index(const wchar_t *nm) {
    for (int i = 0; i < g_vars_n; i++) if (!wcscmp(g_vars[i].name, nm)) return i;
    return -1;
}
static int var_set(const wchar_t *nm, Q q, const wchar_t *def) {
    int i = var_index(nm);
    if (i < 0) {
        if (g_vars_n >= VAR_MAX) return 0;
        i = g_vars_n++;
        wcsncpy(g_vars[i].name, nm, VAR_NLEN - 1);
        g_vars[i].name[VAR_NLEN - 1] = 0;
    }
    g_vars[i].q = q;
    if (def) { wcsncpy(g_vars[i].def, def, 95); g_vars[i].def[95] = 0; } else g_vars[i].def[0] = 0;
    return 1;
}
static int var_del(const wchar_t *nm) {
    int i = var_index(nm);
    if (i < 0) return 0;
    for (int k = i; k + 1 < g_vars_n; k++) g_vars[k] = g_vars[k + 1];
    g_vars_n--;
    return 1;
}
static void vars_clear(void) { g_vars_n = 0; }
static int def_find(const wchar_t *nm) {
    for (int i = 0; i < g_defs_n; i++) if (!wcscmp(g_defs[i].name, nm)) return i;
    return -1;
}
static int def_add(const UserFn *f) {
    int i = def_find(f->name);
    if (i < 0) {
        if (g_defs_n >= DEF_MAX) return 0;
        i = g_defs_n++;
    }
    g_defs[i] = *f;
    return 1;
}
static int def_del(const wchar_t *nm) {
    int i = def_find(nm);
    if (i < 0) return 0;
    for (int k = i; k + 1 < g_defs_n; k++) g_defs[k] = g_defs[k + 1];
    g_defs_n--;
    return 1;
}
static void defs_clear(void) { g_defs_n = 0; }

/* 函数参数的个数检查 */
static int xargc_need(ExprParser *p, const wchar_t *fn, int na, int lo, int hi) {
    if (na >= lo && na <= hi) return 1;
    wchar_t msg[64];
    if (lo == hi) swprintf(msg, 64, L"%ls 需要 %d 个参数", fn, lo);
    else swprintf(msg, 64, L"%ls 需要 %d~%d 个参数", fn, lo, hi);
    xerr(p, msg);
    return 0;
}

/* 四舍五入（半数远离 0，正负对称）；带相对容差，避免 1.005*100=100.49999999999999 这类浮点误差落到下一位 */
static double xround_half(double x) {
    double a = fabs(x);
    double eps = 1e-12 * (a > 1.0 ? a : 1.0);
    double r = floor(a + 0.5 + eps);
    return x < 0 ? -r : r;
}

/* 名字像不像某个已知名字（拼写近似）：编辑距离 ≤ 1，或前 3 个字符相同且长度差 ≤ 2 */
static int xnear_name(const wchar_t *a, const wchar_t *b) {
    int la = (int)wcslen(a), lb = (int)wcslen(b);
    if (!la || !lb) return 0;
    if (!wcsicmp(a, b)) return 100;
    int d[32][32];
    if (la > 31 || lb > 31) return 0;
    for (int i = 0; i <= la; i++) d[i][0] = i;
    for (int j = 0; j <= lb; j++) d[0][j] = j;
    for (int i = 1; i <= la; i++)
        for (int j = 1; j <= lb; j++) {
            int c = tolower(a[i - 1]) == tolower(b[j - 1]) ? 0 : 1;
            int m = d[i - 1][j] + 1;
            if (d[i][j - 1] + 1 < m) m = d[i][j - 1] + 1;
            if (d[i - 1][j - 1] + c < m) m = d[i - 1][j - 1] + c;
            if (i > 1 && j > 1 && tolower(a[i - 1]) == tolower(b[j - 2]) && tolower(a[i - 2]) == tolower(b[j - 1]) && d[i - 2][j - 2] + 1 < m)
                m = d[i - 2][j - 2] + 1;
            d[i][j] = m;
        }
    int dist = d[la][lb];
    if (dist <= 1) return 90;
    if (dist == 2 && la <= 4) return 80;   /* 短名（sin/cos/log）容 2 个字符差 */
    return 0;
}

/* 已知函数名表（用于「是不是 xxx?」提示与自定义函数重名判断） */
static const wchar_t *const g_fn_names[] = {
    L"sqrt", L"cbrt", L"sin", L"cos", L"tan", L"sind", L"cosd", L"tand", L"asin", L"acos", L"atan",
    L"asind", L"acosd", L"atand", L"atan2", L"hypot", L"sinh", L"cosh", L"tanh", L"asinh", L"acosh", L"atanh",
    L"deg", L"rad", L"gcd", L"lcm", L"abs", L"ln", L"log", L"log2", L"log10", L"exp", L"floor", L"ceil",
    L"round", L"c", L"p", L"mod", L"min", L"max", L"pow", L"interp", L"solve", NULL
};
static int xfn_known(const wchar_t *nm) {
    for (int i = 0; g_fn_names[i]; i++) if (!wcscmp(g_fn_names[i], nm)) return 1;
    return 0;
}

/* 量纲名（报错用）：尽量写出单位名 */
static void q_dim_text(ExprParser *p, Q a, wchar_t *out, int cap) {
    (void)p;
    if (q_dimless(a)) { wcsncpy(out, L"无量纲", (size_t)cap - 1); out[cap - 1] = 0; return; }
    if (a.unit >= 0) { wcsncpy(out, uc_q_name(a.unit), (size_t)cap - 1); out[cap - 1] = 0; return; }
    swprintf(out, (size_t)cap, L"量纲(%d,%d,%d)", a.dl, a.dm, a.dt);
}

/* 加减：量纲相同直接加减；一边无量纲时按「同单位」处理（乘对方单位的换算因子）。
   返回 0 = 两个都带单位但量纲不同，不能加减 */
static int q_addsub2(Q a, Q b, int sub, Q *o) {
    if (q_samedim(a, b)) {
        int u = (a.dl || a.dm || a.dt) ? (a.unit >= 0 ? a.unit : b.unit) : -1;
        *o = q_mk(sub ? a.v - b.v : a.v + b.v, a.dl, a.dm, a.dt, u);
        return 1;
    }
    if (q_dimless(a)) {
        double m = (b.unit >= 0) ? uc_q_mul(b.unit) : 1.0;
        double av = a.v * m;
        *o = q_mk(sub ? av - b.v : av + b.v, b.dl, b.dm, b.dt, b.unit);
        return 1;
    }
    if (q_dimless(b)) {
        double m = (a.unit >= 0) ? uc_q_mul(a.unit) : 1.0;
        double bv = b.v * m;
        *o = q_mk(sub ? a.v - bv : a.v + bv, a.dl, a.dm, a.dt, a.unit);
        return 1;
    }
    return 0;
}
static Q q_addsub(ExprParser *p, Q a, Q b, int sub) {
    Q o;
    if (q_addsub2(a, b, sub, &o)) return o;
    wchar_t t1[40], t2[40], msg[128];
    q_dim_text(p, a, t1, 40);
    q_dim_text(p, b, t2, 40);
    swprintf(msg, 128, L"单位不一致：%ls 和 %ls 不能相加减", t1, t2);
    xerr(p, msg);
    return q_num(0);
}

static Q q_pow(ExprParser *p, Q b, Q e) {
    if (!q_dimless(e)) { xerr(p, L"指数不能带单位"); return q_num(0); }
    if (q_dimless(b)) return q_num(pow(b.v, e.v));
    double ev = floor(e.v + 0.5);
    if (fabs(e.v - ev) > 1e-9 || fabs(ev) > 8) { xerr(p, L"带单位的量只能取整数次幂（|n|≤8）"); return q_num(0); }
    int k = (int)ev;
    if (b.v == 0 && k < 0) { xerr(p, L"除数不能为 0"); return q_num(0); }
    if (b.v < 0 && (k % 2 == 0)) { xerr(p, L"负数不能取该次幂"); return q_num(0); }
    return q_mk(pow(b.v, (double)k), b.dl * k, b.dm * k, b.dt * k, k == 1 ? b.unit : -1);
}

static Q q_root(ExprParser *p, Q a, int k) {
    if (a.dl % k || a.dm % k || a.dt % k) {
        xerr(p, k == 2 ? L"sqrt 的量纲必须是平方数（如 mm²）" : L"cbrt 的量纲必须是立方数");
        return q_num(0);
    }
    if (k == 2 && a.v < 0) { xerr(p, L"负数不能开平方"); return q_num(0); }
    double v = (k == 2) ? sqrt(a.v) : cbrt(a.v);
    return q_mk(v, a.dl / k, a.dm / k, a.dt / k, -1);
}

static Q q_need1(ExprParser *p, const wchar_t *fn, int na, Q *a) {
    if (!xargc_need(p, fn, na, 1, 1)) return q_num(0);
    return a[0];
}
/* 无量纲要求的参数检查 */
static int q_req_dimless(ExprParser *p, const wchar_t *fn, Q a) {
    if (q_dimless(a)) return 1;
    wchar_t msg[96];
    swprintf(msg, 96, L"%ls 的参数不能带单位", fn);
    xerr(p, msg);
    return 0;
}

/* 自定义函数调用：把实参绑到形参上，算函数体 */
static Q xcall_user(ExprParser *p, int di, Q *a, int na) {
    UserFn *f = &g_defs[di];
    if (na != f->np) {
        wchar_t msg[64];
        swprintf(msg, 64, L"%ls 需要 %d 个参数", f->name, f->np);
        xerr(p, msg);
        return q_num(0);
    }
    if (g_def_depth > 6) { xerr(p, L"自定义函数递归太深（或循环引用）"); return q_num(0); }
    Par save[PAR_MAX];
    int sn = g_pars_n;
    if (sn > PAR_MAX) sn = PAR_MAX;
    memcpy(save, g_pars, sizeof(Par) * (size_t)sn);
    g_pars_n = 0;
    for (int i = 0; i < f->np; i++) {
        wcsncpy(g_pars[g_pars_n].name, f->par[i], 19);
        g_pars[g_pars_n].name[19] = 0;
        g_pars[g_pars_n].q = a[i];
        g_pars_n++;
    }
    g_def_depth++;
    Q r;
    wchar_t e[64];
    if (!eval_q(f->body, &r, e, 64, NULL, NULL)) {
        wchar_t msg[96];
        swprintf(msg, 96, L"%ls(): %ls", f->name, e[0] ? e : L"算式有误");
        xerr(p, msg);
        r = q_num(0);
    }
    g_def_depth--;
    memcpy(g_pars, save, sizeof(Par) * (size_t)sn);
    g_pars_n = sn;
    return r;
}

static Q xprimary(ExprParser *p) {
    xskip(p);
    if (*p->s == L'(') {
        p->s++;
        Q v = xexpr(p);
        xskip(p);
        if (*p->s == L')') p->s++; else xerr(p, L"括号不配对：这个 ( 少了对应的 )");
        return v;
    }
    if (iswdigit((wint_t)*p->s) || *p->s == L'.') {
        /* v6.0：进制字面量 0x1F / 0b1010 / 0o17 */
        if (p->s[0] == L'0' && p->s[1] && p->s[2] &&
            (p->s[1] == L'x' || p->s[1] == L'X' || p->s[1] == L'b' || p->s[1] == L'B' ||
             p->s[1] == L'o' || p->s[1] == L'O')) {
            int base = (p->s[1] == L'x' || p->s[1] == L'X') ? 16 : ((p->s[1] == L'b' || p->s[1] == L'B') ? 2 : 8);
            const wchar_t *q = p->s + 2;
            wchar_t dig[80];
            int nb = 0;
            for (;; q++) {
                int c = *q;
                int ok = 0;
                if (base == 16) ok = iswxdigit((wint_t)c);
                else if (base == 2) ok = (c == L'0' || c == L'1');
                else ok = (c >= L'0' && c <= L'7');
                if (!ok) break;
                if (nb < 78) dig[nb++] = (wchar_t)c;
            }
            /* 允许 16 进制里的下划线分组 0xFF_FF */
            if (nb == 0) { xerr(p, L"进制字面量缺数字：0x1F / 0b1010 / 0o17"); return q_num(0); }
            if (iswalnum((wint_t)*q) || *q == L'_') { xerr(p, L"进制字面量里有非法字符"); return q_num(0); }
            dig[nb] = 0;
            wchar_t *end = NULL;
            unsigned long long uv = wcstoull(dig, &end, base);
            p->s = q;
            return q_num((double)uv);
        }
        /* 允许从 Excel 复制来的千分位写法 1,234.5：仅当首段 1–3 位、其后每组恰好 3 位才当分隔符，
           避免把 C(10,3) / log(100,10) 的参数逗号吃进数字里 */
        const wchar_t *q = p->s;
        wchar_t numbuf[80];
        int nb = 0;
        int dlen = 0;
        while (iswdigit((wint_t)*q)) {
            if (nb < 78) numbuf[nb++] = *q;
            dlen++; q++;
        }
        if (dlen >= 1 && dlen <= 3 && *q == L',') {
            const wchar_t *g = q;
            while (*g == L',' && iswdigit((wint_t)g[1]) && iswdigit((wint_t)g[2]) &&
                   iswdigit((wint_t)g[3]) && !iswdigit((wint_t)g[4])) {
                if (nb + 3 < 78) { memcpy(numbuf + nb, g + 1, 3 * sizeof(wchar_t)); nb += 3; }
                g += 4;
            }
            if (g != q) q = g;
        }
        if (*q == L'.') {
            if (nb < 78) numbuf[nb++] = *q;
            q++;
            while (iswdigit((wint_t)*q)) {
                if (nb < 78) numbuf[nb++] = *q;
                q++;
            }
        }
        /* 科学计数法：1e3、2.5e-3、1.2E+6；只有 e/E 后面确实跟数字（可带符号）才当指数，好让 2e 仍是 2×e */
        if (*q == L'e' || *q == L'E') {
            const wchar_t *ee = q + 1;
            if (*ee == L'+' || *ee == L'-') ee++;
            if (iswdigit((wint_t)*ee)) {
                if (nb < 78) numbuf[nb++] = L'e';
                q++;
                if (*q == L'+' || *q == L'-') { if (nb < 78) numbuf[nb++] = *q; q++; }
                while (iswdigit((wint_t)*q)) {
                    if (nb < 78) numbuf[nb++] = *q;
                    q++;
                }
            }
        }
        numbuf[nb] = 0;
        wchar_t *end = NULL;
        double v = wcstod(numbuf, &end);
        if (end == numbuf) { xerr(p, L"数字写法有误"); return q_num(0); }
        p->s = q;
        /* 度数后缀 30° = 30×π/180（弧度），sin(30°)=0.5 */
        if (*p->s == L'\u00b0') { p->s++; v = v * 3.14159265358979323846 / 180.0; }
        /* v6.0：数字紧跟单位名（10kN、50mm^2、3.5 m）——单位必须和数字绑成同一个因子，
           否则 1m/1m 会被拆成 (1*m)/1*m。这里就地吃掉单位（含 ^整数指数）。 */
        {
            const wchar_t *sv = p->s;
            xskip(p);
            int ulen = 0;
            int ui = uc_q_find_at(p->s, &ulen);
            if (ui >= 0) {
                signed char dl = 0, dm = 0, dt = 0;
                uc_q_dim(ui, &dl, &dm, &dt);
                double um = uc_q_mul(ui);
                p->s += ulen;
                int ex = 1;
                if (*p->s == L'^') {
                    const wchar_t *sv2 = p->s;
                    p->s++;
                    xskip(p);
                    wchar_t *e2 = NULL;
                    double ev = wcstod(p->s, &e2);
                    if (e2 != p->s && ev == floor(ev) && ev >= -4 && ev <= 4) { ex = (int)ev; p->s = e2; }
                    else p->s = sv2;
                }
                {
                    Q rq = q_mk(v * pow(um, ex), dl * (ex == 1 ? 1 : ex), dm * (ex == 1 ? 1 : ex), dt * (ex == 1 ? 1 : ex), ex == 1 ? ui : -1);
                    if (ex != 1) rq.pref = pow(um, ex);   /* 记住用户写的单位（50mm^2），显示时优先 */
                    return rq;
                }
            }
            p->s = sv;
        }
        return q_num(v);
    }
    if (iswalpha((wint_t)*p->s)) {
        const wchar_t *namestart = p->s;   /* 出错时选中的名字起点 */
        wchar_t name[24];
        int n = 0;
        while ((iswalpha((wint_t)*p->s) || iswdigit((wint_t)*p->s) || *p->s == L'_') && n < 23) {
            name[n++] = (wchar_t)towlower((wint_t)*p->s);
            p->s++;
        }
        name[n] = 0;
        const wchar_t *save = p->s;
        xskip(p);
        if (*p->s == L'(') {
            p->s++;
            Q a[16];
            int na = 0;
            for (int i = 0; i < 16; i++) a[i] = q_num(0);
            xskip(p);
            if (*p->s != L')') {
                for (;;) {
                    if (na >= 16) { xerr(p, L"函数参数太多"); return q_num(0); }
                    a[na++] = xexpr(p);
                    xskip(p);
                    if (*p->s == L',') { p->s++; xskip(p); continue; }
                    break;
                }
            }
            xskip(p);
            if (*p->s == L')') p->s++; else { xerr(p, L"括号不配对：这个 ( 少了对应的 )"); return q_num(0); }
            /* ---- 自定义函数 ---- */
            {
                int di = def_find(name);
                if (di >= 0) return xcall_user(p, di, a, na);
            }
            /* ---- 内置函数 ---- */
            if (!wcscmp(name, L"sqrt")) { Q x = q_need1(p, L"sqrt", na, a); return q_root(p, x, 2); }
            if (!wcscmp(name, L"cbrt")) { Q x = q_need1(p, L"cbrt", na, a); return q_root(p, x, 3); }
            if (!wcscmp(name, L"sin")) { Q x = q_need1(p, L"sin", na, a); if (!q_req_dimless(p, L"sin", x)) return q_num(0); return q_num(sin(x.v)); }
            if (!wcscmp(name, L"cos")) { Q x = q_need1(p, L"cos", na, a); if (!q_req_dimless(p, L"cos", x)) return q_num(0); return q_num(cos(x.v)); }
            if (!wcscmp(name, L"tan")) { Q x = q_need1(p, L"tan", na, a); if (!q_req_dimless(p, L"tan", x)) return q_num(0); return q_num(tan(x.v)); }
            if (!wcscmp(name, L"sind")) { Q x = q_need1(p, L"sind", na, a); if (!q_req_dimless(p, L"sind", x)) return q_num(0); return q_num(sin(x.v * 3.14159265358979323846 / 180.0)); }
            if (!wcscmp(name, L"cosd")) { Q x = q_need1(p, L"cosd", na, a); if (!q_req_dimless(p, L"cosd", x)) return q_num(0); return q_num(cos(x.v * 3.14159265358979323846 / 180.0)); }
            if (!wcscmp(name, L"tand")) { Q x = q_need1(p, L"tand", na, a); if (!q_req_dimless(p, L"tand", x)) return q_num(0); return q_num(tan(x.v * 3.14159265358979323846 / 180.0)); }
            if (!wcscmp(name, L"asin")) { Q x = q_need1(p, L"asin", na, a); if (!q_req_dimless(p, L"asin", x)) return q_num(0); if (x.v < -1 || x.v > 1) { xerr(p, L"asin 的参数须在 -1~1 之间"); return q_num(0); } return q_num(asin(x.v)); }
            if (!wcscmp(name, L"acos")) { Q x = q_need1(p, L"acos", na, a); if (!q_req_dimless(p, L"acos", x)) return q_num(0); if (x.v < -1 || x.v > 1) { xerr(p, L"acos 的参数须在 -1~1 之间"); return q_num(0); } return q_num(acos(x.v)); }
            if (!wcscmp(name, L"atan")) { Q x = q_need1(p, L"atan", na, a); if (!q_req_dimless(p, L"atan", x)) return q_num(0); return q_num(atan(x.v)); }
            if (!wcscmp(name, L"asind")) { Q x = q_need1(p, L"asind", na, a); if (!q_req_dimless(p, L"asind", x)) return q_num(0); if (x.v < -1 || x.v > 1) { xerr(p, L"asind 的参数须在 -1~1 之间"); return q_num(0); } return q_num(asin(x.v) * 180.0 / 3.14159265358979323846); }
            if (!wcscmp(name, L"acosd")) { Q x = q_need1(p, L"acosd", na, a); if (!q_req_dimless(p, L"acosd", x)) return q_num(0); if (x.v < -1 || x.v > 1) { xerr(p, L"acosd 的参数须在 -1~1 之间"); return q_num(0); } return q_num(acos(x.v) * 180.0 / 3.14159265358979323846); }
            if (!wcscmp(name, L"atand")) { Q x = q_need1(p, L"atand", na, a); if (!q_req_dimless(p, L"atand", x)) return q_num(0); return q_num(atan(x.v) * 180.0 / 3.14159265358979323846); }
            if (!wcscmp(name, L"atan2")) {
                if (!xargc_need(p, L"atan2", na, 2, 2)) return q_num(0);
                if (!q_samedim(a[0], a[1])) { xerr(p, L"atan2 的两个参数单位要一致"); return q_num(0); }
                if (a[0].v == 0 && a[1].v == 0) { xerr(p, L"atan2(0,0) 无定义"); return q_num(0); }
                return q_num(atan2(a[0].v, a[1].v));
            }
            if (!wcscmp(name, L"hypot")) {
                if (!xargc_need(p, L"hypot", na, 2, 2)) return q_num(0);
                if (!q_samedim(a[0], a[1])) { xerr(p, L"hypot 的两个参数单位要一致"); return q_num(0); }
                return q_mk(hypot(a[0].v, a[1].v), a[0].dl, a[0].dm, a[0].dt, a[0].unit);
            }
            if (!wcscmp(name, L"log2")) { Q x = q_need1(p, L"log2", na, a); if (!q_req_dimless(p, L"log2", x)) return q_num(0); if (x.v <= 0) { xerr(p, L"对数的参数须大于 0"); return q_num(0); } return q_num(log2(x.v)); }
            if (!wcscmp(name, L"sinh")) { Q x = q_need1(p, L"sinh", na, a); if (!q_req_dimless(p, L"sinh", x)) return q_num(0); return q_num(sinh(x.v)); }
            if (!wcscmp(name, L"cosh")) { Q x = q_need1(p, L"cosh", na, a); if (!q_req_dimless(p, L"cosh", x)) return q_num(0); return q_num(cosh(x.v)); }
            if (!wcscmp(name, L"tanh")) { Q x = q_need1(p, L"tanh", na, a); if (!q_req_dimless(p, L"tanh", x)) return q_num(0); return q_num(tanh(x.v)); }
            if (!wcscmp(name, L"asinh")) { Q x = q_need1(p, L"asinh", na, a); if (!q_req_dimless(p, L"asinh", x)) return q_num(0); return q_num(asinh(x.v)); }
            if (!wcscmp(name, L"acosh")) { Q x = q_need1(p, L"acosh", na, a); if (!q_req_dimless(p, L"acosh", x)) return q_num(0); if (x.v < 1) { xerr(p, L"acosh 的参数须 ≥ 1"); return q_num(0); } return q_num(acosh(x.v)); }
            if (!wcscmp(name, L"atanh")) { Q x = q_need1(p, L"atanh", na, a); if (!q_req_dimless(p, L"atanh", x)) return q_num(0); if (x.v <= -1 || x.v >= 1) { xerr(p, L"atanh 的参数须在 -1~1 之间（不含端点）"); return q_num(0); } return q_num(atanh(x.v)); }
            if (!wcscmp(name, L"deg")) { Q x = q_need1(p, L"deg", na, a); if (!q_req_dimless(p, L"deg", x)) return q_num(0); return q_num(x.v * 180.0 / 3.14159265358979323846); }
            if (!wcscmp(name, L"rad")) { Q x = q_need1(p, L"rad", na, a); if (!q_req_dimless(p, L"rad", x)) return q_num(0); return q_num(x.v * 3.14159265358979323846 / 180.0); }
            if (!wcscmp(name, L"gcd") || !wcscmp(name, L"lcm")) {
                if (!xargc_need(p, name, na, 2, 2)) return q_num(0);
                if (!q_req_dimless(p, name, a[0]) || !q_req_dimless(p, name, a[1])) return q_num(0);
                if (a[0].v != floor(a[0].v) || a[1].v != floor(a[1].v) || fabs(a[0].v) > 9e15 || fabs(a[1].v) > 9e15) {
                    xerr(p, L"gcd/lcm 需要整数");
                    return q_num(0);
                }
                long long x = (long long)fabs(a[0].v), y = (long long)fabs(a[1].v);
                long long g = x, h = y;
                while (h) { long long t = g % h; g = h; h = t; }
                if (!wcscmp(name, L"lcm")) {
                    if (!g) return q_num(0);
                    double l = (double)(x / g) * (double)y;
                    if (l > 9e15) { xerr(p, L"lcm 结果太大"); return q_num(0); }
                    return q_num(l);
                }
                return q_num((double)g);
            }
            if (!wcscmp(name, L"abs")) { Q x = q_need1(p, L"abs", na, a); return q_mk(fabs(x.v), x.dl, x.dm, x.dt, x.unit); }
            if (!wcscmp(name, L"ln")) { Q x = q_need1(p, L"ln", na, a); if (!q_req_dimless(p, L"ln", x)) return q_num(0); if (x.v <= 0) { xerr(p, L"对数的参数须大于 0"); return q_num(0); } return q_num(log(x.v)); }
            if (!wcscmp(name, L"log10")) { Q x = q_need1(p, L"log10", na, a); if (!q_req_dimless(p, L"log10", x)) return q_num(0); if (x.v <= 0) { xerr(p, L"对数的参数须大于 0"); return q_num(0); } return q_num(log10(x.v)); }
            if (!wcscmp(name, L"log")) {
                if (!xargc_need(p, L"log", na, 1, 2)) return q_num(0);
                if (!q_req_dimless(p, L"log", a[0])) return q_num(0);
                if (na == 2 && !q_req_dimless(p, L"log", a[1])) return q_num(0);
                if (a[0].v <= 0 || (na == 2 && (a[1].v <= 0 || a[1].v == 1))) { xerr(p, L"对数的参数须大于 0"); return q_num(0); }
                return q_num(na == 1 ? log10(a[0].v) : log(a[0].v) / log(a[1].v));
            }
            if (!wcscmp(name, L"exp")) { Q x = q_need1(p, L"exp", na, a); if (!q_req_dimless(p, L"exp", x)) return q_num(0); return q_num(exp(x.v)); }
            if (!wcscmp(name, L"floor")) { Q x = q_need1(p, L"floor", na, a); return q_mk(floor(x.v), x.dl, x.dm, x.dt, x.unit); }
            if (!wcscmp(name, L"ceil")) { Q x = q_need1(p, L"ceil", na, a); return q_mk(ceil(x.v), x.dl, x.dm, x.dt, x.unit); }
            if (!wcscmp(name, L"round")) {
                if (!xargc_need(p, L"round", na, 1, 2)) return q_num(0);
                if (na == 1) return q_mk(xround_half(a[0].v), a[0].dl, a[0].dm, a[0].dt, a[0].unit);
                if (!q_req_dimless(p, L"round", a[1])) return q_num(0);
                double k = pow(10.0, floor(a[1].v + 0.5));
                return q_mk(xround_half(a[0].v * k) / k, a[0].dl, a[0].dm, a[0].dt, a[0].unit);
            }
            if (!wcscmp(name, L"c") || !wcscmp(name, L"p")) {   /* 组合 C(n,k) / 排列 P(n,k) */
                if (!xargc_need(p, name, na, 2, 2)) return q_num(0);
                if (!q_req_dimless(p, name, a[0]) || !q_req_dimless(p, name, a[1])) return q_num(0);
                double nn = a[0].v, kk = a[1].v;
                if (nn < 0 || kk < 0 || nn != floor(nn) || kk != floor(kk) || kk > nn || nn > 170) {
                    xerr(p, L"C/P 需要 0≤k≤n≤170 的整数");
                    return q_num(0);
                }
                double r = 1;
                for (int i = 0; i < (int)kk; i++) r *= (nn - i);
                if (!wcscmp(name, L"c")) {
                    double d = 1;
                    for (int i = 2; i <= (int)kk; i++) d *= i;
                    r /= d;
                }
                return q_num(r);
            }
            if (!wcscmp(name, L"mod")) {
                if (!xargc_need(p, L"mod", na, 2, 2)) return q_num(0);
                if (!q_req_dimless(p, L"mod", a[0]) || !q_req_dimless(p, L"mod", a[1])) return q_num(0);
                if (a[1].v == 0) { xerr(p, L"模数不能为 0"); return q_num(0); }
                return q_num(fmod(a[0].v, a[1].v));
            }
            if (!wcscmp(name, L"min") || !wcscmp(name, L"max")) {
                if (na < 1) { xerr(p, na ? L"min/max 需要参数" : L"min/max 需要参数"); return q_num(0); }
                for (int i = 1; i < na; i++)
                    if (!q_samedim(a[0], a[i])) { xerr(p, L"min/max 的参数单位要一致"); return q_num(0); }
                Q m = a[0];
                int ismax = !wcscmp(name, L"max");
                for (int i = 1; i < na; i++)
                    if (ismax ? (a[i].v > m.v) : (a[i].v < m.v)) m = a[i];
                return m;
            }
            if (!wcscmp(name, L"pow")) {
                if (!xargc_need(p, L"pow", na, 2, 2)) return q_num(0);
                return q_pow(p, a[0], a[1]);
            }
            if (!wcscmp(name, L"xor")) {
                if (!xargc_need(p, L"xor", na, 2, 2)) return q_num(0);
                long long a0 = 0, b0 = 0;
                if (!xbit_int(p, L"xor", a[0], &a0) || !xbit_int(p, L"xor", a[1], &b0)) return q_num(0);
                return q_num((double)(a0 ^ b0));
            }
            /* v6.0：进制显示 hex(255) → 0xFF、bin(10) → 0b1010、oct(8) → 0o10 */
            if (!wcscmp(name, L"hex") || !wcscmp(name, L"bin") || !wcscmp(name, L"oct")) {
                if (!xargc_need(p, name, na, 1, 1)) return q_num(0);
                long long iv = 0;
                if (!xbit_int(p, name, a[0], &iv)) return q_num(0);
                Q r = q_num(a[0].v);
                r.radix = (signed char)(!wcscmp(name, L"hex") ? 16 : (!wcscmp(name, L"bin") ? 2 : 8));
                return r;
            }
            /* v6.0：线性插值 interp(x, x1,y1, x2,y2, …) */
            if (!wcscmp(name, L"interp")) {
                if (na < 5 || ((na - 1) % 2) != 0) { xerr(p, L"interp 需要：interp(x, x1,y1, x2,y2, …)"); return q_num(0); }
                for (int i = 0; i < na; i++) if (!q_req_dimless(p, L"interp", a[i])) return q_num(0);
                int np = (na - 1) / 2;
                double xs[8], ys[8];
                if (np > 8) { xerr(p, L"interp 最多 8 组点"); return q_num(0); }
                for (int i = 0; i < np; i++) { xs[i] = a[1 + i * 2].v; ys[i] = a[2 + i * 2].v; }
                /* 按 x 排序（插入排序，点少） */
                for (int i = 1; i < np; i++) {
                    double xv = xs[i], yv = ys[i];
                    int j = i - 1;
                    while (j >= 0 && xs[j] > xv) { xs[j + 1] = xs[j]; ys[j + 1] = ys[j]; j--; }
                    xs[j + 1] = xv; ys[j + 1] = yv;
                }
                double x = a[0].v;
                if (x < xs[0] - 1e-12 || x > xs[np - 1] + 1e-12) { xerr(p, L"interp 的 x 超出已知点的范围"); return q_num(0); }
                for (int i = 0; i + 1 < np; i++) {
                    if (x <= xs[i + 1] + 1e-12 || i + 2 == np) {
                        double dx = xs[i + 1] - xs[i];
                        if (dx == 0) return q_num(ys[i]);
                        return q_num(ys[i] + (ys[i + 1] - ys[i]) * (x - xs[i]) / dx);
                    }
                }
                return q_num(ys[np - 1]);
            }
            {
                wchar_t msg[128];
                swprintf(msg, 128, L"未知函数「%ls」", name);
                /* v6.0：拼写近似提示 */
                const wchar_t *best = NULL;
                int bs = 0;
                if (n >= 2)
                    for (int i = 0; g_fn_names[i]; i++) {
                        int s = xnear_name(name, g_fn_names[i]);
                        if (s > bs) { bs = s; best = g_fn_names[i]; }
                    }
                if (best) swprintf(msg, 128, L"未知函数「%ls」——是不是 %ls？", name, best);
                if (!p->errpos) p->errpos = namestart;
                xerr(p, msg);
            }
            return q_num(0);
        }
        /* 不是函数调用：常量 / 变量 / 单位 */
        if (!wcscmp(name, L"pi")) return q_num(3.14159265358979323846);
        if (!wcscmp(name, L"e")) return q_num(2.71828182845904523536);
        if (!wcscmp(name, L"ans")) {
            if (!g_last_result[0]) { xerr(p, L"还没有上次结果"); return q_num(0); }
            Q aq;
            if (eval_q(g_last_result, &aq, NULL, 0, NULL, NULL)) return aq;
            return q_num(wcstod(g_last_result, NULL));
        }
        {
            Q *vq = var_find(name);
            if (vq) return *vq;
        }
        /* v6.0：常数库（constants.txt，界面可编辑；同名变量可覆盖） */
        {
            Q *cq = cst_find(name);
            if (cq) return *cq;
        }
        /* 单位（词典里最长的、在当前名字位置起始的、右边界成立的） */
        {
            int ulen = 0;
            int ui = uc_q_find_at(namestart, &ulen);
            if (ui >= 0) {
                signed char dl = 0, dm = 0, dt = 0;
                uc_q_dim(ui, &dl, &dm, &dt);
                p->s = namestart + ulen;
                return q_mk(uc_q_mul(ui), dl, dm, dt, ui);
            }
        }
        {
            wchar_t msg[128];
            if (uc_hint_unit(name)) {
                swprintf(msg, 128, L"未知名称「%ls」（要换算请写：10 %ls to mm）", name, name);
            } else {
                swprintf(msg, 128, L"未知名称「%ls」", name);
                /* 变量名拼错近似提示 */
                const wchar_t *best = NULL;
                int bs = 0;
                for (int i = 0; i < g_vars_n; i++) {
                    int s = xnear_name(name, g_vars[i].name);
                    if (s > bs) { bs = s; best = g_vars[i].name; }
                }
                if (n >= 2)
                    for (int i = 0; g_fn_names[i]; i++) {
                        int s = xnear_name(name, g_fn_names[i]);
                        if (s > bs) { bs = s; best = g_fn_names[i]; }
                    }
                if (best) swprintf(msg, 128, L"未知名称「%ls」——是不是 %ls？", name, best);
            }
            if (!p->errpos) p->errpos = namestart;
            xerr(p, msg);
            return q_num(0);
        }
    }
    if (!*p->s) { xerr(p, L"算式不完整"); return q_num(0); }
    {
        wchar_t msg[64];
        if (*p->s == L')') wcsncpy(msg, L"括号不配对：这个 ) 前面没有对应的 (", 63);
        else swprintf(msg, 64, L"无法识别「%lc」", *p->s);
        msg[63] = 0;
        xerr(p, msg);
    }
    return q_num(0);
}

static Q xpower(ExprParser *p) {
    Q b = xprimary(p);
    for (;;) {   /* 后缀阶乘：5! = 120 */
        xskip(p);
        if (*p->s != L'!') break;
        p->s++;
        if (!p->ok) return q_num(0);
        if (!q_req_dimless(p, L"!", b)) return q_num(0);
        if (b.v < 0 || b.v != floor(b.v) || b.v > 170) { xerr(p, L"阶乘只支持 0~170 的整数"); return q_num(0); }
        double r = 1;
        for (int i = 2; i <= (int)b.v; i++) r *= i;
        b = q_num(r);
    }
    xskip(p);
    if (*p->s == L'^') {
        p->s++;
        Q e = xunary(p);
        p->pct = 0;
        return q_pow(p, b, e);
    }
    return b;
}

/* 一元正负 + 后缀百分号：15% → 0.15，并把「这是百分数」记在 p->pct */
static Q xunary(ExprParser *p) {
    xskip(p);
    if (*p->s == L'-') { p->s++; Q v = xunary(p); p->pct = 0; v.v = -v.v; return v; }
    if (*p->s == L'+') { p->s++; return xunary(p); }
    if (*p->s == L'~') {   /* v6.0：按位取反（只对整数） */
        p->s++;
        Q v = xunary(p);
        p->pct = 0;
        if (!q_req_dimless(p, L"~", v)) return q_num(0);
        if (v.v != floor(v.v)) { xerr(p, L"~ 只能用于整数"); return q_num(0); }
        return q_num((double)(~(long long)v.v));
    }
    Q v = xpower(p);
    int pct = 0;
    for (;;) {
        xskip(p);
        if (*p->s == L'%') {
            p->s++;
            if (!q_dimless(v)) { xerr(p, L"百分号只用于不带单位的数"); return q_num(0); }
            v.v /= 100.0; pct = 1;
        } else break;
    }
    p->pct = pct;
    return v;
}

static Q xterm(ExprParser *p) {
    Q v = xunary(p);
    int pct = p->pct;
    for (;;) {
        xskip(p);
        if (*p->s == L'*') {
            p->s++;
            Q f = xunary(p);
            v = q_mulq(v, f);
            pct = 0;
        } else if (*p->s == L'/') {
            p->s++;
            Q f = xunary(p);
            if (f.v == 0) { xerr(p, L"除数不能为 0"); v = q_num(0); }
            else v = q_divq(v, f);
            pct = 0;
        } else if (*p->s == L'(' || iswalpha((wint_t)*p->s) || *p->s == L'\u00b0') {
            /* 隐式乘法：2(3+4)、2pi、3sqrt(4)、2ans、10kN ✓ */
            Q f = xunary(p);
            if (!p->ok) break;
            v = q_mulq(v, f);
            pct = 0;
        } else break;
    }
    p->pct = pct;
    return v;
}

/* v6.0：位运算（& ^ | << >>，操作数须为不超 2^53 的整数） */
static int xbit_int(ExprParser *p, const wchar_t *what, Q a, long long *o) {
    if (!q_req_dimless(p, what, a)) return 0;
    if (a.v != floor(a.v) || fabs(a.v) > 9007199254740992.0) { xerr(p, L"位运算只能用于整数"); return 0; }
    *o = (long long)a.v;
    return 1;
}
static Q xshift(ExprParser *p) {
    Q v = xterm(p);
    for (;;) {
        xskip(p);
        if ((p->s[0] == L'<' && p->s[1] == L'<') || (p->s[0] == L'>' && p->s[1] == L'>')) {
            int left = p->s[0] == L'<';
            p->s += 2;
            Q r = xterm(p);
            long long a = 0, b = 0;
            if (!xbit_int(p, left ? L"<<" : L">>", v, &a) || !xbit_int(p, left ? L"<<" : L">>", r, &b)) return q_num(0);
            if (b < 0 || b > 63) { xerr(p, L"移位位数要在 0~63 之间"); return q_num(0); }
            if (left) return q_num((double)((unsigned long long)a << b));
            /* 右移：同号保持算术语义（按 64 位有符号） */
            return q_num((double)(a >> b));
        } else break;
    }
    return v;
}
static Q xband(ExprParser *p) {
    Q v = xshift(p);
    for (;;) {
        xskip(p);
        if (*p->s == L'&' && p->s[1] != L'&') {
            p->s++;
            Q r = xshift(p);
            long long a = 0, b = 0;
            if (!xbit_int(p, L"&", v, &a) || !xbit_int(p, L"&", r, &b)) return q_num(0);
            v = q_num((double)(a & b));
        } else break;
    }
    return v;
}
static Q xbor(ExprParser *p) {
    Q v = xband(p);
    for (;;) {
        xskip(p);
        if (*p->s == L'|' && p->s[1] != L'|') {
            p->s++;
            Q r = xband(p);
            long long a = 0, b = 0;
            if (!xbit_int(p, L"|", v, &a) || !xbit_int(p, L"|", r, &b)) return q_num(0);
            v = q_num((double)(a | b));
        } else break;
    }
    return v;
}
static Q xexpr(ExprParser *p) {
    Q v = xbor(p);
    for (;;) {
        xskip(p);
        if (*p->s == L'+' || *p->s == L'-') {
            wchar_t op = *p->s++;
            Q t = xterm(p);
            if (p->pct) t = q_mulq(v, t);   /* 200+10% = 200+200×0.1；200-10% 同理 */
            v = q_addsub(p, v, t, op == L'-');
        } else break;
    }
    return v;
}

/* ---- v6.0：solve(式子=目标, x) ---- */
static int q_eval_at(const wchar_t *text, const wchar_t *vn, double t, double *out, wchar_t *err, int ecap) {
    Par save[PAR_MAX];
    int sn = g_pars_n;
    if (sn > PAR_MAX - 1) sn = PAR_MAX - 1;
    memcpy(save, g_pars, sizeof(Par) * (size_t)sn);
    g_pars_n = sn;
    wcsncpy(g_pars[g_pars_n].name, vn, 19);
    g_pars[g_pars_n].name[19] = 0;
    g_pars[g_pars_n].q = q_num(t);
    g_pars_n++;
    Q r;
    int ok = eval_q(text, &r, err, ecap, NULL, NULL);
    if (ok && !q_dimless(r)) {
        /* 带单位：结果量纲无法给 x 定位，要求式子不带单位 */
        ok = 0;
        if (err && ecap) wcsncpy(err, L"solve 里的式子请用不带单位的数值", (size_t)ecap - 1);
    }
    if (ok) *out = r.v;
    memcpy(g_pars, save, sizeof(Par) * (size_t)sn);
    g_pars_n = sn;
    return ok;
}

static int solve_root(const wchar_t *eq, const wchar_t *vn, double *root, wchar_t *err, int ecap) {
    wchar_t lhs[256], rhs[256];
    /* 找顶层 '='（括号外）拆成左右两边 */
    const wchar_t *e = NULL;
    int depth = 0;
    for (const wchar_t *r = eq; *r; r++) {
        if (*r == L'(') depth++;
        else if (*r == L')' && depth > 0) depth--;
        else if ((*r == L'=' || *r == L'\uff1d') && depth == 0) { e = r; break; }
    }
    if (e) {
        int n1 = (int)(e - eq);
        if (n1 > 255) n1 = 255;
        wmemcpy(lhs, eq, (size_t)n1); lhs[n1] = 0;
        wcsncpy(rhs, e + 1, 255); rhs[255] = 0;
    } else {
        wcsncpy(lhs, eq, 255); lhs[255] = 0;
        wcscpy(rhs, L"0");
    }
    wchar_t l1[256], l2[256], e1[64], e2[64];
    /* f(t) = lhs - rhs：两边分别求值再相减（量纲须一致） */
    double ts[64];
    int nt = 0;
    for (int k = 9; k >= 0; k--) { double s = pow(10.0, k); ts[nt++] = -s; }
    ts[nt++] = 0.0;
    for (int k = 0; k <= 9; k++) ts[nt++] = pow(10.0, k);
    wchar_t er1[64] = L"";
    double fp = 0;
    int have = 0;
    double pa = 0;
    for (int i = 0; i < nt; i++) {
        double vl, vr;
        if (!q_eval_at(lhs, vn, ts[i], &vl, er1, 64)) {
            if (err && ecap) { wcsncpy(err, er1[0] ? er1 : L"solve 里的式子有误", (size_t)ecap - 1); err[ecap - 1] = 0; }
            return -1;
        }
        if (!q_eval_at(rhs, vn, ts[i], &vr, e1, 64)) {
            if (err && ecap) { wcsncpy(err, e1[0] ? e1 : L"solve 里的式子有误", (size_t)ecap - 1); err[ecap - 1] = 0; }
            return -1;
        }
        double f = vl - vr;
        if (!isfinite(f)) continue;
        if (f == 0) { *root = ts[i]; return 1; }
        if (have && ((fp < 0 && f > 0) || (fp > 0 && f < 0))) {
            double a = pa, b = ts[i];
            /* 二分法 */
            for (int it = 0; it < 200; it++) {
                double m = 0.5 * (a + b);
                double vlm, vrm;
                if (!q_eval_at(lhs, vn, m, &vlm, e2, 64) || !q_eval_at(rhs, vn, m, &vrm, e2, 64)) break;
                double fm = vlm - vrm;
                if (fm == 0) { a = b = m; break; }
                if ((fp < 0 && fm < 0) || (fp > 0 && fm > 0)) { a = m; fp = fm; }
                else b = m;
                if (fabs(b - a) <= 1e-14 * (fabs(a) > 1 ? fabs(a) : 1.0)) break;
            }
            *root = 0.5 * (a + b);
            return 1;
        }
        fp = f; pa = ts[i]; have = 1;
    }
    if (err && ecap) { wcsncpy(err, L"solve 没找到解", (size_t)ecap - 1); err[ecap - 1] = 0; }
    return -1;
}

/* 把 in 里所有 solve(式子=目标, 变量) 求出数值代进去；返回 0=没有 solve，1=已替换，-1=出错 */
static int solve_prepass(const wchar_t *in, wchar_t *out, int cap, wchar_t *err, int ecap) {
    if (!in || !wcsstr(in, L"solve") && !wcsstr(in, L"SOLVE") && !wcsstr(in, L"Solve")) return 0;
    if (g_solve_depth > 3) {
        if (err && ecap) { wcsncpy(err, L"solve 嵌套太深", (size_t)ecap - 1); err[ecap - 1] = 0; }
        return -1;
    }
    int o = 0, changed = 0;
    const wchar_t *s = in;
    while (*s) {
        /* 找 solve（不分大小写）后跟可空白再 '(' */
        const wchar_t *hit = NULL;
        for (const wchar_t *r = s; *r; r++) {
            if ((r[0] == L's' || r[0] == L'S') && r[1] && (r[1] == L'o' || r[1] == L'O') &&
                (r[2] == L'l' || r[2] == L'L') && (r[3] == L'v' || r[3] == L'V') &&
                (r[4] == L'e' || r[4] == L'E')) {
                const wchar_t *w = r + 5;
                while (*w == L' ' || *w == L'\t') w++;
                if (*w == L'(') { hit = r; break; }
            }
        }
        if (!hit) break;
        /* 拷贝 solve 之前的部分 */
        for (const wchar_t *r = s; r < hit && o < cap - 1; r++) out[o++] = *r;
        /* 找配对的 ')' */
        const wchar_t *lp = hit + 5;
        while (*lp == L' ' || *lp == L'\t') lp++;
        int depth = 0;
        const wchar_t *rp = NULL;
        for (const wchar_t *r = lp; *r; r++) {
            if (*r == L'(') depth++;
            else if (*r == L')') { depth--; if (depth == 0) { rp = r; break; } }
        }
        if (!rp) {
            if (err && ecap) { wcsncpy(err, L"solve( 的括号没闭合", (size_t)ecap - 1); err[ecap - 1] = 0; }
            return -1;
        }
        /* 参数按顶层逗号拆 */
        wchar_t arg[2][256];
        int na = 0;
        {
            const wchar_t *a0 = lp + 1;
            int d2 = 0;
            for (const wchar_t *r = a0; r <= rp; r++) {
                if (r == rp || (*r == L',' && d2 == 0)) {
                    if (na < 2) {
                        int n1 = (int)(r - a0);
                        if (n1 > 255) n1 = 255;
                        wmemcpy(arg[na], a0, (size_t)n1);
                        arg[na][n1] = 0;
                        /* trim */
                        wchar_t *p0 = arg[na];
                        while (*p0 == L' ' || *p0 == L'\t') p0++;
                        wmemmove(arg[na], p0, wcslen(p0) + 1);
                        int ln = (int)wcslen(arg[na]);
                        while (ln > 0 && (arg[na][ln - 1] == L' ' || arg[na][ln - 1] == L'\t')) arg[na][--ln] = 0;
                    }
                    na++;
                    a0 = r + 1;
                    continue;
                }
                if (*r == L'(') d2++;
                else if (*r == L')' && d2 > 0) d2--;
            }
        }
        if (na != 2 || !arg[0][0] || !arg[1][0]) {
            if (err && ecap) { wcsncpy(err, L"solve 写法：solve(0.5*x*235=11.75, x)", (size_t)ecap - 1); err[ecap - 1] = 0; }
            return -1;
        }
        wchar_t vn[24];
        int vk = 0;
        for (const wchar_t *r = arg[1]; *r && vk < 23; r++) {
            if (*r == L' ' || *r == L'\t') continue;
            if (!(iswalpha((wint_t)*r) || iswdigit((wint_t)*r) || *r == L'_')) break;
            vn[vk++] = (wchar_t)towlower((wint_t)*r);
        }
        vn[vk] = 0;
        if (!vk) {
            if (err && ecap) { wcsncpy(err, L"solve 的第二个参数要写变量名，如 x", (size_t)ecap - 1); err[ecap - 1] = 0; }
            return -1;
        }
        double root;
        g_solve_depth++;
        int sr = solve_root(arg[0], vn, &root, err, ecap);
        g_solve_depth--;
        if (sr < 0) return -1;
        if (o < cap - 60) {
            wchar_t num[64];
            swprintf(num, 64, L"%.15g", root);
            for (const wchar_t *r = num; *r && o < cap - 1; r++) out[o++] = *r;
        }
        changed = 1;
        s = rp + 1;
    }
    if (!changed) return 0;
    while (*s && o < cap - 1) out[o++] = *s++;
    out[o] = 0;
    return 1;
}

/* 返回 1=成功；失败时 err 写入可读原因。
 * 额外返回出错位置（原输入里的字符下标，-1 = 无法定位）和该 token 的长度，供底栏选中出问题的那一段。 */
static void uc_load_dict(void);
static int eval_q(const wchar_t *in, Q *out, wchar_t *err, int errcap, int *errpos, int *errlen) {
    wchar_t buf[512];
    int omap[512];
    int n = 0;
    int inlen = (int)wcslen(in);
    if (err && errcap > 0) err[0] = 0;
    if (errpos) *errpos = -1;
    if (errlen) *errlen = 0;
    uc_load_dict();   /* 单位词典：第一次用到才读，之后是空的固定开销 */
    /* v6.0：solve(...) 先把未知数解出来 */
    wchar_t sres[512];
    if (wcsstr(in, L"solve") || wcsstr(in, L"SOLVE") || wcsstr(in, L"Solve")) {
        int srsv;
        g_solve_depth++;
        srsv = solve_prepass(in, sres, 512, err, errcap);
        g_solve_depth--;
        if (srsv < 0) {
            if (errpos) { *errpos = 0; if (errlen) *errlen = inlen; }
            return 0;
        }
        if (srsv == 1) { in = sres; inlen = (int)wcslen(in); }
    }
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
        omap[n] = (int)(s - in);
        buf[n++] = c;
    }
    buf[n] = 0;
    ExprParser p;
    memset(&p, 0, sizeof(p));
    p.s = buf;
    p.ok = 1;
    Q v = xexpr(&p);
    xskip(&p);
    if (p.ok && *p.s) {
        wchar_t msg[64];
        if (*p.s == L')') wcsncpy(msg, L"括号不配对：这个 ) 前面没有对应的 (", 63);
        else swprintf(msg, 64, L"无法识别「%lc」", *p.s);
        msg[63] = 0;
        xerr(&p, msg);
    }
    if (!p.ok) {
        if (errpos) {
            int k = -1;
            if (p.errpos && p.errpos >= buf && p.errpos < buf + n) k = (int)(p.errpos - buf);
            else if (n > 0) k = n - 1;   /* 错误落在末尾（如缺右括号）：指向最后一段 */
            if (k >= 0) {
                int a = omap[k], e = a;
                /* 选中出错 token：先取该位置上的字母/数字/点/° 连成的整段 */
                int ts = k, te = k;
                if (iswalnum((wint_t)buf[k]) || buf[k] == L'.' || buf[k] == L'_' || buf[k] == L'\u00b0') {
                    while (ts > 0) {
                        wchar_t c = buf[ts - 1];
                        if (iswalnum((wint_t)c) || c == L'.' || c == L'_' || c == L'\u00b0') ts--; else break;
                    }
                    while (te + 1 < n) {
                        wchar_t c = buf[te + 1];
                        if (iswalnum((wint_t)c) || c == L'.' || c == L'_' || c == L'\u00b0') te++; else break;
                    }
                }
                a = omap[ts];
                e = omap[te] + 1;
                /* 出错位置在括号里（如 sqrt(-4) / 1/(2-2) / gcd(2.5,5)）时选整段括号 + 函数名，更直观 */
                if (n < 512) {
                    int stk[64], top = 0, bestl = -1, bestr = -1;
                    for (int i = 0; i < n; i++) {
                        if (buf[i] == L'(') {
                            if (top < 64) stk[top++] = i;
                        } else if (buf[i] == L')' && top > 0) {
                            int l = stk[--top];
                            if (l <= k && k <= i && l > bestl) { bestl = l; bestr = i; }
                        }
                    }
                    if (bestl >= 0) {
                        int ns = bestl;
                        while (ns > 0 && (iswalpha((wint_t)buf[ns - 1]) || iswdigit((wint_t)buf[ns - 1]) || buf[ns - 1] == L'_')) ns--;
                        a = omap[ns];
                        e = omap[bestr] + 1;
                    }
                }
                if (e <= a) e = a + 1;
                if (e > inlen) e = inlen;
                *errpos = a;
                if (errlen) *errlen = e - a;
            }
        }
        if (err && errcap > 0) {
            wcsncpy(err, p.err[0] ? p.err : L"算式有误", (size_t)errcap - 1);
            err[errcap - 1] = 0;
        }
        return 0;
    }
    if (!isfinite(v.v)) {
        if (err && errcap > 0) { wcsncpy(err, L"结果超出范围", (size_t)errcap - 1); err[errcap - 1] = 0; }
        if (errpos) { *errpos = 0; if (errlen) *errlen = inlen; }
        return 0;
    }
    if (v.v == 0) v.v = 0; /* 去掉 -0 */
    *out = v;
    return 1;
}

/* 老口径（纯数值）留给只关心数字的地方 */
static int eval_expression_ex(const wchar_t *in, double *out, wchar_t *err, int errcap,
                              int *errpos, int *errlen) {
    Q q;
    if (!eval_q(in, &q, err, errcap, errpos, errlen)) return 0;
    *out = q.v;
    return 1;
}

static int eval_expression(const wchar_t *in, double *out, wchar_t *err, int errcap) {
    return eval_expression_ex(in, out, err, errcap, NULL, NULL);
}

/* ---- v6.0：赋值 a=3 / 自定义函数 def f(x)=... 的识别 ---- */
static int assign_split(const wchar_t *in, wchar_t *name, int ncap, const wchar_t **rhs) {
    const wchar_t *s = in;
    while (*s == L' ' || *s == L'\t') s++;
    const wchar_t *st = s;
    if (!(iswalpha((wint_t)*s) || *s == L'_')) return 0;
    wchar_t nm[32];
    int k = 0;
    while ((iswalpha((wint_t)*s) || iswdigit((wint_t)*s) || *s == L'_') && k < 31) {
        nm[k++] = (wchar_t)towlower((wint_t)*s);
        s++;
    }
    nm[k] = 0;
    if (s == st) return 0;
    while (*s == L' ' || *s == L'\t') s++;
    if (*s != L'=') return 0;
    if (s[1] == L'=') return 0;      /* == 不是赋值 */
    if (s == st) return 0;
    /* 左边只能是一个变量名（前面没别的字符） */
    s++;
    while (*s == L' ' || *s == L'\t') s++;
    if (!*s) return 0;
    if (!wcscmp(nm, L"pi") || !wcscmp(nm, L"e") || !wcscmp(nm, L"ans")) return 0;
    if (xfn_known(nm)) return 0;
    wcsncpy(name, nm, (size_t)ncap - 1);
    name[ncap - 1] = 0;
    *rhs = s;
    return 1;
}

/* def name(p1,p2)=body；成功返回 1 */
static int def_parse(const wchar_t *in, UserFn *out) {
    const wchar_t *s = in;
    while (*s == L' ' || *s == L'\t') s++;
    if (!((s[0] == L'd' || s[0] == L'D') && (s[1] == L'e' || s[1] == L'E') && (s[2] == L'f' || s[2] == L'F'))) return 0;
    s += 3;
    if (*s != L' ' && *s != L'\t') return 0;
    while (*s == L' ' || *s == L'\t') s++;
    memset(out, 0, sizeof(*out));
    int k = 0;
    while ((iswalpha((wint_t)*s) || iswdigit((wint_t)*s) || *s == L'_') && k < 19) {
        out->name[k++] = (wchar_t)towlower((wint_t)*s);
        s++;
    }
    out->name[k] = 0;
    if (!k) return 0;
    while (*s == L' ' || *s == L'\t') s++;
    if (*s != L'(') return 0;
    s++;
    while (*s && *s != L')') {
        while (*s == L' ' || *s == L'\t') s++;
        if (*s == L',') { s++; continue; }
        int pk = 0;
        while ((iswalpha((wint_t)*s) || iswdigit((wint_t)*s) || *s == L'_') && pk < 15) {
            out->par[out->np][pk++] = (wchar_t)towlower((wint_t)*s);
            s++;
        }
        out->par[out->np][pk] = 0;
        if (!pk) return 0;
        if (out->np >= DEF_NP) return 0;
        out->np++;
        while (*s == L' ' || *s == L'\t') s++;
        if (*s == L',') { s++; continue; }
        if (*s != L')') return 0;
    }
    if (*s != L')') return 0;
    s++;
    while (*s == L' ' || *s == L'\t') s++;
    if (*s != L'=') return 0;
    s++;
    while (*s == L' ' || *s == L'\t') s++;
    if (!*s) return 0;
    wcsncpy(out->body, s, 219);
    out->body[219] = 0;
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
    wcsncpy(g_exe_dir, dir, MAX_PATH * 2 - 1);
    g_exe_dir[MAX_PATH * 2 - 1] = 0;
    swprintf(g_dict_path, MAX_PATH * 2 + 32, L"%lsunitconv.json", g_exe_dir);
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
static ULONG STDMETHODCALLTYPE env_rel(struct EnvHandler *s) {
    ULONG r = (ULONG)--s->refs;
    if (r == 0) free(s);   /* 我们自己持有的引用在 ensure_webview 里丢掉；运行时用完回调对象 Release 到 0 时释放内存 */
    return r;
}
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
static ULONG STDMETHODCALLTYPE ctrl_rel(struct CtrlHandler *s) {
    ULONG r = (ULONG)--s->refs;
    if (r == 0) free(s);
    return r;
}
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
    g_page_ready = 0;
    if (g_ctrl2) { g_ctrl2->lpVtbl->Release(g_ctrl2); g_ctrl2 = NULL; }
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

/* ---------- 最近打开：注册表 Recent（路径按 \n 分隔，首项最新）---------- */
static void recent_push_page(void) {
    const size_t cap = RECENT_MAX * (MAX_PATH * 4 + 16) + 128;
    wchar_t *js = (wchar_t *)malloc(cap * sizeof(wchar_t));
    if (!js) return;
    size_t o = (size_t)swprintf(js, cap, L"window.__setRecent && window.__setRecent([");
    for (int i = 0; i < g_recent_n && o + MAX_PATH * 4 + 8 < cap; i++) {
        if (i) js[o++] = L',';
        js[o++] = L'"';
        for (const wchar_t *p = g_recent[i]; *p && o + 8 < cap; p++) {
            if (*p == L'\\' || *p == L'"') { js[o++] = L'\\'; js[o++] = *p; }
            else if (*p == L'\n' || *p == L'\r') continue;
            else js[o++] = *p;
        }
        js[o++] = L'"';
    }
    js[o] = 0;
    wcscat(js, L"])");
    webview_exec(js);
    free(js);
}

static void recent_store(void) {
    HKEY k;
    if (RegCreateKeyExW(HKEY_CURRENT_USER, CFG_KEY, 0, NULL, 0, KEY_WRITE, NULL, &k, NULL) != ERROR_SUCCESS) return;
    wchar_t buf[RECENT_MAX * (MAX_PATH * 2 + 2) + 16];
    buf[0] = 0;
    for (int i = 0; i < g_recent_n; i++) {
        if (i) wcscat(buf, L"\n");
        wcscat(buf, g_recent[i]);
    }
    RegSetValueExW(k, L"Recent", 0, REG_SZ, (const BYTE *)buf, (DWORD)((wcslen(buf) + 1) * sizeof(wchar_t)));
    RegCloseKey(k);
}

static void recent_load(void) {
    HKEY k;
    g_recent_n = 0;
    if (RegOpenKeyExW(HKEY_CURRENT_USER, CFG_KEY, 0, KEY_READ, &k) != ERROR_SUCCESS) return;
    wchar_t buf[RECENT_MAX * (MAX_PATH * 2 + 2) + 16];
    DWORD sz = sizeof(buf), ty = 0;
    if (RegQueryValueExW(k, L"Recent", NULL, &ty, (BYTE *)buf, &sz) == ERROR_SUCCESS && ty == REG_SZ) {
        buf[(sizeof(buf) / sizeof(wchar_t)) - 1] = 0;
        wchar_t *p = buf;
        while (*p && g_recent_n < RECENT_MAX) {
            wchar_t *nl = wcschr(p, L'\n');
            if (nl) *nl = 0;
            if (*p) {
                wcsncpy(g_recent[g_recent_n], p, MAX_PATH * 2 - 1);
                g_recent[g_recent_n][MAX_PATH * 2 - 1] = 0;
                g_recent_n++;
            }
            if (!nl) break;
            p = nl + 1;
        }
    }
    RegCloseKey(k);
}

static void recent_add(const wchar_t *path) {
    if (!path || !*path) return;
    int hit = -1;
    for (int i = 0; i < g_recent_n; i++) {
        if (!_wcsicmp(g_recent[i], path)) { hit = i; break; }
    }
    int pos;
    if (hit < 0) {
        pos = (g_recent_n < RECENT_MAX) ? g_recent_n++ : RECENT_MAX - 1;
    } else {
        pos = hit;
    }
    for (int i = pos; i > 0; i--) {
        wcsncpy(g_recent[i], g_recent[i - 1], MAX_PATH * 2 - 1);
        g_recent[i][MAX_PATH * 2 - 1] = 0;
    }
    wcsncpy(g_recent[0], path, MAX_PATH * 2 - 1);
    g_recent[0][MAX_PATH * 2 - 1] = 0;
    recent_store();
    recent_push_page();
}

/* ---------- 覆盖保存前的旧版备份：xxx.xlsx → xxx.bak.xlsx ---------- */
static void make_backup(const wchar_t *file, wchar_t *out, size_t capchars) {
    out[0] = 0;
    DWORD attr = GetFileAttributesW(file);
    if (attr == INVALID_FILE_ATTRIBUTES || (attr & FILE_ATTRIBUTE_DIRECTORY)) return;
    wchar_t bak[MAX_PATH * 2 + 16];
    const wchar_t *dot = wcsrchr(file, L'.');
    const wchar_t *slash = wcsrchr(file, L'\\');
    if (dot && (!slash || dot > slash) && (dot - file) < MAX_PATH * 2) {
        swprintf(bak, MAX_PATH * 2 + 16, L"%.*ls.bak%ls", (int)(dot - file), file, dot);
    } else {
        swprintf(bak, MAX_PATH * 2 + 16, L"%ls.bak", file);
    }
    if (!CopyFileW(file, bak, FALSE)) return;
    const wchar_t *bb = bak;
    for (const wchar_t *p = bak; *p; p++) if (*p == L'\\' || *p == L'/') bb = p + 1;
    wcsncpy(out, bb, capchars - 1);
    out[capchars - 1] = 0;
}

/* 保存失败的常见原因 → 可读提示 */
static void save_err_text(DWORD e, wchar_t *out, size_t capchars) {
    if (e == ERROR_SHARING_VIOLATION || e == ERROR_LOCK_VIOLATION)
        swprintf(out, capchars, L"文件正被其他程序占用，可能正被 Excel/WPS 打开，请关闭后重试");
    else if (e == ERROR_ACCESS_DENIED)
        swprintf(out, capchars, L"没有写入权限，或文件是只读的");
    else if (e == ERROR_DISK_FULL || e == ERROR_HANDLE_DISK_FULL)
        swprintf(out, capchars, L"磁盘空间不足");
    else if (e == ERROR_PATH_NOT_FOUND || e == ERROR_FILE_NOT_FOUND)
        swprintf(out, capchars, L"目录不存在或已被删除");
    else
        swprintf(out, capchars, L"写入失败（错误码 %lu）", (unsigned long)e);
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

    int kind = g_pend_kind;   /* v6.3：0 xlsx / 1 csv / 2 md / 3 txt */
    const wchar_t *defname = kind == 1 ? L"计算表.csv" : kind == 2 ? L"草稿纸.md" : kind == 3 ? L"变量与函数.txt" : L"计算表.xlsx";
    const wchar_t *filter = kind == 1 ? L"CSV 文本 (*.csv)\0*.csv\0所有文件 (*.*)\0*.*\0"
                          : kind == 2 ? L"Markdown (*.md)\0*.md\0所有文件 (*.*)\0*.*\0"
                          : kind == 3 ? L"文本文件 (*.txt)\0*.txt\0所有文件 (*.*)\0*.*\0"
                          : L"Excel 工作簿 (*.xlsx)\0*.xlsx\0所有文件 (*.*)\0*.*\0";
    const wchar_t *defext = kind == 1 ? L"csv" : kind == 2 ? L"md" : kind == 3 ? L"txt" : L"xlsx";
    const wchar_t *dtitle = kind == 1 ? L"导出 CSV 文件" : kind == 2 ? L"导出 Markdown 文件" : kind == 3 ? L"导出文本文件" : L"保存为 Excel 文件";
    const wchar_t *ktag = kind == 1 ? L"csv" : kind == 2 ? L"md" : kind == 3 ? L"txt" : L"xlsx";
    wchar_t file[MAX_PATH * 2];
    wcsncpy(file, g_pend_name[0] ? g_pend_name : defname, MAX_PATH * 2 - 1);
    file[MAX_PATH * 2 - 1] = 0;

    OPENFILENAMEW ofn;
    memset(&ofn, 0, sizeof(ofn));
    ofn.lStructSize = sizeof(ofn);
    ofn.hwndOwner = g_panel ? g_panel : NULL;
    ofn.lpstrFilter = filter;
    ofn.lpstrFile = file;
    ofn.nMaxFile = MAX_PATH * 2;
    ofn.lpstrDefExt = defext;
    ofn.lpstrTitle = dtitle;
    ofn.lpstrInitialDir = g_last_dir[0] ? g_last_dir : NULL;
    ofn.Flags = OFN_OVERWRITEPROMPT | OFN_PATHMUSTEXIST | OFN_NOCHANGEDIR | OFN_EXPLORER;
    if (!GetSaveFileNameW(&ofn)) {
        free(bytes);
        save_feedback(0, L"已取消保存");
        return;
    }

    /* 覆盖已有文件前先留一份旧版备份（xxx.xlsx → xxx.bak.xlsx） */
    wchar_t bakname[600];
    make_backup(file, bakname, 600);

    int ok = 0;
    DWORD err = 0;
    HANDLE f = CreateFileW(file, GENERIC_WRITE, 0, NULL, CREATE_ALWAYS,
                           FILE_ATTRIBUTE_NORMAL, NULL);
    if (f != INVALID_HANDLE_VALUE) {
        DWORD written = 0;
        if (WriteFile(f, bytes, (DWORD)len, &written, NULL) && written == (DWORD)len) ok = 1;
        else err = GetLastError();
        CloseHandle(f);
    } else {
        err = GetLastError();
    }
    free(bytes);
    wchar_t msg[900];
    {
        wchar_t dirbuf[MAX_PATH * 2];
        wcsncpy(dirbuf, file, MAX_PATH * 2 - 1);
        dirbuf[MAX_PATH * 2 - 1] = 0;
        wchar_t *sl = wcsrchr(dirbuf, L'\\');
        if (sl) { *sl = 0; wcsncpy(g_last_dir, dirbuf, MAX_PATH * 2 - 1); g_last_dir[MAX_PATH * 2 - 1] = 0; }
    }
    if (ok) {
        if (bakname[0]) swprintf(msg, 900, L"已保存：%ls（旧版已备份为 %ls）", file, bakname);
        else swprintf(msg, 900, L"已保存：%ls", file);
        recent_add(file);
    } else {
        wchar_t errbuf[200];
        save_err_text(err, errbuf, 200);
        swprintf(msg, 900, L"保存失败：%ls（%ls）", errbuf, file);
    }
    if (ok) diag_log(L"保存成功(%ls)：%ls", ktag, file);
    else diag_log(L"保存失败(err=%lu)：%ls", (unsigned long)err, file);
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

/* 读取文件 → base64 → 交给页面解析；via_page=1 时走 __hostOpenPath（页面先确认替换当前内容） */
static void do_open_path(const wchar_t *file, int via_page) {
    if (!g_webview || !file || !*file) return;
    {
        wchar_t dirbuf[MAX_PATH * 2];
        wcsncpy(dirbuf, file, MAX_PATH * 2 - 1);
        dirbuf[MAX_PATH * 2 - 1] = 0;
        wchar_t *sl = wcsrchr(dirbuf, L'\\');
        if (sl) { *sl = 0; wcsncpy(g_last_dir, dirbuf, MAX_PATH * 2 - 1); g_last_dir[MAX_PATH * 2 - 1] = 0; }
    }

    HANDLE f = CreateFileW(file, GENERIC_READ, FILE_SHARE_READ | FILE_SHARE_WRITE, NULL, OPEN_EXISTING,
                           FILE_ATTRIBUTE_NORMAL, NULL);
    if (f == INVALID_HANDLE_VALUE) {
        diag_log(L"打开失败（无法读取，err=%lu）：%ls", (unsigned long)GetLastError(), file);
        open_feedback(0, L"无法读取文件（可能被占用、无权限或已删除）");
        return;
    }
    LARGE_INTEGER sz;
    if (!GetFileSizeEx(f, &sz) || sz.QuadPart <= 0 || sz.QuadPart > 20LL * 1024 * 1024) {
        CloseHandle(f);
        diag_log(L"打开失败（文件为空或过大）：%ls", file);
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
    /* 优先走宿主→页面的 WebMessage（页面在 message 监听里分发）：base64 不再拼成一段 JS 源码，
       省掉 V8 按脚本解析几千万字符的开销和一份同尺寸的脚本拷贝。
       消息格式：open|<via_page 0/1>|<文件名>|<base64>（Windows 文件名不含 '|'，base64 也不含）。 */
    int sent = 0;
    {
        size_t mcap = o + wcslen(base) + 16;
        wchar_t *wm = (wchar_t *)malloc(mcap * sizeof(wchar_t));
        if (wm) {
            swprintf(wm, mcap, L"open|%d|%ls|%ls", via_page ? 1 : 0, base, b64);
            if (g_webview && SUCCEEDED(g_webview->lpVtbl->PostWebMessageAsString(g_webview, wm))) sent = 1;
            free(wm);
        }
    }
    diag_log(L"打开文件(%ls)：%ls", sent ? L"就绪" : L"退路脚本", file);
    if (!sent) {
        /* 退路：老写法（直接 ExecuteScript 一段脚本）。缓冲按实际长度算，避免文件名很长时越界。 */
        wchar_t escn[600];
        js_escape(base, escn, 600);
        size_t jslen = o + wcslen(escn) + 64;
        wchar_t *js = (wchar_t *)malloc((jslen + 1) * sizeof(wchar_t));
        if (!js) {
            free(b64);
            open_feedback(0, L"内存不足");
            return;
        }
        swprintf(js, jslen, via_page ? L"window.__hostOpenPath && window.__hostOpenPath(\"%ls\",\""
                                     : L"window.__loadWorkbook && window.__loadWorkbook(\"%ls\",\"", escn);
        wcscat(js, b64);
        wcscat(js, L"\")");
        webview_exec(js);
        free(js);
    }
    free(b64);
    recent_add(file);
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
    ofn.lpstrInitialDir = g_last_dir[0] ? g_last_dir : NULL;
    ofn.Flags = OFN_FILEMUSTEXIST | OFN_PATHMUSTEXIST | OFN_NOCHANGEDIR | OFN_EXPLORER;
    if (!GetOpenFileNameW(&ofn)) {
        open_feedback(0, L"已取消打开");
        return;
    }
    do_open_path(file, 0);
}

static void pin_push_page(void) {
    webview_exec(g_pinned ? L"window.__setPinned && window.__setPinned(1)"
                          : L"window.__setPinned && window.__setPinned(0)");
}

/* ---------- 单位换算词典：读 exe 同目录 unitconv.json → base64 发给页面 ---------- */
static wchar_t *bytes_to_b64(const unsigned char *buf, DWORD n) {
    static const wchar_t T[] = L"ABCDEFGHIJKLMNOPQRSTUVWXYZabcdefghijklmnopqrstuvwxyz0123456789+/";
    size_t blen = ((size_t)(n + 2) / 3) * 4;
    wchar_t *b64 = (wchar_t *)malloc((blen + 1) * sizeof(wchar_t));
    if (!b64) return NULL;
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
    return b64;
}

static void dict_send(void) {
    HANDLE f = CreateFileW(g_dict_path, GENERIC_READ, FILE_SHARE_READ | FILE_SHARE_WRITE, NULL,
                           OPEN_EXISTING, FILE_ATTRIBUTE_NORMAL, NULL);
    if (f == INVALID_HANDLE_VALUE) {
        webview_exec(L"window.__ucDict && window.__ucDict('missing','')");
        return;
    }
    LARGE_INTEGER sz;
    if (!GetFileSizeEx(f, &sz) || sz.QuadPart < 0 || sz.QuadPart > 2LL * 1024 * 1024) {
        CloseHandle(f);
        webview_exec(L"window.__ucDict && window.__ucDict('error','')");
        return;
    }
    DWORD n = (DWORD)sz.QuadPart;
    unsigned char *buf = (unsigned char *)malloc(n + 1);
    DWORD got = 0;
    int ok = buf && ReadFile(f, buf, n, &got, NULL) && got == n;
    CloseHandle(f);
    if (!ok) {
        free(buf);
        webview_exec(L"window.__ucDict && window.__ucDict('error','')");
        return;
    }
    wchar_t *b64 = bytes_to_b64(buf, n);
    free(buf);
    if (!b64) {
        webview_exec(L"window.__ucDict && window.__ucDict('error','')");
        return;
    }
    size_t jslen = wcslen(b64) + 96;
    wchar_t *js = (wchar_t *)malloc((jslen + 1) * sizeof(wchar_t));
    if (js) {
        swprintf(js, jslen, L"window.__ucDict && window.__ucDict('ok','%ls')", b64);
        webview_exec(js);
        free(js);
    }
    free(b64);
}

/* ==================== 自动更新 ==================== */
/* 版本号：发版时同时改这里、page <title> 与顶栏 title */
#define APP_VERSION L"6.3"
/* 更新源地址由构建时注入（私有发布构建用 -DAPP_UPDATE_URL=L"https://..."），
   开源源码不内置任何站点地址；未注入时自动更新功能静默关闭。 */
#ifndef APP_UPDATE_URL
#define APP_UPDATE_URL L""
#endif
#define UPD_LATEST_URL APP_UPDATE_URL
#define UPD_TMP_NAME L"ExcelCalcUpd"

static void show_panel(void);

/* v5.23：更新内容改为累加——宿主把当前版本号作为 ?from= 附带查询，
   服务器返回“当前版本之后到最新”所有版本的更新内容（每版一个 vX.Y 标题行）。
   按从 5.6 起全部历史算约 2500 字，8192 留足余量、保证整段显示不截断。 */
#define UPD_NOTES_MAX 8192
/* v5.31：更新包验签公钥（RSA-2048，PKCS#1 v1.5 + SHA-256）。
   私钥只在发布者本机，服务器只存每个包的签名；有了这把公钥，
   就算更新服务器被入侵、无法拿出对应私钥签出的包，客户端也不会安装。
   仅用于验证官方更新包，不涉及任何秘密。 */
#ifndef APP_UPD_PUBKEY_MOD
#define APP_UPD_PUBKEY_MOD L"c04d8ea0ec57bf0c1e10648036c38f999603b82ab81349588131c843494882db" \
    L"55424b4a68228d284a59d19cf9196f6452fd137ae6fe2b520ee92d189d202d13" \
    L"7c6197542bb1b6cee06817721343cc0cd44b1c21dafd882d6b004e258385b1b9" \
    L"5143ee384d365c162c8c9372bc6167bd92f317f9cf9d5536af1dad1fe37ae2b5" \
    L"548d3daeb83b02d4e61df26ce2b6ddaaf7978ad695b82262b6d44ad6f933b71e" \
    L"3614e7cde3bcd8472724aa00577a50a593e104a13226396a46d0e173a3d62824" \
    L"b2e1c1420e9a941c16e3dfaa8268ebe4d71daa49e38a00193bc8fe372681e978" \
    L"e8b6410f8581deee7a36ad4e0b0f55c1b0ceaad141f46438c03a75cc3230a4cb"
#endif
#ifndef APP_UPD_PUBKEY_EXP
#define APP_UPD_PUBKEY_EXP L"010001"
#endif
#define UPD_SIG_HEX_LEN 512
typedef struct {
    wchar_t ver[32];
    wchar_t url[1024];
    wchar_t sha[80];
    wchar_t sig[UPD_SIG_HEX_LEN + 8];   /* v5.31：安装包签名（/latest 的 sig=，512 位 hex） */
    wchar_t notes[UPD_NOTES_MAX];   /* v5.9：更新内容（来自 /latest 的 notes_b64；v5.23 起为跨版本累加） */
} UpdInfo;
static UpdInfo g_upd;
static int g_upd_have = 0;
static int g_upd_busy = 0;
static wchar_t g_upd_err[256];
static int g_upd_show_on = 0;
static wchar_t g_upd_st[32], g_upd_sa[200], g_upd_sb[100], g_upd_notes[UPD_NOTES_MAX];

static void upd_copy(wchar_t *dst, size_t cap, const wchar_t *src) {
    if (!cap) return;
    size_t i = 0;
    if (src) for (; src[i] && i + 1 < cap; i++) dst[i] = src[i];
    dst[i] = 0;
}

static void js_esc_w(const wchar_t *src, wchar_t *dst, size_t cap) {
    size_t o = 0;
    if (!cap) return;
    for (const wchar_t *p = src ? src : L""; *p && o + 8 < cap; p++) {
        wchar_t c = *p;
        if (c == L'\\' || c == L'\'' || c == L'"') { dst[o++] = L'\\'; dst[o++] = c; }
        else if (c == L'\n') { dst[o++] = L'\\'; dst[o++] = L'n'; }
        else if (c == L'\r') { dst[o++] = L'\\'; dst[o++] = L'r'; }
        else if (c == L'\t') { dst[o++] = L'\\'; dst[o++] = L't'; }
        else if (c == L'<' || c == L'>') {
            dst[o++] = L'\\'; dst[o++] = L'u'; dst[o++] = L'0'; dst[o++] = L'0';
            dst[o++] = (c == L'<') ? L'3' : L'3';
            dst[o++] = (c == L'<') ? L'c' : L'e';
        }
        else if (c >= 0x20) dst[o++] = c;
    }
    dst[o] = 0;
}

static void upd_push(const wchar_t *st, const wchar_t *a, const wchar_t *b) {
    /* v5.26：只有“可重放”的状态才存下来（面板闲置释放 WebView 后重开时重显）；
       latest / error / checking 属于一次性提示，推完就清掉，重开面板不再重放。 */
    int replay = !wcscmp(st, L"available") || !wcscmp(st, L"downloading") || !wcscmp(st, L"extracting");
    if (replay) {
        upd_copy(g_upd_st, 32, st);
        upd_copy(g_upd_sa, 200, a ? a : L"");
        upd_copy(g_upd_sb, 100, b ? b : L"");
        g_upd_show_on = 1;
    } else {
        g_upd_show_on = 0;
    }
    static wchar_t ea[512], eb[512], ec[UPD_NOTES_MAX * 6 + 16], js[UPD_NOTES_MAX * 6 + 1024];
    js_esc_w(a ? a : L"", ea, 512);
    js_esc_w(b ? b : L"", eb, 512);
    js_esc_w(!wcscmp(st, L"available") ? g_upd_notes : L"", ec, UPD_NOTES_MAX * 6 + 16);
    swprintf(js, UPD_NOTES_MAX * 6 + 1024, L"window.__upd && window.__upd('%ls','%ls','%ls','%ls')", st, ea, eb, ec);
    webview_exec(js);
}

static void upd_push_stored(void) {
    if (!g_upd_show_on) return;
    wchar_t st[32], a[200], b[100];
    upd_copy(st, 32, g_upd_st);
    upd_copy(a, 200, g_upd_sa);
    upd_copy(b, 100, g_upd_sb);
    upd_push(st, a, b);
}


/* ==== DIAG LOGGING (START) ==== */
/* v5.26 诊断：本地日志（%LOCALAPPDATA%\ExcelCalc\logs）、崩溃转储与上报（用户同意后才发）
   - 日志 ExcelCalc.log：滚动保留 3 份（.log/.1/.2），每份 512KB 上限
   - 崩溃：SetUnhandledExceptionFilter → crash-last.dmp（MiniDumpNormal，不含内存内容）+ crash-last.txt
   - 上报：POST 到更新地址的 /error 端点（由 APP_UPDATE_URL 推导；未注入更新地址则不发送）
   - 「上次是否正常退出」用 running.flag 判定：启动时存在即上次异常退出，询问后删除 */
#define DIAG_LOG_MAX   (512 * 1024)
#define DIAG_TAIL_MAX  (48 * 1024)
#define DIAG_ROT       2

static wchar_t g_diag_dir[MAX_PATH + 80];
static wchar_t g_diag_log[MAX_PATH + 96];
static wchar_t g_diag_flag[MAX_PATH + 96];
static wchar_t g_diag_ctxt[MAX_PATH + 96];
static wchar_t g_diag_cdmp[MAX_PATH + 96];
static int g_diag_ok = 0;
static int g_diag_prev_abnormal = 0;
static volatile LONG g_diag_sending = 0;
static CRITICAL_SECTION g_diag_cs;

static void diag_ts(wchar_t *out, int cap) {
    SYSTEMTIME st;
    GetLocalTime(&st);
    swprintf(out, (size_t)cap, L"%04d-%02d-%02d %02d:%02d:%02d.%03d",
             st.wYear, st.wMonth, st.wDay, st.wHour, st.wMinute, st.wSecond, st.wMilliseconds);
}

static void diag_rotate(void) {
    wchar_t a[MAX_PATH + 112], b[MAX_PATH + 112];
    swprintf(a, MAX_PATH + 112, L"%ls.%d", g_diag_log, DIAG_ROT);
    DeleteFileW(a);
    for (int i = DIAG_ROT - 1; i >= 1; i--) {
        swprintf(a, MAX_PATH + 112, L"%ls.%d", g_diag_log, i);
        swprintf(b, MAX_PATH + 112, L"%ls.%d", g_diag_log, i + 1);
        MoveFileExW(a, b, MOVEFILE_REPLACE_EXISTING);
    }
    swprintf(b, MAX_PATH + 112, L"%ls.1", g_diag_log);
    MoveFileExW(g_diag_log, b, MOVEFILE_REPLACE_EXISTING);
}

/* 原始追加（不拿锁、不分配内存：崩溃处理器里也能调用） */
static void diag_append_raw(const wchar_t *text) {
    if (!g_diag_ok || !g_diag_log[0] || !text) return;
    HANDLE f = CreateFileW(g_diag_log, FILE_APPEND_DATA, FILE_SHARE_READ | FILE_SHARE_WRITE,
                           NULL, OPEN_ALWAYS, FILE_ATTRIBUTE_NORMAL, NULL);
    if (f == INVALID_HANDLE_VALUE) return;
    LARGE_INTEGER sz;
    sz.QuadPart = 0;
    int need_bom = 0;
    if (GetFileSizeEx(f, &sz)) {
        if (sz.QuadPart > DIAG_LOG_MAX) {
            CloseHandle(f);
            diag_rotate();
            f = CreateFileW(g_diag_log, FILE_APPEND_DATA, FILE_SHARE_READ | FILE_SHARE_WRITE,
                            NULL, OPEN_ALWAYS, FILE_ATTRIBUTE_NORMAL, NULL);
            if (f == INVALID_HANDLE_VALUE) return;
            need_bom = 1;
        } else if (sz.QuadPart == 0) {
            need_bom = 1;
        }
    }
    if (need_bom) { DWORD w; WriteFile(f, "\xEF\xBB\xBF", 3, &w, NULL); }
    char u[8192];
    int m = WideCharToMultiByte(CP_UTF8, 0, text, -1, u, (int)sizeof(u), NULL, NULL);
    if (m > 1) { DWORD w; WriteFile(f, u, (DWORD)(m - 1), &w, NULL); }
    CloseHandle(f);
}

static void diag_write(const wchar_t *line) {
    if (!g_diag_ok) return;
    EnterCriticalSection(&g_diag_cs);
    diag_append_raw(line);
    LeaveCriticalSection(&g_diag_cs);
}

static void diag_log(const wchar_t *fmt, ...) {
    if (!g_diag_ok) return;
    wchar_t msg[2048], line[2140], ts[48];
    va_list ap;
    va_start(ap, fmt);
    vswprintf(msg, 2048, fmt, ap);
    va_end(ap);
    msg[2047] = 0;
    diag_ts(ts, 48);
    swprintf(line, 2140, L"%ls %ls\r\n", ts, msg);
    diag_write(line);
}

/* v5.29：--diag-winrust 专用日志（独立文件 winrust-diag.log，不污染普通诊断日志）。
 * 每轮记录：读到的 WinRust 设置、调色来源、检测到的条带 rect / 空白段 / 选用位置。 */
static wchar_t g_wr_diag_path[MAX_PATH + 112];
static void wr_diag(const wchar_t *fmt, ...) {
    wchar_t msg[1024], line[1120], ts[48];
    char u[4096];
    va_list ap;
    HANDLE f;
    int m;
    if (!g_wr_diag_on || !g_diag_ok || !g_diag_dir[0]) return;
    va_start(ap, fmt);
    vswprintf(msg, 1024, fmt, ap);
    va_end(ap);
    msg[1023] = 0;
    diag_ts(ts, 48);
    swprintf(line, 1120, L"%ls %ls\r\n", ts, msg);
    if (!g_wr_diag_path[0]) swprintf(g_wr_diag_path, MAX_PATH + 112, L"%ls\\winrust-diag.log", g_diag_dir);
    f = CreateFileW(g_wr_diag_path, FILE_APPEND_DATA, FILE_SHARE_READ | FILE_SHARE_WRITE, NULL,
                    OPEN_ALWAYS, FILE_ATTRIBUTE_NORMAL, NULL);
    if (f == INVALID_HANDLE_VALUE) return;
    {
        LARGE_INTEGER sz;
        sz.QuadPart = 0;
        if (GetFileSizeEx(f, &sz) && sz.QuadPart == 0) {
            DWORD w;
            WriteFile(f, "\xEF\xBB\xBF", 3, &w, NULL);
        }
    }
    m = WideCharToMultiByte(CP_UTF8, 0, line, -1, u, (int)sizeof(u), NULL, NULL);
    if (m > 1) {
        DWORD w;
        WriteFile(f, u, (DWORD)(m - 1), &w, NULL);
    }
    CloseHandle(f);
}

static LONG WINAPI diag_crash_filter(EXCEPTION_POINTERS *ep) {
    wchar_t ts[48], line[512];
    char info[1024];
    diag_ts(ts, 48);
    DWORD code = (ep && ep->ExceptionRecord) ? ep->ExceptionRecord->ExceptionCode : 0;
    void *addr = (ep && ep->ExceptionRecord) ? ep->ExceptionRecord->ExceptionAddress : NULL;
    swprintf(line, 512, L"%ls 崩溃：异常码 0x%08lX 地址 %p（本机已保存 crash-last.dmp）\r\n",
             ts, (unsigned long)code, addr);
    diag_append_raw(line);
    if (!g_diag_ok) return EXCEPTION_EXECUTE_HANDLER;
    int dmp_ok = 0;
    HANDLE f = CreateFileW(g_diag_cdmp, GENERIC_WRITE, 0, NULL, CREATE_ALWAYS, FILE_ATTRIBUTE_NORMAL, NULL);
    if (f != INVALID_HANDLE_VALUE) {
        MINIDUMP_EXCEPTION_INFORMATION mei;
        memset(&mei, 0, sizeof(mei));
        mei.ThreadId = GetCurrentThreadId();
        mei.ExceptionPointers = ep;
        mei.ClientPointers = FALSE;
        if (MiniDumpWriteDump(GetCurrentProcess(), GetCurrentProcessId(), f, MiniDumpNormal,
                              ep ? &mei : NULL, NULL, NULL)) dmp_ok = 1;
        CloseHandle(f);
    }
    HANDLE c = CreateFileW(g_diag_ctxt, GENERIC_WRITE, 0, NULL, CREATE_ALWAYS, FILE_ATTRIBUTE_NORMAL, NULL);
    if (c != INVALID_HANDLE_VALUE) {
        int L = _snprintf(info, sizeof(info),
                          "time=%ls\r\nversion=%ls\r\ncode=0x%08lX\r\naddr=%p\r\ndump=%s\r\n",
                          ts, APP_VERSION, (unsigned long)code, addr, dmp_ok ? "crash-last.dmp" : "(failed)");
        if (L > 0) { DWORD w; WriteFile(c, info, (DWORD)L, &w, NULL); }
        CloseHandle(c);
    }
    return EXCEPTION_EXECUTE_HANDLER;
}

/* 由 APP_UPDATE_URL 推导上报地址：.../latest → .../error（开源源码不内置站点地址） */
static void diag_error_url(wchar_t *out, int cap) {
    out[0] = 0;
    const wchar_t *base = APP_UPDATE_URL;
    if (!base || !base[0]) return;
    wcsncpy(out, base, (size_t)cap - 1);
    out[cap - 1] = 0;
    int n = (int)wcslen(out);
    if (n > 6 && !wcscmp(out + n - 6, L"latest")) wcscpy(out + n - 6, L"error");
    else out[0] = 0;
}

/* 转成 JSON 字符串转义后的 UTF-8（malloc 返回，调用方 free） */
static char *diag_jesc(const wchar_t *s) {
    if (!s) s = L"";
    int wl = (int)wcslen(s);
    int un = WideCharToMultiByte(CP_UTF8, 0, s, wl, NULL, 0, NULL, NULL);
    if (un < 0) un = 0;
    char *raw = (char *)malloc((size_t)un + 1);
    char *out = (char *)malloc((size_t)un * 6 + 1);
    if (!raw || !out) { free(raw); free(out); return NULL; }
    WideCharToMultiByte(CP_UTF8, 0, s, wl, raw, un, NULL, NULL);
    raw[un] = 0;
    size_t o = 0;
    for (int i = 0; i < un; i++) {
        unsigned char c = (unsigned char)raw[i];
        if (c == '"' || c == '\\') { out[o++] = '\\'; out[o++] = (char)c; }
        else if (c == '\n') { out[o++] = '\\'; out[o++] = 'n'; }
        else if (c == '\r') { out[o++] = '\\'; out[o++] = 'r'; }
        else if (c == '\t') { out[o++] = '\\'; out[o++] = 't'; }
        else if (c < 0x20) { o += (size_t)snprintf(out + o, 7, "\\u%04x", (unsigned)c); }
        else out[o++] = (char)c;
    }
    out[o] = 0;
    free(raw);
    return out;
}

/* 读取日志尾部（最多 DIAG_TAIL_MAX 字节，从行边界开始）：返回 malloc 的宽串 */
static wchar_t *diag_read_tail(void) {
    HANDLE f = CreateFileW(g_diag_log, GENERIC_READ, FILE_SHARE_READ | FILE_SHARE_WRITE | FILE_SHARE_DELETE,
                           NULL, OPEN_EXISTING, FILE_ATTRIBUTE_NORMAL, NULL);
    if (f == INVALID_HANDLE_VALUE) return NULL;
    LARGE_INTEGER sz;
    sz.QuadPart = 0;
    if (!GetFileSizeEx(f, &sz) || sz.QuadPart <= 0) { CloseHandle(f); return NULL; }
    long long start = sz.QuadPart > DIAG_TAIL_MAX ? sz.QuadPart - DIAG_TAIL_MAX : 0;
    LARGE_INTEGER li;
    li.QuadPart = start;
    SetFilePointerEx(f, li, NULL, FILE_BEGIN);
    DWORD n = (DWORD)(sz.QuadPart - start);
    char *buf = (char *)malloc((size_t)n + 1);
    DWORD got = 0;
    if (!buf || !ReadFile(f, buf, n, &got, NULL)) { free(buf); CloseHandle(f); return NULL; }
    CloseHandle(f);
    buf[got] = 0;
    DWORD off = 0;
    if (start > 0) {  /* 跳过半个 UTF-8 字符/半行：从第一个换行之后开始 */
        while (off < got && buf[off] != '\n') off++;
        if (off < got) off++;
    }
    int wn = MultiByteToWideChar(CP_UTF8, 0, buf + off, (int)(got - off), NULL, 0);
    wchar_t *w = (wn > 0) ? (wchar_t *)malloc((size_t)(wn + 1) * sizeof(wchar_t)) : NULL;
    if (w) { MultiByteToWideChar(CP_UTF8, 0, buf + off, (int)(got - off), w, wn); w[wn] = 0; }
    free(buf);
    return w;
}

typedef struct DiagJob { wchar_t *kind; wchar_t *summary; } DiagJob;

static DWORD WINAPI diag_send_thread(LPVOID p) {
    DiagJob *job = (DiagJob *)p;
    wchar_t url[1024], err[256];
    err[0] = 0;
    int ok = 0;
    diag_error_url(url, 1024);
    if (!url[0]) {
        upd_copy(err, 256, L"未配置上报地址");
    } else {
        wchar_t *tail = diag_read_tail();
        char *jk = diag_jesc(job->kind);
        char *js = diag_jesc(job->summary);
        char *jl = diag_jesc(tail ? tail : L"");
        free(tail);
        if (!jk || !js || !jl) {
            upd_copy(err, 256, L"内存不足");
        } else {
            size_t cap = strlen(jk) + strlen(js) + strlen(jl) + 256;
            char *body = (char *)malloc(cap);
            if (!body) {
                upd_copy(err, 256, L"内存不足");
            } else {
                _snprintf(body, cap, "{\"version\":\"%ls\",\"kind\":\"%s\",\"summary\":\"%s\",\"log\":\"%s\"}",
                          APP_VERSION, jk, js, jl);
                body[cap - 1] = 0;
                URL_COMPONENTS uc;
                memset(&uc, 0, sizeof(uc));
                uc.dwStructSize = sizeof(uc);
                uc.dwHostNameLength = (DWORD)-1;
                uc.dwUrlPathLength = (DWORD)-1;
                if (!WinHttpCrackUrl(url, 0, 0, &uc)) {
                    upd_copy(err, 256, L"上报地址无效");
                } else {
                    wchar_t host[256];
                    size_t hl = uc.dwHostNameLength < 255 ? uc.dwHostNameLength : 255;
                    memcpy(host, uc.lpszHostName, hl * sizeof(wchar_t));
                    host[hl] = 0;
                    wchar_t path[1024];
                    size_t pl = uc.dwUrlPathLength < 1023 ? uc.dwUrlPathLength : 1023;
                    memcpy(path, uc.lpszUrlPath, pl * sizeof(wchar_t));
                    path[pl] = 0;
                    HINTERNET hs = WinHttpOpen(L"ExcelCalcDiag/1.0", WINHTTP_ACCESS_TYPE_DEFAULT_PROXY,
                                               WINHTTP_NO_PROXY_NAME, WINHTTP_NO_PROXY_BYPASS, 0);
                    if (!hs) {
                        upd_copy(err, 256, L"网络初始化失败");
                    } else {
                        WinHttpSetTimeouts(hs, 5000, 5000, 10000, 15000);
                        HINTERNET hc = WinHttpConnect(hs, host, uc.nPort, 0);
                        HINTERNET hq = hc ? WinHttpOpenRequest(hc, L"POST", path, NULL, WINHTTP_NO_REFERER,
                                                               WINHTTP_DEFAULT_ACCEPT_TYPES,
                                                               uc.nScheme == INTERNET_SCHEME_HTTPS ? WINHTTP_FLAG_SECURE : 0)
                                          : NULL;
                        DWORD blen = (DWORD)strlen(body);
                        if (hq && WinHttpSendRequest(hq, L"Content-Type: application/json\r\n", (DWORD)-1, body, blen, blen, 0)
                                && WinHttpReceiveResponse(hq, NULL)) {
                            DWORD status = 0, sl = sizeof(status);
                            WinHttpQueryHeaders(hq, WINHTTP_QUERY_STATUS_CODE | WINHTTP_QUERY_FLAG_NUMBER,
                                                WINHTTP_HEADER_NAME_BY_INDEX, &status, &sl, WINHTTP_NO_HEADER_INDEX);
                            ok = (status == 200 || status == 201);
                            if (!ok) swprintf(err, 256, L"服务器返回 HTTP %lu", (unsigned long)status);
                        } else if (hq) {
                            upd_copy(err, 256, L"网络请求失败");
                        } else if (hc) {
                            upd_copy(err, 256, L"连接失败");
                        } else {
                            upd_copy(err, 256, L"连接失败");
                        }
                        if (hq) WinHttpCloseHandle(hq);
                        if (hc) WinHttpCloseHandle(hc);
                        WinHttpCloseHandle(hs);
                    }
                }
                free(body);
            }
        }
        free(jk); free(js); free(jl);
    }
    diag_log(L"发送诊断信息(%ls)：%ls", job->kind, ok ? L"已发送" : err);
    wchar_t msg[600];
    if (ok) swprintf(msg, 600, L"诊断信息已发送，谢谢！");
    else swprintf(msg, 600, L"诊断信息发送失败：%ls\n\n可稍后在托盘菜单「发送诊断信息」重试；日志目录：%ls", err, g_diag_dir);
    MessageBoxW(NULL, msg, L"Excel 计算器", MB_OK | (ok ? MB_ICONINFORMATION : MB_ICONWARNING) | MB_SETFOREGROUND);
    free(job->kind); free(job->summary); free(job);
    InterlockedExchange(&g_diag_sending, 0);
    return 0;
}

static void diag_send_async(const wchar_t *kind, const wchar_t *summary) {
    if (InterlockedCompareExchange(&g_diag_sending, 1, 0) != 0) {
        MessageBoxW(NULL, L"诊断信息正在发送中，请稍候。", L"Excel 计算器", MB_OK | MB_ICONINFORMATION);
        return;
    }
    DiagJob *job = (DiagJob *)malloc(sizeof(DiagJob));
    if (!job) { InterlockedExchange(&g_diag_sending, 0); return; }
    job->kind = _wcsdup(kind ? kind : L"manual");
    job->summary = _wcsdup(summary ? summary : L"");
    if (!job->kind || !job->summary) {
        free(job->kind); free(job->summary); free(job);
        InterlockedExchange(&g_diag_sending, 0);
        return;
    }
    HANDLE th = CreateThread(NULL, 0, diag_send_thread, job, 0, NULL);
    if (th) CloseHandle(th);
    else {
        free(job->kind); free(job->summary); free(job);
        InterlockedExchange(&g_diag_sending, 0);
    }
}

static void diag_open_logs(void) {
    if (g_diag_ok) ShellExecuteW(NULL, L"open", g_diag_dir, NULL, NULL, SW_SHOWNORMAL);
}

static void diag_send_manual(void) {
    wchar_t url[1024];
    diag_error_url(url, 1024);
    if (!url[0]) {
        MessageBoxW(NULL, L"当前版本未配置错误上报地址，诊断信息只保存在本机日志目录。", L"Excel 计算器",
                    MB_OK | MB_ICONINFORMATION);
        return;
    }
    if (MessageBoxW(NULL,
                    L"发送诊断信息到作者？\n\n将上传：程序版本、最近日志（最多 48 KB，可能包含打开过的文件路径与文件名）。\n不会上传表格内容，崩溃转储只保存在本机。",
                    L"发送诊断信息", MB_YESNO | MB_ICONQUESTION | MB_SETFOREGROUND) != IDYES) return;
    diag_log(L"用户手动发送诊断信息");
    diag_send_async(L"manual", L"用户手动发送诊断信息");
}

/* 启动时调用：建目录/建锁/装崩溃处理器/写启动记录；返回后 g_diag_prev_abnormal 表示上次异常退出 */
static void diag_init(void) {
    InitializeCriticalSection(&g_diag_cs);
    wchar_t base[MAX_PATH] = L"";
    DWORD bn = GetEnvironmentVariableW(L"LOCALAPPDATA", base, MAX_PATH);
    wchar_t logsdir[MAX_PATH + 80];
    if (bn == 0 || bn >= MAX_PATH) {
        wchar_t b[MAX_PATH * 2];
        wcsncpy(b, g_exe_dir, MAX_PATH * 2 - 1);
        b[MAX_PATH * 2 - 1] = 0;
        int L = (int)wcslen(b);
        if (L && (b[L - 1] == L'\\' || b[L - 1] == L'/')) b[L - 1] = 0;
        swprintf(logsdir, MAX_PATH + 80, L"%ls\\logs", b);
    } else {
        wchar_t app[MAX_PATH + 32];
        swprintf(app, MAX_PATH + 32, L"%ls\\ExcelCalc", base);
        CreateDirectoryW(app, NULL);
        swprintf(logsdir, MAX_PATH + 80, L"%ls\\logs", app);
    }
    CreateDirectoryW(logsdir, NULL);
    if (GetFileAttributesW(logsdir) == INVALID_FILE_ATTRIBUTES) return;
    wcsncpy(g_diag_dir, logsdir, MAX_PATH + 79);
    g_diag_dir[MAX_PATH + 79] = 0;
    swprintf(g_diag_log, MAX_PATH + 96, L"%ls\\ExcelCalc.log", g_diag_dir);
    swprintf(g_diag_flag, MAX_PATH + 96, L"%ls\\running.flag", g_diag_dir);
    swprintf(g_diag_ctxt, MAX_PATH + 96, L"%ls\\crash-last.txt", g_diag_dir);
    swprintf(g_diag_cdmp, MAX_PATH + 96, L"%ls\\crash-last.dmp", g_diag_dir);
    g_diag_ok = 1;
    g_diag_prev_abnormal = (GetFileAttributesW(g_diag_flag) != INVALID_FILE_ATTRIBUTES);
    HANDLE f = CreateFileW(g_diag_flag, GENERIC_WRITE, FILE_SHARE_READ | FILE_SHARE_WRITE, NULL,
                           CREATE_ALWAYS, FILE_ATTRIBUTE_NORMAL, NULL);
    if (f != INVALID_HANDLE_VALUE) {
        char b[64];
        int L = snprintf(b, sizeof(b), "%lu", (unsigned long)GetCurrentProcessId());
        DWORD w;
        if (L > 0) WriteFile(f, b, (DWORD)L, &w, NULL);
        CloseHandle(f);
    }
    SetUnhandledExceptionFilter(diag_crash_filter);
    OSVERSIONINFOW ov;
    memset(&ov, 0, sizeof(ov));
    ov.dwOSVersionInfoSize = sizeof(ov);
    typedef LONG (WINAPI *RtlGetVersionFn)(PRTL_OSVERSIONINFOW);
    RtlGetVersionFn rgv = (RtlGetVersionFn)GetProcAddress(GetModuleHandleW(L"ntdll.dll"), "RtlGetVersion");
    if (rgv) rgv(&ov);
    diag_log(L"==== ExcelCalc v%ls 启动 pid=%lu 系统=%lu.%lu.%lu dpi=%d ====",
             APP_VERSION, (unsigned long)GetCurrentProcessId(),
             (unsigned long)ov.dwMajorVersion, (unsigned long)ov.dwMinorVersion,
             (unsigned long)ov.dwBuildNumber, g_dpi);
}

static void diag_check_crash_prompt(void) {
    if (!g_diag_ok || !g_diag_prev_abnormal) return;
    wchar_t info[1024] = L"";
    HANDLE f = CreateFileW(g_diag_ctxt, GENERIC_READ, FILE_SHARE_READ | FILE_SHARE_WRITE, NULL,
                           OPEN_EXISTING, FILE_ATTRIBUTE_NORMAL, NULL);
    if (f != INVALID_HANDLE_VALUE) {
        char buf[1023];
        DWORD got = 0;
        if (ReadFile(f, buf, 1023, &got, NULL) && got > 0) {
            buf[got] = 0;
            MultiByteToWideChar(CP_UTF8, 0, buf, (int)got, info, 1023);
        }
        CloseHandle(f);
    }
    /* v5.34：只有真的抓到崩溃（有 crash-last.txt）才弹窗询问。
       只剩 running.flag 而没有崩溃记录 = 上次被强制结束 / 关机 / 注销 / 模块宿主直接杀进程，
       不是崩溃，也没有可定位的东西；以前每天开关机都弹一次「上次运行没有正常退出」，很烦。 */
    if (!info[0]) {
        diag_log(L"上次运行未留下正常退出记录，但没有崩溃记录（关机/注销/被强制结束），不弹窗");
        DeleteFileW(g_diag_ctxt);
        return;
    }
    wchar_t msg[1800];
    swprintf(msg, 1800, L"上次运行时意外退出，已在本机保存崩溃记录和转储。\n\n"
                         L"是否发送诊断信息（崩溃摘要 + 最近日志）给作者，用于定位问题？\n\n"
                         L"选「是」发送；选「否」不发送，记录仍保留在日志目录：\n%ls", g_diag_dir);
    wchar_t summary[1200];
    swprintf(summary, 1200, L"上次运行意外退出（崩溃记录如下）\n%ls", info);
    int yes = MessageBoxW(NULL, msg, L"Excel 计算器", MB_YESNO | MB_ICONQUESTION | MB_SETFOREGROUND) == IDYES;
    DeleteFileW(g_diag_ctxt);
    if (yes) diag_send_async(L"crash", summary);
    diag_log(L"上次异常退出：%ls", yes ? L"用户同意已请求发送诊断信息" : L"用户选择不发送");
}

static void diag_shutdown(void) {
    if (!g_diag_ok) return;
    diag_log(L"==== 退出 ====");
    DeleteFileW(g_diag_flag);
}

/* 诊断自检：--crash-test 让程序在确认后真的崩一次，用来验证崩溃转储与下次启动的询问
   仅当命令行带 --crash-test（有确认框）或 --crash-test-now（无确认，自动化测试用）时才会进入 */
static void diag_self_crash_test(int noask) {
    if (!noask) {
        if (MessageBoxW(NULL,
                        L"将模拟一次程序崩溃，用来测试诊断功能（程序随后会立即退出）。\n\n"
                        L"崩溃记录会保存在本机日志目录；再次启动 Excel 计算器时会弹出「是否发送诊断信息」。\n\n确定继续？",
                        L"Excel 计算器 · 崩溃测试", MB_YESNO | MB_ICONWARNING | MB_SETFOREGROUND) != IDYES) return;
    }
    diag_log(L"用户通过 --crash-test 触发模拟崩溃");
    Sleep(300);
    RaiseException(EXCEPTION_ACCESS_VIOLATION, 0, 0, NULL);
}
/* ==== DIAG LOGGING (END) ==== */

static int reg_get_sz(const wchar_t *name, wchar_t *out, DWORD capchars) {
    HKEY k;
    DWORD type = 0, sz = capchars * sizeof(wchar_t);
    if (!capchars) return 0;
    out[0] = 0;
    if (RegOpenKeyExW(HKEY_CURRENT_USER, CFG_KEY, 0, KEY_READ, &k) != ERROR_SUCCESS) return 0;
    int ok = RegQueryValueExW(k, name, NULL, &type, (BYTE *)out, &sz) == ERROR_SUCCESS && type == REG_SZ;
    RegCloseKey(k);
    if (ok) out[capchars - 1] = 0; else out[0] = 0;
    return ok;
}

static void reg_set_sz(const wchar_t *name, const wchar_t *val) {
    HKEY k;
    if (RegCreateKeyExW(HKEY_CURRENT_USER, CFG_KEY, 0, NULL, 0, KEY_SET_VALUE, NULL, &k, NULL) != ERROR_SUCCESS)
        return;
    if (val && val[0])
        RegSetValueExW(k, name, 0, REG_SZ, (const BYTE *)val, (DWORD)((wcslen(val) + 1) * sizeof(wchar_t)));
    else
        RegDeleteValueW(k, name);
    RegCloseKey(k);
}

/* 64 位注册表值：记录上次检查更新的 Unix 时间戳（用于每天最多自动检查一次） */
static unsigned long long reg_get_qw(const wchar_t *name, int *found) {
    HKEY k;
    unsigned long long v = 0;
    DWORD type = 0, sz = sizeof(v);
    if (found) *found = 0;
    if (RegOpenKeyExW(HKEY_CURRENT_USER, CFG_KEY, 0, KEY_READ, &k) != ERROR_SUCCESS) return 0;
    if (RegQueryValueExW(k, name, NULL, &type, (BYTE *)&v, &sz) == ERROR_SUCCESS && type == REG_QWORD) {
        if (found) *found = 1;
    }
    RegCloseKey(k);
    return v;
}

static void reg_set_qw(const wchar_t *name, unsigned long long v) {
    HKEY k;
    if (RegCreateKeyExW(HKEY_CURRENT_USER, CFG_KEY, 0, NULL, 0, KEY_SET_VALUE, NULL, &k, NULL) != ERROR_SUCCESS)
        return;
    RegSetValueExW(k, name, 0, REG_QWORD, (const BYTE *)&v, sizeof(v));
    RegCloseKey(k);
}

static unsigned long long now_unix(void) {
    FILETIME ft;
    ULARGE_INTEGER u;
    GetSystemTimeAsFileTime(&ft);
    u.LowPart = ft.dwLowDateTime;
    u.HighPart = ft.dwHighDateTime;
    return (u.QuadPart - 116444736000000000ULL) / 10000000ULL;
}

static void upd_today(wchar_t *buf, size_t cap) {
    SYSTEMTIME st;
    GetLocalTime(&st);
    swprintf(buf, cap, L"%04d-%02d-%02d", st.wYear, st.wMonth, st.wDay);
}

/* 版本号比较："5.2" vs "5.10" 按数字段比 */
static int ver_cmp(const wchar_t *a, const wchar_t *b) {
    while (*a || *b) {
        long x = 0, y = 0;
        while (*a == L' ') a++;
        while (*b == L' ') b++;
        while (*a >= L'0' && *a <= L'9') { x = x * 10 + (*a - L'0'); a++; }
        while (*b >= L'0' && *b <= L'9') { y = y * 10 + (*b - L'0'); b++; }
        if (x != y) return x < y ? -1 : 1;
        if (*a == L'.') a++;
        if (*b == L'.') b++;
    }
    return 0;
}

/* 极简 HTTP GET（WinHTTP，返回 body 文本；失败 -1） */
static int http_get_text(const wchar_t *url, char *out, DWORD cap) {
    int ret = -1;
    HINTERNET hs = NULL, hc = NULL, hq = NULL;
    URL_COMPONENTS uc;
    wchar_t host[256], path[1024];
    memset(&uc, 0, sizeof(uc));
    uc.dwStructSize = sizeof(uc);
    uc.lpszHostName = host; uc.dwHostNameLength = 256;
    uc.lpszUrlPath = path; uc.dwUrlPathLength = 1024;
    if (!WinHttpCrackUrl(url, 0, 0, &uc)) return -1;
    hs = WinHttpOpen(L"ExcelCalcUpdate/1.0", WINHTTP_ACCESS_TYPE_DEFAULT_PROXY,
                     WINHTTP_NO_PROXY_NAME, WINHTTP_NO_PROXY_BYPASS, 0);
    if (!hs) return -1;
    hc = WinHttpConnect(hs, host, uc.nPort, 0);
    if (!hc) goto done;
    {
        DWORD flags = (uc.nScheme == INTERNET_SCHEME_HTTPS) ? WINHTTP_FLAG_SECURE : 0;
        hq = WinHttpOpenRequest(hc, L"GET", path, NULL, WINHTTP_NO_REFERER,
                                WINHTTP_DEFAULT_ACCEPT_TYPES, flags);
        if (!hq) goto done;
        if (!WinHttpSendRequest(hq, WINHTTP_NO_ADDITIONAL_HEADERS, 0,
                                WINHTTP_NO_REQUEST_DATA, 0, 0, 0)) goto done;
        if (!WinHttpReceiveResponse(hq, NULL)) goto done;
        DWORD status = 0, sl = sizeof(status);
        if (!WinHttpQueryHeaders(hq, WINHTTP_QUERY_STATUS_CODE | WINHTTP_QUERY_FLAG_NUMBER,
                                 WINHTTP_HEADER_NAME_BY_INDEX, &status, &sl, WINHTTP_NO_HEADER_INDEX))
            goto done;
        if (status != 200) goto done;
        DWORD total = 0;
        for (;;) {
            if (total + 1 >= cap) break;
            DWORD got = 0;
            if (!WinHttpReadData(hq, out + total, cap - 1 - total, &got)) goto done;
            if (got == 0) break;
            total += got;
        }
        out[total] = 0;
        ret = (int)total;
    }
done:
    if (hq) WinHttpCloseHandle(hq);
    if (hc) WinHttpCloseHandle(hc);
    if (hs) WinHttpCloseHandle(hs);
    return ret;
}

static int txt_field(const char *buf, const char *key, wchar_t *out, int cap) {
    size_t kl = strlen(key);
    const char *p = buf;
    if (cap <= 0) return 0;
    out[0] = 0;
    if (strncmp(p, key, kl) != 0) {
        char pat[48];
        snprintf(pat, sizeof(pat), "\n%s", key);
        p = strstr(buf, pat);
        if (!p) return 0;
        p += 1;
    }
    p += kl;
    const char *e = strchr(p, '\n');
    size_t len = e ? (size_t)(e - p) : strlen(p);
    while (len && (p[len - 1] == '\r' || p[len - 1] == ' ' || p[len - 1] == '\t')) len--;
    int nw = MultiByteToWideChar(CP_UTF8, 0, p, (int)len, out, cap - 1);
    if (nw < 0) nw = 0;
    out[nw] = 0;
    return nw > 0;
}

static int upd_sha_valid(const wchar_t *s) {
    if (wcslen(s) != 64) return 0;
    for (const wchar_t *p = s; *p; p++) {
        wchar_t c = *p;
        if (!((c >= L'0' && c <= L'9') || (c >= L'a' && c <= L'f') || (c >= L'A' && c <= L'F'))) return 0;
    }
    return 1;
}

static void to_hex(const unsigned char *in, DWORD n, wchar_t *out) {
    static const wchar_t H[] = L"0123456789abcdef";
    for (DWORD i = 0; i < n; i++) {
        out[i * 2] = H[in[i] >> 4];
        out[i * 2 + 1] = H[in[i] & 15];
    }
    out[n * 2] = 0;
}

static int upd_hex_nibble(wchar_t c) {
    if (c >= L'0' && c <= L'9') return (int)(c - L'0');
    if (c >= L'a' && c <= L'f') return (int)(c - L'a') + 10;
    if (c >= L'A' && c <= L'F') return (int)(c - L'A') + 10;
    return -1;
}

/* 定长 hex 校验（长度必须恰好 n 位） */
static int upd_hex_valid(const wchar_t *s, int n) {
    if (!s || (int)wcslen(s) != n) return 0;
    for (const wchar_t *p = s; *p; p++)
        if (upd_hex_nibble(*p) < 0) return 0;
    return 1;
}

/* hex → 大端字节；失败返回 -1 */
static int upd_hex_bytes(const wchar_t *s, unsigned char *out, int max) {
    int n = s ? (int)wcslen(s) : -1;
    if (n < 0 || (n & 1) || n / 2 > max) return -1;
    for (int i = 0; i < n / 2; i++) {
        int hi = upd_hex_nibble(s[i * 2]), lo = upd_hex_nibble(s[i * 2 + 1]);
        if (hi < 0 || lo < 0) return -1;
        out[i] = (unsigned char)((hi << 4) | lo);
    }
    return n / 2;
}

/* v5.31：下载地址必须与更新检查地址同源（同为 HTTPS、同主机、同端口），
   防止 /latest 被改写成 http 或别的域名后客户端照单全收。 */
static int upd_url_trusted(const wchar_t *u) {
    URL_COMPONENTS a, b;
    wchar_t ah[256], uh[256], ap[1024], up[1024];
    if (!u || !u[0] || !UPD_LATEST_URL[0]) return 0;
    memset(&a, 0, sizeof(a));
    memset(&b, 0, sizeof(b));
    a.dwStructSize = sizeof(a);
    b.dwStructSize = sizeof(b);
    a.lpszHostName = ah; a.dwHostNameLength = 256; a.lpszUrlPath = ap; a.dwUrlPathLength = 1024;
    b.lpszHostName = uh; b.dwHostNameLength = 256; b.lpszUrlPath = up; b.dwUrlPathLength = 1024;
    if (!WinHttpCrackUrl(UPD_LATEST_URL, 0, 0, &a)) return 0;
    if (!WinHttpCrackUrl(u, 0, 0, &b)) return 0;
    ah[a.dwHostNameLength < 256 ? a.dwHostNameLength : 255] = 0;
    uh[b.dwHostNameLength < 256 ? b.dwHostNameLength : 255] = 0;
    up[b.dwUrlPathLength < 1024 ? b.dwUrlPathLength : 1023] = 0;
    if (a.nScheme != INTERNET_SCHEME_HTTPS || b.nScheme != INTERNET_SCHEME_HTTPS) return 0;
    if (a.nPort != b.nPort) return 0;
    if (_wcsicmp(ah, uh) != 0) return 0;
    if (up[0] != L'/') return 0;
    return 1;
}

/* v5.31：RSA-2048 / PKCS#1 v1.5 / SHA-256 验签（hash32 = 安装包的 SHA-256 摘要） */
static int upd_verify_sig(const unsigned char *hash32, const wchar_t *sig_hex) {
    int ok = 0, modlen, explen;
    unsigned char mod[512], expb[16], sig[256], *blob = NULL;
    BCRYPT_ALG_HANDLE hAlg = NULL;
    BCRYPT_KEY_HANDLE hKey = NULL;
    size_t bloblen;
    if (!hash32 || !upd_hex_valid(sig_hex, UPD_SIG_HEX_LEN)) return 0;
    modlen = upd_hex_bytes(APP_UPD_PUBKEY_MOD, mod, sizeof(mod));
    explen = upd_hex_bytes(APP_UPD_PUBKEY_EXP, expb, sizeof(expb));
    if (modlen != 256 || explen < 1) return 0;
    if (upd_hex_bytes(sig_hex, sig, sizeof(sig)) != modlen) return 0;
    bloblen = sizeof(BCRYPT_RSAKEY_BLOB) + (size_t)explen + (size_t)modlen;
    blob = (unsigned char *)malloc(bloblen);
    if (!blob) return 0;
    {
        BCRYPT_RSAKEY_BLOB hdr;
        memset(&hdr, 0, sizeof(hdr));
        hdr.Magic = BCRYPT_RSAPUBLIC_MAGIC;
        hdr.BitLength = (ULONG)modlen * 8;
        hdr.cbPublicExp = (ULONG)explen;
        hdr.cbModulus = (ULONG)modlen;
        memcpy(blob, &hdr, sizeof(hdr));
        memcpy(blob + sizeof(hdr), expb, (size_t)explen);
        memcpy(blob + sizeof(hdr) + explen, mod, (size_t)modlen);
    }
    if (BCryptOpenAlgorithmProvider(&hAlg, BCRYPT_RSA_ALGORITHM, NULL, 0) >= 0 &&
        BCryptImportKeyPair(hAlg, NULL, BCRYPT_RSAPUBLIC_BLOB, &hKey, blob, (ULONG)bloblen, 0) >= 0) {
        /* 明确给出 PKCS#1 摘要算法（不传 pPaddingInfo 时 Windows 常可，但 Wine/部分版本报参数错） */
        BCRYPT_PKCS1_PADDING_INFO pi;
        pi.pszAlgId = BCRYPT_SHA256_ALGORITHM;
        ok = BCryptVerifySignature(hKey, &pi, (PUCHAR)hash32, 32, sig, (ULONG)modlen, BCRYPT_PAD_PKCS1) >= 0;
    }
    if (hKey) BCryptDestroyKey(hKey);
    if (hAlg) BCryptCloseAlgorithmProvider(hAlg, 0);
    free(blob);
    return ok;
}

/* 更新检查地址：附带当前版本号 ?from=X，让服务器只返回“落后”的那些版本的更新内容 */
static void upd_latest_url(wchar_t *out, size_t cap) {
    wchar_t sep = wcschr(UPD_LATEST_URL, L'?') ? L'&' : L'?';
    swprintf(out, cap, L"%ls%lcfrom=%ls", UPD_LATEST_URL, sep, APP_VERSION);
}

static DWORD WINAPI upd_check_thread(LPVOID arg) {
    int manual = (int)(INT_PTR)arg;
    static char buf[49152];
    static wchar_t nb64[65536];
    UpdInfo tmp;
    memset(&tmp, 0, sizeof(tmp));
    wchar_t szw[32], skip[32], snooze[32], today[32];
    wchar_t uurl[1200];
    if (!UPD_LATEST_URL[0]) {
        upd_copy(g_upd_err, 256, L"此版本未配置更新服务器");
        if (g_app) PostMessageW(g_app, WM_APP_UPD, manual ? 11 : 10, 0);
        return 0;
    }
    upd_latest_url(uurl, 1200);
    int n = http_get_text(uurl, buf, sizeof(buf));
    if (n <= 0) {
        upd_copy(g_upd_err, 256, L"无法连接更新服务器，请检查网络");
        if (g_app) PostMessageW(g_app, WM_APP_UPD, manual ? 11 : 10, 0);
        return 0;
    }
    if (!txt_field(buf, "version=", tmp.ver, 32) || !txt_field(buf, "url=", tmp.url, 1024) ||
        !txt_field(buf, "sha256=", tmp.sha, 80) || !txt_field(buf, "size=", szw, 32) ||
        !upd_sha_valid(tmp.sha) || !tmp.url[0] || wcslen(tmp.ver) < 3) {
        upd_copy(g_upd_err, 256, L"服务器返回的更新信息不完整");
        if (g_app) PostMessageW(g_app, WM_APP_UPD, manual ? 11 : 10, 0);
        return 0;
    }
    {
        if (txt_field(buf, "notes_b64=", nb64, 65536)) {
            size_t blen = 0;
            unsigned char *raw = b64_decode(nb64, &blen);
            if (raw) {
                int nw = MultiByteToWideChar(CP_UTF8, 0, (const char *)raw, (int)blen, tmp.notes, UPD_NOTES_MAX - 1);
                tmp.notes[nw > 0 ? nw : 0] = 0;
                free(raw);
            }
        }
    }
    /* v6.3：服务器版本与本机相同才算「已是最新」；低于本机说明后台用「切换此版」回退了，
       照样当可用更新交给页面（页面按版本号显示「回退 / 切换」文案） */
    if (ver_cmp(tmp.ver, APP_VERSION) == 0) {
        if (g_app) PostMessageW(g_app, WM_APP_UPD, manual ? 21 : 20, 0);
        return 0;
    }
    if (!manual) {
        reg_get_sz(L"UpdSkip", skip, 32);
        reg_get_sz(L"UpdSnooze", snooze, 32);
        upd_today(today, 32);
        if ((skip[0] && !wcscmp(skip, tmp.ver)) || (snooze[0] && !wcscmp(snooze, today))) {
            if (g_app) PostMessageW(g_app, WM_APP_UPD, 22, 0);
            return 0;
        }
    }
    /* v5.31：有了新版本才验签——先确认下载地址同源 HTTPS，且服务器给出了合法格式的签名，
       没签名 / 地址不对就不提示更新（装机前还会再对文件摘要验一次） */
    if (!upd_url_trusted(tmp.url)) {
        upd_copy(g_upd_err, 256, L"更新下载地址不是受信任的 HTTPS 地址，已拒绝");
        if (g_app) PostMessageW(g_app, WM_APP_UPD, manual ? 11 : 10, 0);
        return 0;
    }
    if (!txt_field(buf, "sig=", tmp.sig, (int)(sizeof(tmp.sig) / sizeof(tmp.sig[0]))) ||
        !upd_hex_valid(tmp.sig, UPD_SIG_HEX_LEN)) {
        upd_copy(g_upd_err, 256, L"服务器返回的更新信息未签名，已拒绝");
        if (g_app) PostMessageW(g_app, WM_APP_UPD, manual ? 11 : 10, 0);
        return 0;
    }
    g_upd = tmp;
    if (g_app) PostMessageW(g_app, WM_APP_UPD, 30, manual ? 1 : 0);
    return 0;
}

static void upd_auto_check(void) {
    if (!UPD_LATEST_URL[0] || g_upd_busy) return;
    /* 自动检查节流：距上次检查（自动或手动）不足 24 小时则跳过；手动检查不受限制 */
    {
        int found = 0;
        unsigned long long last = reg_get_qw(L"UpdLastCheck", &found);
        unsigned long long now = now_unix();
        if (found && last <= now && now - last < 86400ULL) return;
        reg_set_qw(L"UpdLastCheck", now);
    }
    g_upd_busy = 1;
    HANDLE t = CreateThread(NULL, 0, upd_check_thread, (LPVOID)0, 0, NULL);
    if (t) CloseHandle(t);
    else g_upd_busy = 0;
}

static void upd_manual_check(void) {
    if (UPD_LATEST_URL[0]) reg_set_qw(L"UpdLastCheck", now_unix());
    if (!UPD_LATEST_URL[0]) {
        upd_push(L"error", L"\u6b64\u7248\u672c\u672a\u914d\u7f6e\u66f4\u65b0\u670d\u52a1\u5668", L"check");
        show_panel();
        return;
    }
    if (g_upd_busy) return;
    g_upd_busy = 1;
    g_upd_err[0] = 0;
    upd_push(L"checking", L"", L"");
    show_panel();
    HANDLE t = CreateThread(NULL, 0, upd_check_thread, (LPVOID)1, 0, NULL);
    if (t) CloseHandle(t);
    else g_upd_busy = 0;
}

static void upd_start_install(void) {
    extern DWORD WINAPI upd_dl_thread(LPVOID);
    if (!g_upd_have || g_upd_busy) return;
    g_upd_busy = 1;
    g_upd_err[0] = 0;
    upd_push(L"downloading", L"0", L"");
    HANDLE t = CreateThread(NULL, 0, upd_dl_thread, NULL, 0, NULL);
    if (t) CloseHandle(t);
    else {
        g_upd_busy = 0;
        upd_copy(g_upd_err, 256, L"无法启动下载线程");
        upd_push(L"error", g_upd_err, L"install");
    }
}

static void wappend(wchar_t *buf, size_t cap, const wchar_t *s) {
    size_t n = wcslen(buf);
    while (*s && n + 1 < cap) buf[n++] = *s++;
    buf[n] = 0;
}

static void upd_ps_esc(const wchar_t *src, wchar_t *dst, size_t cap) {
    size_t o = 0;
    for (const wchar_t *p = src ? src : L""; *p && o + 3 < cap; p++) {
        if (*p == L'\'') { dst[o++] = L'\''; dst[o++] = L'\''; }
        else if (*p == L'\r' || *p == L'\n') dst[o++] = L' ';
        else dst[o++] = *p;
    }
    dst[o] = 0;
}

/* 写 PowerShell 更新脚本（UTF-8 BOM）：等主进程退出 → 解压 zip → 覆盖程序文件（保留 unitconv.json）→ 重开 */
static int upd_write_script(const wchar_t *zip, wchar_t *ps_path, size_t cap) {
    wchar_t tmpd[MAX_PATH], dir[MAX_PATH * 2], target[MAX_PATH * 2], ez[700], tz[700], line[1700];
    GetTempPathW(MAX_PATH, tmpd);
    swprintf(dir, MAX_PATH * 2, L"%ls%ls", tmpd, UPD_TMP_NAME);
    CreateDirectoryW(dir, NULL);
    swprintf(ps_path, cap, L"%ls\\update.ps1", dir);
    GetModuleFileNameW(NULL, target, MAX_PATH * 2);
    wchar_t *sl = wcsrchr(target, L'\\');
    if (sl) *sl = 0;
    upd_ps_esc(zip, ez, 700);
    upd_ps_esc(target, tz, 700);

    size_t sc_cap = 32000;
    wchar_t *sc = (wchar_t *)malloc(sc_cap * sizeof(wchar_t));
    if (!sc) return 0;
    sc[0] = 0;
    wappend(sc, sc_cap, L"$ErrorActionPreference = 'SilentlyContinue'\r\n");
    swprintf(line, 1700, L"try { Wait-Process -Id %lu -Timeout 45 -ErrorAction SilentlyContinue } catch {}\r\n",
             GetCurrentProcessId());
    wappend(sc, sc_cap, line);
    wappend(sc, sc_cap, L"Start-Sleep -Milliseconds 600\r\n");
    swprintf(line, 1700, L"$zip = '%ls'\r\n$target = '%ls'\r\n", ez, tz);
    wappend(sc, sc_cap, line);
    wappend(sc, sc_cap,
        L"$stage = Join-Path $env:TEMP ('ExcelCalcStage_' + (Get-Date -Format 'HHmmss'))\r\n"
        L"if (Test-Path -LiteralPath $stage) { Remove-Item -LiteralPath $stage -Recurse -Force }\r\n"
        L"Expand-Archive -LiteralPath $zip -DestinationPath $stage -Force\r\n"
        L"$files = @('ExcelCalc.exe','UnitConvEditor.exe','WebView2Loader.dll','unitconv-editor.html','\u5355\u4f4d\u8bcd\u5178\u89c4\u8303.md')\r\n"
        L"$appSrc = Join-Path $stage 'app'\r\n"
        L"$appDst = Join-Path $target 'app'\r\n"
        L"$bak = Join-Path $target 'backup-prev'\r\n"
        L"$ok = $false\r\n"
        L"if ((Test-Path -LiteralPath (Join-Path $stage 'ExcelCalc.exe')) -and (Test-Path -LiteralPath (Join-Path $appSrc 'index.html'))) {\r\n"
        L"  $bakOk = $false\r\n"
        L"  try {\r\n"
        L"    if (Test-Path -LiteralPath $bak) { Remove-Item -LiteralPath $bak -Recurse -Force -ErrorAction Stop }\r\n"
        L"    New-Item -ItemType Directory -Path $bak -Force -ErrorAction Stop | Out-Null\r\n"
        L"    foreach ($f in $files) {\r\n"
        L"      $p = Join-Path $target $f\r\n"
        L"      if (Test-Path -LiteralPath $p) { Copy-Item -LiteralPath $p -Destination (Join-Path $bak $f) -Recurse -Force -ErrorAction Stop }\r\n"
        L"    }\r\n"
        L"    if (Test-Path -LiteralPath $appDst) { Copy-Item -LiteralPath $appDst -Destination (Join-Path $bak 'app') -Recurse -Force -ErrorAction Stop }\r\n"
        L"    $bakOk = $true\r\n"
        L"  } catch { $bakOk = $false }\r\n"
        L"  if ($bakOk) {\r\n"
        L"    for ($i = 0; $i -lt 40; $i++) {\r\n"
        L"      $ok = $true\r\n"
        L"      foreach ($f in $files) {\r\n"
        L"        $src = Join-Path $stage $f\r\n"
        L"        if (Test-Path -LiteralPath $src) {\r\n"
        L"          try { Copy-Item -LiteralPath $src -Destination (Join-Path $target $f) -Force -ErrorAction Stop } catch { $ok = $false }\r\n"
        L"        }\r\n"
        L"      }\r\n"
        L"      if (Test-Path -LiteralPath $appSrc) {\r\n"
        L"        try {\r\n"
        L"          if (Test-Path -LiteralPath $appDst) { Remove-Item -LiteralPath $appDst -Recurse -Force -ErrorAction Stop }\r\n"
        L"          Copy-Item -LiteralPath $appSrc -Destination $appDst -Recurse -Force -ErrorAction Stop\r\n"
        L"          if (-not (Test-Path -LiteralPath (Join-Path $appDst 'index.html'))) { $ok = $false }\r\n"
        L"        } catch { $ok = $false }\r\n"
        L"      }\r\n"
        L"      if ($ok) { break }\r\n"
        L"      Start-Sleep -Milliseconds 500\r\n"
        L"    }\r\n"
        L"  }\r\n"
        L"  if (-not $ok) {\r\n"
        L"    try {\r\n"
        L"      foreach ($f in $files) {\r\n"
        L"        $b = Join-Path $bak $f\r\n"
        L"        if (Test-Path -LiteralPath $b) { Copy-Item -LiteralPath $b -Destination (Join-Path $target $f) -Force -ErrorAction Stop }\r\n"
        L"      }\r\n"
        L"      if (Test-Path -LiteralPath (Join-Path $bak 'app')) {\r\n"
        L"        if (Test-Path -LiteralPath $appDst) { Remove-Item -LiteralPath $appDst -Recurse -Force -ErrorAction Stop }\r\n"
        L"        Copy-Item -LiteralPath (Join-Path $bak 'app') -Destination $appDst -Recurse -Force -ErrorAction Stop\r\n"
        L"      }\r\n"
        L"    } catch {}\r\n"
        L"  }\r\n"
        L"}\r\n"
        L"Start-Process -FilePath (Join-Path $target 'ExcelCalc.exe') -WorkingDirectory $target\r\n"
        L"Start-Sleep -Seconds 2\r\n"
        L"try { Remove-Item -LiteralPath $stage -Recurse -Force } catch {}\r\n"
        L"try { Remove-Item -LiteralPath $zip -Force } catch {}\r\n"
        L"try { Remove-Item -LiteralPath $PSCommandPath -Force } catch {}\r\n");
    int wn = (int)wcslen(sc);
    int n8 = WideCharToMultiByte(CP_UTF8, 0, sc, wn, NULL, 0, NULL, NULL);
    char *u8 = (char *)malloc(n8 + 4);
    if (!u8) { free(sc); return 0; }
    WideCharToMultiByte(CP_UTF8, 0, sc, wn, u8, n8, NULL, NULL);
    free(sc);
    HANDLE h = CreateFileW(ps_path, GENERIC_WRITE, 0, NULL, CREATE_ALWAYS, FILE_ATTRIBUTE_NORMAL, NULL);
    if (h == INVALID_HANDLE_VALUE) { free(u8); return 0; }
    DWORD wr = 0;
    BYTE bom[3] = { 0xEF, 0xBB, 0xBF };
    int ok = WriteFile(h, bom, 3, &wr, NULL) && WriteFile(h, u8, (DWORD)n8, &wr, NULL) && wr == (DWORD)n8;
    CloseHandle(h);
    free(u8);
    return ok;
}

DWORD WINAPI upd_dl_thread(LPVOID unused) {
    (void)unused;
    wchar_t errbuf[256] = L"";
    wchar_t tmpd[MAX_PATH], dir[MAX_PATH * 2], zip[MAX_PATH * 2], ps1[MAX_PATH * 2];
    wchar_t host[256], path[1024], hex[80];
    URL_COMPONENTS uc;
    HINTERNET hs = NULL, hc = NULL, hq = NULL;
    HANDLE f = INVALID_HANDLE_VALUE;
    BCRYPT_ALG_HANDLE hAlg = NULL;
    BCRYPT_HASH_HANDLE hHash = NULL;
    BYTE *buf = NULL;
    DWORD clen = 0;
    int ok = 0;

    GetTempPathW(MAX_PATH, tmpd);
    swprintf(dir, MAX_PATH * 2, L"%ls%ls", tmpd, UPD_TMP_NAME);
    CreateDirectoryW(dir, NULL);
    swprintf(zip, MAX_PATH * 2, L"%ls\\update.zip", dir);
    DeleteFileW(zip);

    memset(&uc, 0, sizeof(uc));
    uc.dwStructSize = sizeof(uc);
    uc.lpszHostName = host; uc.dwHostNameLength = 256;
    uc.lpszUrlPath = path; uc.dwUrlPathLength = 1024;
    if (!upd_url_trusted(g_upd.url)) { upd_copy(errbuf, 256, L"更新下载地址不受信任，已拒绝"); goto out; }
    if (!WinHttpCrackUrl(g_upd.url, 0, 0, &uc)) { upd_copy(errbuf, 256, L"更新地址无效"); goto out; }
    hs = WinHttpOpen(L"ExcelCalcUpdate/1.0", WINHTTP_ACCESS_TYPE_DEFAULT_PROXY,
                     WINHTTP_NO_PROXY_NAME, WINHTTP_NO_PROXY_BYPASS, 0);
    if (!hs) { upd_copy(errbuf, 256, L"无法初始化网络"); goto out; }
    hc = WinHttpConnect(hs, host, uc.nPort, 0);
    if (!hc) { upd_copy(errbuf, 256, L"无法连接更新服务器"); goto out; }
    {
        DWORD flags = (uc.nScheme == INTERNET_SCHEME_HTTPS) ? WINHTTP_FLAG_SECURE : 0;
        hq = WinHttpOpenRequest(hc, L"GET", path, NULL, WINHTTP_NO_REFERER,
                                WINHTTP_DEFAULT_ACCEPT_TYPES, flags);
    }
    if (!hq || !WinHttpSendRequest(hq, WINHTTP_NO_ADDITIONAL_HEADERS, 0, WINHTTP_NO_REQUEST_DATA, 0, 0, 0) ||
        !WinHttpReceiveResponse(hq, NULL)) {
        upd_copy(errbuf, 256, L"下载请求失败，请检查网络");
        goto out;
    }
    {
        DWORD status = 0, sl = sizeof(status);
        if (!WinHttpQueryHeaders(hq, WINHTTP_QUERY_STATUS_CODE | WINHTTP_QUERY_FLAG_NUMBER,
                                 WINHTTP_HEADER_NAME_BY_INDEX, &status, &sl, WINHTTP_NO_HEADER_INDEX) ||
            status != 200) {
            upd_copy(errbuf, 256, L"下载失败（服务器返回错误）");
            goto out;
        }
        DWORD cl = 0, cll = sizeof(cl);
        if (WinHttpQueryHeaders(hq, WINHTTP_QUERY_CONTENT_LENGTH | WINHTTP_QUERY_FLAG_NUMBER,
                                WINHTTP_HEADER_NAME_BY_INDEX, &cl, &cll, WINHTTP_NO_HEADER_INDEX)) clen = cl;
    }
    f = CreateFileW(zip, GENERIC_WRITE, 0, NULL, CREATE_ALWAYS, FILE_ATTRIBUTE_NORMAL, NULL);
    if (f == INVALID_HANDLE_VALUE) { upd_copy(errbuf, 256, L"无法写入临时文件"); goto out; }
    if (BCryptOpenAlgorithmProvider(&hAlg, BCRYPT_SHA256_ALGORITHM, NULL, 0) < 0 ||
        BCryptCreateHash(hAlg, &hHash, NULL, 0, NULL, 0, 0) < 0) {
        upd_copy(errbuf, 256, L"无法初始化校验算法");
        goto out;
    }
    buf = (BYTE *)malloc(65536);
    if (!buf) { upd_copy(errbuf, 256, L"内存不足"); goto out; }
    {
        unsigned long long total = 0;
        int lastpct = -1;
        for (;;) {
            DWORD got = 0;
            if (!WinHttpReadData(hq, buf, 65536, &got)) { upd_copy(errbuf, 256, L"下载中断，请重试"); goto out; }
            if (got == 0) break;
            DWORD wr = 0;
            if (!WriteFile(f, buf, got, &wr, NULL) || wr != got) {
                upd_copy(errbuf, 256, L"写入临时文件失败");
                goto out;
            }
            BCryptHashData(hHash, buf, got, 0);
            total += got;
            if (total > 80ULL * 1024 * 1024) { upd_copy(errbuf, 256, L"更新包过大"); goto out; }
            if (clen > 0) {
                int pct = (int)(total * 100 / clen);
                if (pct > 100) pct = 100;
                if (pct != lastpct) {
                    lastpct = pct;
                    if (g_app) PostMessageW(g_app, WM_APP_UPD, 1, (LPARAM)pct);
                }
            }
        }
        CloseHandle(f); f = INVALID_HANDLE_VALUE;
        UCHAR hash[32];
        if (BCryptFinishHash(hHash, hash, 32, 0) < 0) { upd_copy(errbuf, 256, L"计算校验值失败"); goto out; }
        to_hex(hash, 32, hex);
        if (!g_upd.sha[0] || _wcsicmp(hex, g_upd.sha) != 0) {
            upd_copy(errbuf, 256, L"下载文件校验失败（SHA-256 不匹配），请重试");
            goto out;
        }
        /* v5.31：摘要与服务器给的版本一致后，再用内置公钥验发布者签名；验不过不安装 */
        if (!upd_verify_sig(hash, g_upd.sig)) {
            upd_copy(errbuf, 256, L"更新包签名校验失败，已拒绝安装");
            goto out;
        }
        if (clen > 0 && total != clen) { upd_copy(errbuf, 256, L"下载不完整，请重试"); goto out; }
        ok = 1;
    }

out:
    if (buf) free(buf);
    if (hHash) BCryptDestroyHash(hHash);
    if (hAlg) BCryptCloseAlgorithmProvider(hAlg, 0);
    if (f != INVALID_HANDLE_VALUE) CloseHandle(f);
    if (hq) WinHttpCloseHandle(hq);
    if (hc) WinHttpCloseHandle(hc);
    if (hs) WinHttpCloseHandle(hs);
    if (!ok) {
        DeleteFileW(zip);
        upd_copy(g_upd_err, 256, errbuf[0] ? errbuf : L"更新失败");
        if (g_app) PostMessageW(g_app, WM_APP_UPD, 3, 0);
        return 0;
    }
    if (!upd_write_script(zip, ps1, MAX_PATH * 2)) {
        upd_copy(g_upd_err, 256, L"无法写入更新脚本");
        if (g_app) PostMessageW(g_app, WM_APP_UPD, 3, 0);
        return 0;
    }
    {
        wchar_t root[MAX_PATH], psexe[MAX_PATH * 2], cmd[MAX_PATH * 4];
        STARTUPINFOW si;
        PROCESS_INFORMATION pi;
        if (!GetEnvironmentVariableW(L"SystemRoot", root, MAX_PATH)) wcscpy(root, L"C:\\Windows");
        swprintf(psexe, MAX_PATH * 2, L"%ls\\System32\\WindowsPowerShell\\v1.0\\powershell.exe", root);
        swprintf(cmd, MAX_PATH * 4,
                 L"\"%ls\" -NoProfile -ExecutionPolicy Bypass -WindowStyle Hidden -File \"%ls\"",
                 psexe, ps1);
        memset(&si, 0, sizeof(si)); si.cb = sizeof(si);
        memset(&pi, 0, sizeof(pi));
        if (!CreateProcessW(psexe, cmd, NULL, NULL, FALSE, CREATE_NO_WINDOW, NULL, NULL, &si, &pi)) {
            upd_copy(g_upd_err, 256, L"无法启动更新脚本");
            if (g_app) PostMessageW(g_app, WM_APP_UPD, 3, 0);
            return 0;
        }
        CloseHandle(pi.hThread);
        CloseHandle(pi.hProcess);
    }
    /* 这里是工作线程：不能直接调 upd_push（内部 ExecuteScript 是 WebView2/STA 调用，upd_push 还用了静态缓冲）。
       交给 UI 线程去推「extracting」状态（WM_APP_UPD 4），再发退出消息（2）。 */
    if (g_app) {
        PostMessageW(g_app, WM_APP_UPD, 4, 0);
        Sleep(400);
        PostMessageW(g_app, WM_APP_UPD, 2, 0);
    }
    return 0;
}

/* v6.0：页面求值桥 —— 草稿纸 / 批量计算 / 卡片图 都走这里，复用底栏同一套解析器 */
static int cli_one(const wchar_t *expr, int json, wchar_t *ol, int oc);

/* v6.3：前向声明（这些函数定义在后面） */
static int bar_command(const wchar_t *in, wchar_t *out, int ocap);
static void vars_push_page(void);
static void hist_push_page(void);
static void hist_star_toggle(const wchar_t *e);
static void hist_remove(const wchar_t *e);
static void hist_set_cap(int n);
/* v6.3：保存请求通用入口（kind：0 xlsx / 1 csv / 2 md / 3 txt） */
static void pend_save(const wchar_t *msg, int kind) {
    const wchar_t *sep = wcschr(msg, L'|');
    if (!sep) return;
    size_t nl = (size_t)(sep - msg);
    if (nl >= 128) nl = 127;
    wcsncpy(g_pend_name, msg, nl);
    g_pend_name[nl] = 0;
    const wchar_t *data = sep + 1;
    size_t dl = wcslen(data);
    wchar_t *copy = (wchar_t *)malloc((dl + 1) * sizeof(wchar_t));
    if (!copy) return;
    memcpy(copy, data, (dl + 1) * sizeof(wchar_t));
    free(g_pend_b64);
    g_pend_b64 = copy;
    g_pend_kind = kind;
    if (g_app) PostMessageW(g_app, WM_APP_SAVE, 0, 0);
}

static void handle_web_message(const wchar_t *msg) {
    if (!msg) return;
    if (wcsncmp(msg, L"calc|", 5) == 0) {
        const wchar_t *p = msg + 5;
        const wchar_t *sep = wcschr(p, L'|');
        if (!sep) return;
        wchar_t id[16], out[400];
        size_t nl = (size_t)(sep - p);
        if (nl > 15) nl = 15;
        wcsncpy(id, p, nl);
        id[nl] = 0;
        int rc = cli_one(sep + 1, 0, out, 400);
        wchar_t wm[900];
        swprintf(wm, 900, L"calcres|%ls|%d|%ls", id, rc == 0 ? 1 : 0, out);
        if (g_webview) g_webview->lpVtbl->PostWebMessageAsString(g_webview, wm);
        return;
    }
    if (wcsncmp(msg, L"page-log|", 9) == 0) {
        if (msg[9]) diag_log(L"[页面] %ls", msg + 9);
        return;
    }
    if (!wcscmp(msg, L"cst-get")) {
        /* v6.0：把常数库整份推给页面（行格式 name=v,dl,dm,dt|显示单位） */
        cst_load();
        wchar_t out[4096];
        int k = 0;
        for (int i = 0; i < g_cst_n; i++) {
            wchar_t pl[64], gr[96], un[48];
            Q qq = g_cst[i].q;
            q_display(&qq, pl, 64, gr, 96, un, 48);
            k += swprintf(out + k, (size_t)(4096 - k), L"%ls|%.10g,%d,%d,%d|%ls%ls%ls\n",
                          g_cst[i].name, qq.v, qq.dl, qq.dm, qq.dt, gr, un[0] ? L" " : L"", un);
            if (k > 3900) break;
        }
        wchar_t wm[5200];
        swprintf(wm, 5200, L"cst|%ls", out);
        if (g_webview) g_webview->lpVtbl->PostWebMessageAsString(g_webview, wm);
        return;
    }
    if (wcsncmp(msg, L"cst-save|", 9) == 0) {
        /* 页面发来新的常数表（同名覆盖/新增），写成 constants.txt 并立即重读 */
        if (!g_dict_path[0]) { init_paths(); }
        wchar_t p[MAX_PATH * 2 + 64];
        wcsncpy(p, g_dict_path, MAX_PATH * 2 + 30);
        p[MAX_PATH * 2 + 30] = 0;
        wchar_t *sl = wcsrchr(p, L'\\');
        if (sl) sl[1] = 0; else p[0] = 0;
        if (p[0]) {
            wcscat(p, L"constants.txt");
            FILE *f = _wfopen(p, L"wb");
            if (f) {
                char b[8192];
                int bn = WideCharToMultiByte(CP_UTF8, 0, msg + 9, -1, b, sizeof(b) - 1, NULL, NULL);
                if (bn > 0) { b[bn - 1] = 0; fwrite(b, 1, (size_t)(bn - 1), f); }
                fwrite("\r\n", 1, 2, f);
                fclose(f);
            }
        }
        g_cst_loaded = 0;
        cst_load();
        return;
    }
    if (!wcscmp(msg, L"uc-get-dict")) {
        dict_send();
        return;
    }
    if (wcsncmp(msg, L"panel-resize|", 13) == 0) {
        panel_resize_msg(msg);
        return;
    }
    if (!wcscmp(msg, L"get-theme")) {
        theme_push_page();
        return;
    }
    if (!wcscmp(msg, L"get-pin")) {
        pin_push_page();
        return;
    }
    if (!wcscmp(msg, L"get-recent")) {
        g_page_ready = 1;
        recent_push_page();
        if (g_pend_help) {
            g_pend_help = 0;
            webview_exec(L"window.__ecShowHelp&&window.__ecShowHelp()");
        }
        if (g_pend_open_path[0]) {
            wchar_t p[MAX_PATH * 2];
            wcsncpy(p, g_pend_open_path, MAX_PATH * 2 - 1);
            p[MAX_PATH * 2 - 1] = 0;
            g_pend_open_path[0] = 0;
            do_open_path(p, 1);
        }
        return;
    }
    if (wcsncmp(msg, L"open-recent|", 12) == 0) {
        int idx = _wtoi(msg + 12);
        if (idx >= 0 && idx < g_recent_n) do_open_path(g_recent[idx], 1);
        return;
    }
    if (wcsncmp(msg, L"save-csv|", 9) == 0) { pend_save(msg + 9, 1); return; }
    if (wcsncmp(msg, L"save-md|", 8) == 0) { pend_save(msg + 8, 2); return; }
    if (wcsncmp(msg, L"save-txt|", 9) == 0) { pend_save(msg + 9, 3); return; }
    if (wcsncmp(msg, L"set-pin|", 8) == 0) {
        int on = msg[8] == L'1';
        if (on != g_pinned) {
            g_pinned = on;
            cfg_save_pin(g_pinned);
        }
        pin_push_page();
        if (g_app) InvalidateRect(g_bar, NULL, FALSE);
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
    if (!wcscmp(msg, L"upd-get")) {
        upd_push_stored();
        return;
    }
    if (!wcscmp(msg, L"upd-check")) {
        upd_manual_check();
        return;
    }
    if (!wcscmp(msg, L"upd-install")) {
        upd_start_install();
        return;
    }
    if (!wcscmp(msg, L"upd-dismiss")) {
        g_upd_show_on = 0;
        return;
    }
    if (wcsncmp(msg, L"upd-skip|", 9) == 0) {
        reg_set_sz(L"UpdSkip", msg + 9);
        g_upd_show_on = 0;
        return;
    }
    if (wcsncmp(msg, L"upd-snooze|", 11) == 0) {
        wchar_t td[32];
        upd_today(td, 32);
        reg_set_sz(L"UpdSnooze", td);
        g_upd_show_on = 0;
        return;
    }
    if (wcsncmp(msg, L"save-xlsx|", 10) == 0) { pend_save(msg + 10, 0); return; }
    /* v6.3：变量 / 函数管理器（改、删、记忆指令都走底栏同一套命令解析） */
    if (!wcscmp(msg, L"vars-get")) { vars_push_page(); return; }
    if (wcsncmp(msg, L"varcmd|", 7) == 0) {
        wchar_t out[300] = L"";
        bar_command(msg + 7, out, 300);
        vars_push_page();
        wchar_t wm[400];
        swprintf(wm, 400, L"varsmsg|%ls", out);
        if (g_webview) g_webview->lpVtbl->PostWebMessageAsString(g_webview, wm);
        return;
    }
    if (wcsncmp(msg, L"varimport|", 10) == 0) {
        /* 多行导入：一行一条（a=3m / def f(x)=x*2），逐行走底栏命令解析 */
        wchar_t buf[4096];
        wcsncpy(buf, msg + 10, 4095);
        buf[4095] = 0;
        wchar_t out[300] = L"";
        int cnt = 0;
        wchar_t *p = buf;
        while (*p) {
            wchar_t *e = wcschr(p, L'\n');
            if (e) *e = 0;
            size_t l = wcslen(p);
            while (l && (p[l - 1] == L'\r' || p[l - 1] == L' ' || p[l - 1] == L'\t')) p[--l] = 0;
            if (*p) { bar_command(p, out, 300); cnt++; }
            if (!e) break;
            p = e + 1;
        }
        vars_push_page();
        wchar_t wm[400];
        swprintf(wm, 400, L"varsmsg|已导入 %d 行", cnt);
        if (g_webview) g_webview->lpVtbl->PostWebMessageAsString(g_webview, wm);
        return;
    }
    /* v6.3：历史面板（搜索 / 收藏置顶 / 条数上限） */
    if (!wcscmp(msg, L"hist-get")) { hist_push_page(); return; }
    if (wcsncmp(msg, L"hist-star|", 10) == 0) { hist_star_toggle(msg + 10); hist_push_page(); return; }
    if (wcsncmp(msg, L"hist-del|", 9) == 0) { hist_remove(msg + 9); hist_push_page(); return; }
    if (wcsncmp(msg, L"hist-use|", 9) == 0) {
        if (g_edit) SetWindowTextW(g_edit, msg + 9);
        g_hist_idx = -1;
        return;
    }
    if (wcsncmp(msg, L"hist-limit|", 11) == 0) { hist_set_cap(_wtoi(msg + 11)); hist_push_page(); return; }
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
        if (!env_done || !eh) { if (env_done) CloseHandle(env_done); if (eh) free(eh); goto out; }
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
            CloseHandle(env_done);
            env_rel(eh);
            goto out;
        }
        {
            BOOL env_ok = pump_until(env_done, 15000);
            if (env_ok) CloseHandle(env_done);   /* 回调已到：关事件；超时则事件留给可能迟到的回调 */
            if (!env_ok || !eh->env) {
                MessageBoxW(g_bar, L"WebView2 Runtime \u4e0d\u53ef\u7528\u6216\u8d85\u65f6\u3002\n"
                            L"\u8bf7\u5b89\u88c5 WebView2 Runtime \u540e\u91cd\u8bd5\uff1a\n"
                            L"https://developer.microsoft.com/microsoft-edge/webview2/",
                            L"Excel \u8ba1\u7b97\u5668", MB_OK | MB_ICONERROR);
                if (env_ok) env_rel(eh);   /* 回调已到：丢掉我们自己的引用，运行时用完自动 free */
                goto out;
            }
            g_env = eh->env;
            env_rel(eh);
        }
    }

    {
        HANDLE ctrl_done = CreateEventW(NULL, TRUE, FALSE, NULL);
        struct CtrlHandler *ch = (struct CtrlHandler *)calloc(1, sizeof(*ch));
        if (!ctrl_done || !ch) { if (ctrl_done) CloseHandle(ctrl_done); if (ch) free(ch); goto out; }
        ch->vtbl = (const void **)ctrl_vtbl;
        ch->refs = 1;
        ch->done = ctrl_done;
        HRESULT hr = g_env->lpVtbl->CreateCoreWebView2Controller(
            g_env, g_panel, (ICoreWebView2CreateCoreWebView2ControllerCompletedHandler *)ch);
        if (FAILED(hr) && hr != E_PENDING) {
            MessageBoxW(g_bar, L"WebView2 \u63a7\u5236\u5668\u521b\u5efa\u5931\u8d25\u3002", L"Excel \u8ba1\u7b97\u5668", MB_OK | MB_ICONERROR);
            CloseHandle(ctrl_done);
            ctrl_rel(ch);
            goto out;
        }
        {
            BOOL ctrl_ok = pump_until(ctrl_done, 15000);
            if (ctrl_ok) CloseHandle(ctrl_done);
            if (!ctrl_ok || !ch->ctrl) {
                MessageBoxW(g_bar, L"WebView2 \u63a7\u5236\u5668\u521b\u5efa\u8d85\u65f6\u3002", L"Excel \u8ba1\u7b97\u5668", MB_OK | MB_ICONERROR);
                if (ctrl_ok) ctrl_rel(ch);
                goto out;
            }
            g_controller = ch->ctrl;
            ctrl_rel(ch);
        }
    }

    g_controller->lpVtbl->put_IsVisible(g_controller, TRUE);
    /* 允许把文件从资源管理器拖进面板（网页里用 HTML5 drop 接收） */
    {
        ICoreWebView2Controller4 *c4 = NULL;
        if (SUCCEEDED(g_controller->lpVtbl->QueryInterface(g_controller, &IID_ICoreWebView2Controller4, (void **)&c4)) && c4) {
            c4->lpVtbl->put_AllowExternalDrop(c4, TRUE);
            c4->lpVtbl->Release(c4);
        }
    }
    if (FAILED(g_controller->lpVtbl->get_CoreWebView2(g_controller, &g_webview)) || !g_webview) goto out;
    if (SUCCEEDED(g_webview->lpVtbl->QueryInterface(g_webview, &IID_ICoreWebView2_19, (void **)&g_webview19)) && g_webview19)
        set_mem_level(0);
    else
        g_webview19 = NULL;
    /* 深色主题下 WebView2 默认背景是白的：设成与页面同色，加载/切换时不闪白 */
    {
        ICoreWebView2Controller2 *c2 = NULL;
        if (SUCCEEDED(g_controller->lpVtbl->QueryInterface(g_controller, &IID_ICoreWebView2Controller2, (void **)&c2)) && c2) {
            g_ctrl2 = c2;
            webview_bg_update();
        }
    }
    /* 页面脚本运行前就写好宿主主题（页面首帧直接是对的主题，不用等 get-theme 回来） */
    {
        wchar_t js[220];
        swprintf(js, 220, L"(function(){var t={dark:%d,accent:\"#%02x%02x%02x\"};window.__EC_HOST_THEME=t;"
                 L"try{document.documentElement.setAttribute('data-theme',t.dark?'dark':'light')}catch(e){}})();",
                 g_theme.dark, GetRValue(g_theme.accent), GetGValue(g_theme.accent), GetBValue(g_theme.accent));
        g_webview->lpVtbl->AddScriptToExecuteOnDocumentCreated(g_webview, js, NULL);
    }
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


/* ==================== v6.0：变量 / 自定义函数 / 记忆 的持久化 ==================== */
static void q_display(const Q *q, wchar_t *plain, int pcap, wchar_t *grp, int gcap, wchar_t *uname, int ucap);

static void vars_save(void) {
    wchar_t buf[1600];
    buf[0] = 0;
    int o = 0;
    for (int i = 0; i < g_vars_n; i++) {
        if (!g_vars[i].def[0]) continue;
        if (o + (int)wcslen(g_vars[i].name) + (int)wcslen(g_vars[i].def) + 12 >= 1590) break;
        o += swprintf(buf + o, (size_t)(1600 - o), L"%ls=%ls\n", g_vars[i].name, g_vars[i].def);
        if (o < 0) break;
    }
    reg_set_sz(L"Vars", buf);
}
static void vars_load(void) {
    wchar_t buf[1600];
    g_vars_n = 0;
    if (!reg_get_sz(L"Vars", buf, 1600) || !buf[0]) return;
    wchar_t *p = buf;
    while (*p) {
        wchar_t *nl = wcschr(p, L'\n');
        if (nl) *nl = 0;
        wchar_t nm[32];
        const wchar_t *rhs = NULL;
        if (assign_split(p, nm, 32, &rhs)) {
            Q q; wchar_t e[64];
            if (eval_q(rhs, &q, e, 64, NULL, NULL)) var_set(nm, q, rhs);
        }
        if (!nl) break;
        p = nl + 1;
    }
}
static void defs_save(void) {
    wchar_t buf[2000];
    buf[0] = 0;
    int o = 0;
    for (int i = 0; i < g_defs_n; i++) {
        wchar_t one[320];
        int k2 = swprintf(one, 320, L"def %ls(", g_defs[i].name);
        for (int k = 0; k < g_defs[i].np && k2 > 0 && k2 < 300; k++)
            k2 += swprintf(one + k2, (size_t)(320 - k2), L"%ls%ls", k ? L"," : L"", g_defs[i].par[k]);
        if (k2 < 300) k2 += swprintf(one + k2, (size_t)(320 - k2), L")=%ls\n", g_defs[i].body);
        if (k2 <= 0 || o + k2 >= 1990) break;
        memcpy(buf + o, one, ((size_t)k2 + 1) * sizeof(wchar_t));
        o += k2;
    }
    reg_set_sz(L"Defs", buf);
}
static void defs_load(void) {
    wchar_t buf[2000];
    g_defs_n = 0;
    if (!reg_get_sz(L"Defs", buf, 2000) || !buf[0]) return;
    wchar_t *p = buf;
    while (*p) {
        wchar_t *nl = wcschr(p, L'\n');
        if (nl) *nl = 0;
        UserFn f;
        if (def_parse(p, &f)) def_add(&f);
        if (!nl) break;
        p = nl + 1;
    }
}
static Q g_mem;
static int g_mem_ok = 0;
static void mem_save(void) {
    if (!g_mem_ok) { reg_set_sz(L"Mem", L""); return; }
    wchar_t plain[96], grp[128], un[48], t[160];
    q_display(&g_mem, plain, 96, grp, 128, un, 48);
    if (un[0]) swprintf(t, 160, L"%ls %ls", plain, un);
    else { wcsncpy(t, plain, 159); t[159] = 0; }
    reg_set_sz(L"Mem", t);
}
static void mem_load(void) {
    wchar_t t[160];
    g_mem_ok = 0;
    if (!reg_get_sz(L"Mem", t, 160) || !t[0]) return;
    Q q; wchar_t e[64];
    if (eval_q(t, &q, e, 64, NULL, NULL)) { g_mem = q; g_mem_ok = 1; }
}

/* v6.3：把变量 / 自定义函数 / 记忆推给页面「变量」页签（行用 \t 分隔，避免和 | 位运算冲突） */
static void vars_push_page(void) {
    static wchar_t out[6144];
    int k = 0;
    out[0] = 0;
    {
        wchar_t plain[96], grp[128], un[48];
        if (g_mem_ok) {
            q_display(&g_mem, plain, 96, grp, 128, un, 48);
            k += swprintf(out + k, (size_t)(6144 - k), L"m\t%ls%ls%ls\n", grp, un[0] ? L" " : L"", un);
        } else {
            k += swprintf(out + k, (size_t)(6144 - k), L"m\t\n");
        }
    }
    for (int i = 0; i < g_vars_n && k < 5600; i++) {
        wchar_t plain[96], grp[128], un[48];
        q_display(&g_vars[i].q, plain, 96, grp, 128, un, 48);
        k += swprintf(out + k, (size_t)(6144 - k), L"v\t%ls\t%ls\t%ls%ls%ls\n",
                      g_vars[i].name, g_vars[i].def, grp, un[0] ? L" " : L"", un);
    }
    for (int i = 0; i < g_defs_n && k < 5600; i++) {
        wchar_t ps[64];
        int o = 0;
        ps[0] = 0;
        for (int j = 0; j < g_defs[i].np && o < 56; j++)
            o += swprintf(ps + o, (size_t)(64 - o), L"%ls%ls", j ? L"," : L"", g_defs[i].par[j]);
        k += swprintf(out + k, (size_t)(6144 - k), L"f\t%ls\t%ls\t%ls\n", g_defs[i].name, ps, g_defs[i].body);
    }
    wchar_t wm[6300];
    swprintf(wm, 6300, L"vars|%ls", out);
    if (g_webview) g_webview->lpVtbl->PostWebMessageAsString(g_webview, wm);
}

/* ==================== 多屏：目标屏 / DPI / 配置 ==================== */
typedef HRESULT (WINAPI *GetDpiForMonitorFn)(HMONITOR, int, UINT *, UINT *);

static void ui_fonts_update(void) {
    int h = 0;
    if (g_bar) {
        RECT rc;
        GetClientRect(g_bar, &rc);
        h = rc.bottom;
    }
    int px = bar_fit_font_px(h);
    g_font_eff_px = px;
    if (g_font_ui) { DeleteObject(g_font_ui); g_font_ui = NULL; }
    g_font_ui = CreateFontW(-DP(px), 0, 0, 0, FW_NORMAL, 0, 0, 0, DEFAULT_CHARSET,
                            0, 0, CLEARTYPE_QUALITY, 0, L"Microsoft YaHei");
    if (g_edit) SendMessageW(g_edit, WM_SETFONT, (WPARAM)g_font_ui, TRUE);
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

static void cfg_save_pin(int on) {
    HKEY k;
    if (RegCreateKeyExW(HKEY_CURRENT_USER, CFG_KEY, 0, NULL, 0, KEY_SET_VALUE, NULL, &k, NULL) != ERROR_SUCCESS)
        return;
    DWORD v = on ? 1 : 0;
    RegSetValueExW(k, L"Pinned", 0, REG_DWORD, (const BYTE *)&v, sizeof(v));
    RegCloseKey(k);
}

static void cfg_load_pin(void) {
    DWORD v = 0;
    g_pinned = 0;
    if (reg_read_dword(CFG_KEY, L"Pinned", &v)) g_pinned = v ? 1 : 0;
}

/* 底栏固定落位侧：首次自动选一次（左侧放得下就放左侧，否则右侧通知区旁），之后不再自动换边 */
static void cfg_save_side(int side) {
    HKEY k;
    if (RegCreateKeyExW(HKEY_CURRENT_USER, CFG_KEY, 0, NULL, 0, KEY_SET_VALUE, NULL, &k, NULL) != ERROR_SUCCESS)
        return;
    DWORD v = (DWORD)side;
    RegSetValueExW(k, L"BarSide", 0, REG_DWORD, (const BYTE *)&v, sizeof(v));
    RegDeleteValueW(k, L"BarX"); /* 旧版落点记忆，已弃用 */
    RegCloseKey(k);
}

static void cfg_load_side(void) {
    DWORD v = 0;
    g_bar_side = 0;
    if (reg_read_dword(CFG_KEY, L"BarSide", &v) && (v == 1 || v == 2)) g_bar_side = (int)v;
}

static void cfg_save_dword(const wchar_t *name, DWORD v) {
    HKEY k;
    if (RegCreateKeyExW(HKEY_CURRENT_USER, CFG_KEY, 0, NULL, 0, KEY_SET_VALUE, NULL, &k, NULL) != ERROR_SUCCESS)
        return;
    RegSetValueExW(k, name, 0, REG_DWORD, (const BYTE *)&v, sizeof(v));
    RegCloseKey(k);
}

/* ---------- v5.9：底栏结果格式 / 计算历史 / 实时预览 ---------- */
static void fmt_group_raw(const wchar_t *raw, wchar_t *out, int cap, int group) {
    if (cap <= 0) return;
    if (!group || wcschr(raw, L'e') || wcschr(raw, L'E')) {
        wcsncpy(out, raw, (size_t)cap - 1);
        out[cap - 1] = 0;
        return;
    }
    const wchar_t *p = raw;
    int o = 0;
    if (*p == L'-') { if (o + 1 < cap) out[o++] = *p; p++; }
    const wchar_t *dot = wcschr(p, L'.');
    int ilen = dot ? (int)(dot - p) : (int)wcslen(p);
    for (int i = 0; i < ilen && o + 2 < cap; i++) {
        out[o++] = p[i];
        int rem = ilen - i - 1;
        if (rem > 0 && rem % 3 == 0) out[o++] = L',';
    }
    if (dot) {
        for (const wchar_t *q = dot; *q && o + 1 < cap; q++) out[o++] = *q;
    }
    out[o] = 0;
}

static void fmt_num_str(double v, wchar_t *out, int cap, int group) {
    wchar_t raw[64];
    swprintf(raw, 64, L"%.*g", g_prec, v);
    fmt_group_raw(raw, out, cap, group);
}

/* v6.0：固定小数位（#8 结果精度控制） */
static void fmt_fixed(double v, wchar_t *out, int cap, int dec, int group) {
    wchar_t raw[96];
    swprintf(raw, 96, L"%.*f", dec, v);
    fmt_group_raw(raw, out, cap, group);
}

static void hist_save(void) {
    static wchar_t buf[HIST_MAX * 162 + 8];
    int o = 0;
    buf[0] = 0;
    for (int i = 0; i < g_hist_n; i++) {
        size_t l = wcslen(g_hist[i]);
        if (i && o + 1 < HIST_MAX * 162 + 4) buf[o++] = L'\n';
        if (o + (int)l >= HIST_MAX * 162 + 4) break;
        memcpy(buf + o, g_hist[i], l * sizeof(wchar_t));
        o += (int)l;
        buf[o] = 0;
    }
    reg_set_sz(L"Hist", buf);
}

static int hist_cap_clamp(int n);
static void hist_cap_load(void);
static void hist_star_load(void);
static void hist_load(void) {
    static wchar_t buf[HIST_MAX * 162 + 8];
    g_hist_n = 0;
    g_hist_idx = -1;
    hist_cap_load();
    hist_star_load();
    if (!reg_get_sz(L"Hist", buf, HIST_MAX * 162 + 8)) return;
    wchar_t *p = buf;
    while (*p && g_hist_n < g_hist_cap) {
        wchar_t *e = wcschr(p, L'\n');
        if (e) *e = 0;
        if (*p) {
            wcsncpy(g_hist[g_hist_n], p, 159);
            g_hist[g_hist_n][159] = 0;
            g_hist_n++;
        }
        if (!e) break;
        p = e + 1;
    }
}

static void hist_push(const wchar_t *expr) {
    if (!expr || !expr[0]) return;
    if (g_hist_n > 0 && !wcscmp(g_hist[0], expr)) { g_hist_idx = -1; return; }
    int n = g_hist_n < g_hist_cap ? g_hist_n : g_hist_cap - 1;
    for (int i = n; i > 0; i--) memcpy(g_hist[i], g_hist[i - 1], sizeof(g_hist[0]));
    wcsncpy(g_hist[0], expr, 159);
    g_hist[0][159] = 0;
    if (g_hist_n < g_hist_cap) g_hist_n++;
    g_hist_idx = -1;
    hist_save();
}

/* ---- v6.3：保留条数 / 收藏 / 删除 / 推送到页面 ---- */
static int hist_cap_clamp(int n) {
    if (n < 20) n = 20;
    if (n > HIST_MAX) n = HIST_MAX;
    return n;
}
static void hist_cap_load(void) {
    DWORD v = 0;
    g_hist_cap = HIST_CAP_DEF;
    if (reg_read_dword(CFG_KEY, L"HistCap", &v) && v) g_hist_cap = hist_cap_clamp((int)v);
}
static void hist_set_cap(int n) {
    n = hist_cap_clamp(n);
    g_hist_cap = n;
    if (g_hist_n > n) g_hist_n = n;
    cfg_save_dword(L"HistCap", (DWORD)n);
    hist_save();
}
static int hist_star_has(const wchar_t *e) {
    for (int i = 0; i < g_hist_star_n; i++) if (!wcscmp(g_hist_star[i], e)) return 1;
    return 0;
}
static void hist_star_save(void) {
    static wchar_t buf[HIST_STAR_MAX * 162 + 8];
    int o = 0;
    buf[0] = 0;
    for (int i = 0; i < g_hist_star_n; i++) {
        size_t l = wcslen(g_hist_star[i]);
        if (i && o + 1 < HIST_STAR_MAX * 162 + 4) buf[o++] = L'\n';
        if (o + (int)l >= HIST_STAR_MAX * 162 + 4) break;
        memcpy(buf + o, g_hist_star[i], l * sizeof(wchar_t));
        o += (int)l;
        buf[o] = 0;
    }
    reg_set_sz(L"HistStar", buf);
}
static void hist_star_load(void) {
    static wchar_t buf[HIST_STAR_MAX * 162 + 8];
    g_hist_star_n = 0;
    if (!reg_get_sz(L"HistStar", buf, HIST_STAR_MAX * 162 + 8)) return;
    wchar_t *p = buf;
    while (*p && g_hist_star_n < HIST_STAR_MAX) {
        wchar_t *e = wcschr(p, L'\n');
        if (e) *e = 0;
        if (*p) {
            wcsncpy(g_hist_star[g_hist_star_n], p, 159);
            g_hist_star[g_hist_star_n][159] = 0;
            g_hist_star_n++;
        }
        if (!e) break;
        p = e + 1;
    }
}
static void hist_star_toggle(const wchar_t *e) {
    if (!e || !e[0]) return;
    for (int i = 0; i < g_hist_star_n; i++) {
        if (!wcscmp(g_hist_star[i], e)) {
            for (int j = i; j + 1 < g_hist_star_n; j++) memcpy(g_hist_star[j], g_hist_star[j + 1], sizeof(g_hist_star[0]));
            g_hist_star_n--;
            hist_star_save();
            return;
        }
    }
    if (g_hist_star_n < HIST_STAR_MAX) {
        wcsncpy(g_hist_star[g_hist_star_n], e, 159);
        g_hist_star[g_hist_star_n][159] = 0;
        g_hist_star_n++;
        hist_star_save();
    }
}
static void hist_remove(const wchar_t *e) {
    if (!e || !e[0]) return;
    for (int i = 0; i < g_hist_n; i++) {
        if (!wcscmp(g_hist[i], e)) {
            for (int j = i; j + 1 < g_hist_n; j++) memcpy(g_hist[j], g_hist[j + 1], sizeof(g_hist[0]));
            g_hist_n--;
            hist_save();
            break;
        }
    }
    for (int i = 0; i < g_hist_star_n; i++) {
        if (!wcscmp(g_hist_star[i], e)) {
            for (int j = i; j + 1 < g_hist_star_n; j++) memcpy(g_hist_star[j], g_hist_star[j + 1], sizeof(g_hist_star[0]));
            g_hist_star_n--;
            hist_star_save();
            break;
        }
    }
}
static void hist_push_page(void) {
    static wchar_t out[HIST_MAX * 168 + 64];
    int k = 0;
    k += swprintf(out + k, (size_t)(HIST_MAX * 168 + 64 - k), L"cap\t%d\n", g_hist_cap);
    for (int i = 0; i < g_hist_n && k < HIST_MAX * 168 - 200; i++)
        k += swprintf(out + k, (size_t)(HIST_MAX * 168 + 64 - k), L"%d\t%ls\n", hist_star_has(g_hist[i]), g_hist[i]);
    wchar_t *wm = (wchar_t *)malloc((size_t)(k + 8) * sizeof(wchar_t));
    if (!wm) return;
    swprintf(wm, (size_t)(k + 8), L"hist|%ls", out);
    if (g_webview) g_webview->lpVtbl->PostWebMessageAsString(g_webview, wm);
    free(wm);
}

/* 显示行数（1/2，默认 2）、字号（0=自动，其余为逻辑 px）、位置是否用户指定 */
static void cfg_save_rows(int rows) { cfg_save_dword(L"Rows", (DWORD)(rows == 1 ? 1 : 2)); }
static void cfg_save_font_px(int px) { cfg_save_dword(L"FontPx", (DWORD)(px > 0 ? px : 0)); }
static void cfg_save_side_lock(int lock) { cfg_save_dword(L"SideLock", (DWORD)(lock ? 1 : 0)); }

static void cfg_load_view(void) {
    DWORD v = 0;
    g_rows = 2;
    if (reg_read_dword(CFG_KEY, L"Rows", &v)) g_rows = (v == 1) ? 1 : 2;
    g_font_px = 0;
    if (reg_read_dword(CFG_KEY, L"FontPx", &v) && v) {
        if (v < FONT_PX_MIN) v = FONT_PX_MIN;
        if (v > FONT_PX_MAX) v = FONT_PX_MAX;
        g_font_px = (int)v;
    }
    g_side_lock = 0;
    if (reg_read_dword(CFG_KEY, L"SideLock", &v)) g_side_lock = v ? 1 : 0;
    if (g_side_lock && g_bar_side != 1 && g_bar_side != 2) g_side_lock = 0;

    /* v4.13 首次运行：默认双行后条更窄，重新自动评估一次落位侧（之后仍锁定不改） */
    if (!reg_read_dword(CFG_KEY, L"Migrated413", &v)) {
        g_bar_side = 0;
        g_side_lock = 0;
        cfg_save_side(0);
        cfg_save_side_lock(0);
        cfg_save_dword(L"Migrated413", 1);
    }

    g_prec = 10;
    if (reg_read_dword(CFG_KEY, L"Prec", &v) && (v == 10 || v == 12 || v == 15)) g_prec = (int)v;
    g_group = 0;
    if (reg_read_dword(CFG_KEY, L"Grouping", &v)) g_group = v ? 1 : 0;
    g_fmt = 0;
    if (reg_read_dword(CFG_KEY, L"Fmt", &v) && v <= 2) g_fmt = (int)v;
    g_sum_on = 0;
    g_sum = 0.0;
    {
        wchar_t sb[64];
        if (reg_get_sz(L"Sum", sb, 64) && sb[0]) {
            double sv = wcstod(sb, NULL);
            if (isfinite(sv)) { g_sum = sv; g_sum_on = 1; }
        }
    }
    if (!reg_get_sz(L"FuncUse", g_func_use, (DWORD)(sizeof(g_func_use) / sizeof(wchar_t)))) g_func_use[0] = 0;
    hist_load();
    /* v6.0：变量 / 自定义函数 / 记忆 / 小数位 */
    vars_load();
    defs_load();
    mem_load();
    g_dec = -1;
    if (reg_read_dword(CFG_KEY, L"Dec", &v) && v <= 8) g_dec = (int)v;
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
/* 缓存上次找到的任务栏窗口：overlay_update 每 300ms 都要找一次，原来每次都是 EnumWindows 枚举全系统顶层窗口。
   任务栏被重建（explorer 重启）后旧句柄失效，IsWindow 检查会让它重新枚举。 */
static HWND taskbar_for_monitor(HMONITOR mon) {
    static HWND cache = NULL;
    static HMONITOR cache_mon = NULL;
    if (!mon) return NULL;
    if (cache && cache_mon == mon && IsWindow(cache)) return cache;
    TbFind f;
    f.mon = mon;
    f.hit = NULL;
    EnumWindows(tb_enum_proc, (LPARAM)&f);
    cache = f.hit;
    cache_mon = mon;
    return f.hit;
}

/* ---------- WinRust 任务栏（github.com/Lemxy/WinRust） ----------
 * WinRust 把 explorer 的 Shell_TrayWnd 隐藏掉，自己用顶层窗口 topbar（副屏 topbar_second）
 * 当任务栏，托盘宿主也是它自己的一个 Shell_TrayWnd 窗口。只认 Shell_TrayWnd 会找到那个被
 * 隐藏的旧任务栏 → 底栏被判为"任务栏不可见"而藏起来（"没有工具栏了"）。
 * 适配：把 topbar 当任务栏条带，照 Win11 XAML 任务栏的办法用顶层置顶窗盖在它上面。 */
static int winrust_bar_class(const wchar_t *cls) {
    return !wcscmp(cls, L"topbar") || !wcscmp(cls, L"topbar_second");
}
/* v5.29：虚拟桌面切换时窗口会被 DWM cloaked（IsWindowVisible 仍为真）——据此和 WinRust 同步隐藏 */
static int window_cloaked(HWND h) {
    typedef HRESULT (WINAPI *CloakFn)(HWND, DWORD, void *, DWORD);
    static CloakFn fn = NULL;
    static int tried = 0;
    DWORD c = 0;
    if (!h) return 0;
    if (!tried) {
        tried = 1;
        HMODULE m = LoadLibraryW(L"dwmapi.dll");
        if (m) fn = (CloakFn)(void *)GetProcAddress(m, "DwmGetWindowAttribute");
    }
    if (!fn) return 0;
    if (fn(h, 14 /* DWMWA_CLOAKED */, &c, sizeof(c)) != 0) return 0;
    return c != 0;
}
static int winrust_is_host(HWND h) {
    wchar_t cls[64];
    if (!h || !GetClassNameW(h, cls, 64)) return 0;
    return winrust_bar_class(cls);
}
static const wchar_t *winrust_class_of(HWND h) {
    wchar_t cls[64];
    if (!h || !GetClassNameW(h, cls, 64)) return L"?";
    if (!wcscmp(cls, L"topbar")) return L"topbar";
    if (!wcscmp(cls, L"topbar_second")) return L"topbar_second";
    return L"other";
}
typedef struct { HMONITOR mon; HWND hit; } WrFind;
static BOOL CALLBACK wr_enum_proc(HWND h, LPARAM lp) {
    WrFind *f = (WrFind *)lp;
    if (!IsWindowVisible(h) || window_cloaked(h)) return TRUE;
    wchar_t cls[64];
    if (!GetClassNameW(h, cls, 64) || !winrust_bar_class(cls)) return TRUE;
    RECT r;
    if (!GetWindowRect(h, &r) || r.right - r.left <= 0 || r.bottom - r.top <= 0) return TRUE;
    if (MonitorFromWindow(h, MONITOR_DEFAULTTONEAREST) == f->mon) { f->hit = h; return FALSE; }
    return TRUE;
}
/* v5.29：每块屏分别缓存各自的条带窗口（顶栏 topbar / 副屏 topbar_second 各一个窗口）。
   之前只缓存一块屏，多屏切换时就退化成每秒重新枚举。 */
typedef struct { HMONITOR mon; HWND hwnd; } WrHostSlot;
static WrHostSlot g_wr_hosts[8];
static DWORD g_wr_next_scan;
static HWND winrust_bar_for_monitor(HMONITOR mon) {
    int i, slot = -1;
    DWORD now;
    if (!mon) return NULL;
    for (i = 0; i < 8; i++) {
        if (g_wr_hosts[i].mon == mon) { slot = i; break; }
    }
    if (slot >= 0 && g_wr_hosts[slot].hwnd) {
        HWND h = g_wr_hosts[slot].hwnd;
        if (IsWindow(h) && IsWindowVisible(h) && !window_cloaked(h)) return h;
        g_wr_hosts[slot].hwnd = NULL;   /* 缓存失效（WinRust 退出/隐藏/切了虚拟桌面）：立即重扫 */
        g_wr_next_scan = 0;
    }
    now = GetTickCount();
    if (now < g_wr_next_scan) {
        /* 曾在自动隐藏中消失的条带 300ms 再找；整机没 WinRust 时 1 秒找一次，别每 300ms EnumWindows */
        return NULL;
    }
    {
        WrFind f;
        f.mon = mon;
        f.hit = NULL;
        EnumWindows(wr_enum_proc, (LPARAM)&f);
        if (slot < 0) {
            for (i = 0; i < 8; i++) {
                if (!g_wr_hosts[i].mon && !g_wr_hosts[i].hwnd) { slot = i; break; }
            }
            if (slot < 0) { slot = 0; }
            g_wr_hosts[slot].mon = mon;
            g_wr_hosts[slot].hwnd = NULL;
        }
        g_wr_hosts[slot].hwnd = f.hit;
        g_wr_next_scan = now + (f.hit ? 300 : 1000);
        return f.hit;
    }
}
/* 目标屏上的"任务栏条带"：有 WinRust 用它，否则用系统任务栏 */
static HWND bar_host_for_monitor(HMONITOR mon) {
    HWND w = winrust_bar_for_monitor(mon);
    return w ? w : taskbar_for_monitor(mon);
}

/* ==================== 底边栏（AppBar） ==================== */
/* 输入框/结果/复制按钮的几何：绘制、布局、点击、悬停共用一份。
 * 无结果时结果区收起、无结果时复制按钮不占位，输入框自动加宽。 */
typedef struct {
    int rows;                 /* 1=单行（输入+结果同行） 2=双行（上行输入、下行结果） */
    int fl, fr, ft, fb;       /* 输入框（圆角细描边）外框 */
    int edit_x, edit_y, edit_w, edit_h;
    int res_x, res_y, res_w, res_h;
    int copy_x, copy_y, copy_w, copy_h;
    int sum_x, sum_y, sum_w, sum_h;   /* v5.30：累计器 Σ 按钮（在复制按钮左侧） */
    int has_res, has_copy, has_sum;
} BarGeom;

static void bar_geom(int w, int h, BarGeom *g) {
    memset(g, 0, sizeof(*g));
    g->rows = bar_rows();
    g->has_res = g_result_text[0] != 0;
    g->has_copy = g_last_result[0] != 0;
    g->has_sum = g_sum_on || g_last_result[0] != 0;
    int pad = DP(6);
    g->sum_w = g->has_sum ? DP(30) : 0;
    g->copy_w = DP(COPY_W);
    g->fl = pad;
    g->fr = w - pad - (g->has_copy ? g->copy_w + DP(3) : 0) - (g->has_sum ? g->sum_w + DP(3) : 0);
    g->sum_x = g->fr + DP(3);
    g->copy_x = g->fr + DP(3) + (g->has_sum ? g->sum_w + DP(3) : 0);

    int inner_l = g->fl + DP(8), inner_r = g->fr - DP(8);
    int avail = inner_r - inner_l;
    if (avail < DP(EDIT_MIN_W)) avail = DP(EDIT_MIN_W);

    if (g->rows == 2) {
        /* 双行：整个圆角框贴满条带（上下各留 2px），上行原生 EDIT、下行自绘结果 */
        int pv = DP(2);
        g->ft = pv;
        g->fb = h - pv;
        if (g->fb - g->ft < DP(14)) { g->ft = 0; g->fb = h; }
        g->copy_y = g->ft;
        g->copy_h = g->fb - g->ft;
        g->sum_y = g->copy_y;
        g->sum_h = g->copy_h;

        int top = g->ft + 2;
        int bot = g->fb - 2;
        if (bot - top < 10) { top = g->ft; bot = g->fb; }
        int total = bot - top;
        int gap = DP(1);
        int px = bar_fit_font_px(h);
        int ih = DP(px + 8);
        if (ih > total - gap - 6) ih = (total - gap) * 58 / 100;
        if (ih < 8) ih = 8;
        g->edit_x = inner_l;
        g->edit_w = avail;
        g->edit_y = top;
        g->edit_h = ih;
        g->res_x = inner_l;
        g->res_w = avail;
        g->res_y = top + ih + gap;
        g->res_h = bot - g->res_y;
        if (g->res_h < 6) g->res_h = 6;
        return;
    }

    g->ft = (h - DP(FIELD_H)) / 2;
    if (g->ft < 0) g->ft = 0;
    g->fb = g->ft + DP(FIELD_H);
    g->copy_y = g->ft;
    g->copy_h = g->fb - g->ft;
    g->sum_y = g->copy_y;
    g->sum_h = g->copy_h;

    if (g->has_res) {
        int rw = DP(RES_W);
        int ew = avail - rw - DP(6);
        if (ew < DP(EDIT_KEEP_W)) {
            /* 先压结果区，保住输入框 */
            rw = avail - DP(EDIT_KEEP_W) - DP(6);
            if (rw < DP(RES_MIN_W)) rw = DP(RES_MIN_W);
            if (rw > avail * 6 / 10) rw = avail * 6 / 10;
            ew = avail - rw - DP(6);
            if (ew < 0) ew = 0;
        }
        g->res_w = rw;
        g->res_x = inner_r - rw;
        g->edit_x = inner_l;
        g->edit_w = ew;
    } else {
        g->res_w = 0;
        g->res_x = inner_r;
        g->edit_x = inner_l;
        g->edit_w = avail;
    }
    g->edit_y = g->ft + (DP(FIELD_H) - DP(EDIT_H)) / 2;
    g->edit_h = DP(EDIT_H);
    g->res_y = g->ft;
    g->res_h = g->fb - g->ft;
}

/* 悬停命中：2=复制按钮；其余（输入框以外露出的底栏区域）都是可拖动区 */
static int bar_hit_button(const BarGeom *g, int x, int y) {
    if (g->has_sum && x >= g->sum_x && x < g->sum_x + g->sum_w &&
        y >= g->sum_y && y < g->sum_y + g->sum_h) return 5;
    if (g->has_copy && x >= g->copy_x && x < g->copy_x + g->copy_w &&
        y >= g->copy_y && y < g->copy_y + g->copy_h) return 2;
    /* 点结果区也能复制（有可复制结果时） */
    if (g->has_copy && g->has_res && g->res_w > 0 &&
        x >= g->res_x && x < g->res_x + g->res_w &&
        y >= g->res_y && y < g->res_y + g->res_h) return 3;
    return 4;
}

static void bar_layout(void) {
    if (!g_bar || !g_edit) return;
    RECT rc;
    GetClientRect(g_bar, &rc);
    if (bar_fit_font_px(rc.bottom) != g_font_eff_px) ui_fonts_update(); /* 双行条带高度变化时字号收敛 */
    BarGeom g;
    bar_geom(rc.right, rc.bottom, &g);
    MoveWindow(g_edit, g.edit_x, g.edit_y, g.edit_w, g.edit_h, TRUE);
    /* 子窗口一移动，父窗口空出来的区域不会自动重绘，必须整条作废重画，否则留下旧位置残影 */
    InvalidateRect(g_bar, NULL, TRUE);
}

/* 覆盖任务栏时给窗口做个柔和的小圆角（背景色与任务栏一致，只削掉四角）。
 * v5.29：在 WinRust 条带上时圆角跟它的主题走——按钮圆角 8dp（win7 7dp）、直角样式(square/win98/terminal)不削角、
 *        悬浮条(dock/oxid/floating)按胶囊（半径 = 高的一半）。 */
static void bar_round_region(void) {
    if (!g_bar) return;
    RECT rc;
    GetClientRect(g_bar, &rc);
    if (g_overlay && rc.right > 0 && rc.bottom > 0) {
        int dia;
        wr_cfg_load(0);
        if (g_taskbar && winrust_is_host(g_taskbar)) {
            if (g_wr.square) dia = 0;
            else if (g_wr.side == 0 && (g_wr.style == 2 || g_wr.style == 11 || g_wr.floating || g_wr.float_dock)) dia = rc.bottom;
            else dia = DP(g_wr.radius_dp * 2);
        } else {
            dia = DP(10);
        }
        if (dia <= 2) {
            SetWindowRgn(g_bar, NULL, TRUE);
        } else {
            HRGN rgn = CreateRoundRectRgn(0, 0, rc.right + 1, rc.bottom + 1, dia, dia);
            if (rgn) SetWindowRgn(g_bar, rgn, TRUE);
        }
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
    abd.rc.top = abd.rc.bottom - DP(bar_h_base());

    SHAppBarMessage(ABM_QUERYPOS, &abd);
    abd.rc.top = abd.rc.bottom - DP(bar_h_base()); /* 固定高度，贴在被任务栏让出的底边上方 */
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
    int w = DP(bar_w_base());
    if (right_limit - DP(4) < w) w = right_limit - DP(4);
    if (w < DP(bar_min_w())) return 0; /* 横向放不下，交给 AppBar 整条铺开 */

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

/* 覆盖层落位方案（outside=1：条带里放不下，退到了条带相邻位置） */
typedef struct { int side, x, w, top, bottom, outside; } BarPlace;

/* 条带里哪些列是纯空白（没有图标/文字/托盘）：BitBlt 截下条带画面，逐列看竖直方向是否基本同色——
 * 图标/文字所在列颜色起伏大，空白列平坦。自己底栏占住的列算「占用」（看不见条带原内容，不能当空白）。
 * v5.29：① 齿轮区（WinRust 固定在条带左端 sc(6) 起 36dp 宽，GEAR_X=(6,36)）也算占用；
 *        ② 平坦判定从「列内 max-min ≤ 36」改成「与列内主色偏离 > 28 的像素 ≤ 1」：
 *           竖向渐变底/悬停底色也能容忍，抗锯齿边缘的一两个像素不会把整列误判成内容。 */
typedef struct { int x0, x1; } WrRun;

static int wr_scan_runs(const RECT *tr, const RECT *eff, WrRun *runs, int max_runs) {
    int w = eff->right - eff->left, h = eff->bottom - eff->top;
    int n = 0, x, y, edge, run0 = -1;
    int gear_l = tr->left + DP(6), gear_r = tr->left + DP(6 + 36);
    int use_gear = g_wr.gear && (tr->right - tr->left > tr->bottom - tr->top);
    RECT own;
    int own_ok;
    BITMAPINFO bmi;
    void *bits = NULL;
    HDC sdc, mdc;
    HBITMAP bmp;
    HGDIOBJ old;

    if (w < 8 || h < 12 || max_runs < 1) return 0;
    memset(&own, 0, sizeof(own));
    own_ok = g_bar && IsWindowVisible(g_bar) && GetWindowRect(g_bar, &own) &&
             own.bottom > eff->top && own.top < eff->bottom;
    sdc = GetDC(NULL);
    if (!sdc) return 0;
    mdc = CreateCompatibleDC(sdc);
    memset(&bmi, 0, sizeof(bmi));
    bmi.bmiHeader.biSize = sizeof(BITMAPINFOHEADER);
    bmi.bmiHeader.biWidth = w;
    bmi.bmiHeader.biHeight = -h;
    bmi.bmiHeader.biPlanes = 1;
    bmi.bmiHeader.biBitCount = 32;
    bmi.bmiHeader.biCompression = BI_RGB;
    bmp = mdc ? CreateDIBSection(sdc, &bmi, DIB_RGB_COLORS, &bits, NULL, 0) : NULL;
    if (!mdc || !bmp || !bits) {
        if (bmp) DeleteObject(bmp);
        if (mdc) DeleteDC(mdc);
        ReleaseDC(NULL, sdc);
        return 0;
    }
    old = SelectObject(mdc, bmp);
    BitBlt(mdc, 0, 0, w, h, sdc, eff->left, eff->top, SRCCOPY | CAPTUREBLT);
    GdiFlush();

    edge = h / 10;
    if (edge < 2) edge = 2;
    if (edge > h / 3) edge = h / 3;

    for (x = 0; x <= w; x++) {
        int blank = 0;
        if (x < w) {
            int sx = eff->left + x;
            if (own_ok && sx >= own.left && sx < own.right) {
                blank = 0;
            } else if (use_gear && sx >= gear_l - DP(2) && sx < gear_r + DP(2)) {
                blank = 0;
            } else {
                int cnt[3][32];
                long sum[3][32];
                int mr = 0, mg = 0, mb = 0, out = 0, c, k;
                memset(cnt, 0, sizeof(cnt));
                memset(sum, 0, sizeof(sum));
                for (y = edge; y < h - edge; y++) {
                    const unsigned char *px = (const unsigned char *)bits + ((size_t)y * (size_t)w + (size_t)x) * 4;
                    int bb = px[0], gg = px[1], rr = px[2];
                    k = rr >> 3; cnt[0][k]++; sum[0][k] += rr;
                    k = gg >> 3; cnt[1][k]++; sum[1][k] += gg;
                    k = bb >> 3; cnt[2][k]++; sum[2][k] += bb;
                }
                for (c = 0; c < 3; c++) {
                    int best = 0, bk = 0, v;
                    for (k = 0; k < 32; k++) {
                        if (cnt[c][k] > best) { best = cnt[c][k]; bk = k; }
                    }
                    v = best ? (int)(sum[c][bk] / best) : 0;
                    if (c == 0) mr = v; else if (c == 1) mg = v; else mb = v;
                }
                for (y = edge; y < h - edge; y++) {
                    const unsigned char *px = (const unsigned char *)bits + ((size_t)y * (size_t)w + (size_t)x) * 4;
                    int d = px[2] - mr;
                    int d2;
                    if (d < 0) d = -d;
                    d2 = px[1] - mg; if (d2 < 0) d2 = -d2; if (d2 > d) d = d2;
                    d2 = px[0] - mb; if (d2 < 0) d2 = -d2; if (d2 > d) d = d2;
                    if (d > 28) out++;
                }
                blank = out <= 1;
            }
        }
        if (blank) {
            if (run0 < 0) run0 = x;
        } else if (run0 >= 0) {
            if (n < max_runs) {
                runs[n].x0 = eff->left + run0;
                runs[n].x1 = eff->left + x;
                n++;
            }
            run0 = -1;
        }
    }
    SelectObject(mdc, old);
    DeleteObject(bmp);
    DeleteDC(mdc);
    ReleaseDC(NULL, sdc);
    return n;
}

/* WinRust 条带的落位：
 * - 铺满整屏的横向条带（normal/win7/win11/road/tiling…）：放进条带的空白列区间；原位两侧还留白就不动
 *   （图标增减时不去乱跑），否则挑离原位最近的一段空白；条带里放不下就退到条带相邻位置（不压条带内容）。
 * - 内容宽的悬浮条（dock / oxid / floating）：放到它左侧或右侧同一高度。
 * - 竖向条带（side=left/right）：放到它旁边。
 * - 条带被 auto-hide 移出屏幕：返回 0（隐藏底栏）。 */
static int g_wr_dbg_kind, g_wr_dbg_runs; /* 诊断用：0=条带内/1=旁边(竖向)/2=悬浮旁/3=退相邻/4=放不下 */

static int bar_place_winrust_impl(HWND tb, BarPlace *p) {
    RECT tr, eff, mon_r;
    MONITORINFO mi;
    HMONITOR mon;
    int ew, eh, barw, minw, barh, pad, inset;
    int vert_by_cfg;

    if (!GetWindowRect(tb, &tr)) return 0;
    mon = MonitorFromWindow(tb, MONITOR_DEFAULTTONEAREST);
    mi.cbSize = sizeof(mi);
    if (!mon || !GetMonitorInfoW(mon, &mi)) return 0;
    mon_r = mi.rcMonitor;
    /* 只认屏幕上看得见的那一段（auto-hide 滑出/滑入时窗口还在，只是大部分移到了屏外） */
    if (!IntersectRect(&eff, &tr, &mon_r)) return 0;
    ew = eff.right - eff.left;
    eh = eff.bottom - eff.top;
    if (ew < DP(8) || eh < DP(8)) return 0;

    wr_cfg_load(0);
    barw = DP(bar_w_base());
    minw = DP(bar_min_w());
    barh = DP(bar_h_base());
    pad = DP(4);
    /* v5.29：上下内边距按 WinRust 自己的按钮内边距走（4dp，win7 5dp），底栏高度就跟着条带高度走 */
    inset = bar_rows() == 2 ? DP(1) : DP(g_wr.inset_dp);
    if (inset * 2 > eh - DP(18)) inset = DP(1);
    g_wr_dbg_runs = 0;
    g_wr_dbg_kind = 0;
    vert_by_cfg = (g_wr.side == 1 || g_wr.side == 2) && ew <= eh * 2;
    p->outside = 0;
    p->side = 1;

    if (ew <= eh || vert_by_cfg) {
        /* 竖向条带：底栏放它旁边，保持横向 */
        int x, top = eff.top + DP(8);
        if (eff.left - mon_r.left >= barw + DP(8)) x = eff.left - DP(8) - barw;
        else if (mon_r.right - eff.right >= barw + DP(8)) x = eff.right + DP(8);
        else return 0;
        if (top + barh > mon_r.bottom - DP(4)) top = mon_r.bottom - DP(4) - barh;
        if (top < mon_r.top + DP(4)) top = mon_r.top + DP(4);
        g_wr_dbg_kind = 1;
        p->x = x;
        p->w = barw;
        p->top = top;
        p->bottom = top + barh;
        return 1;
    }
    /* v5.29：悬浮条判定按 WinRust 的 dock() 口径（底部条带 + Dock/Mac 样式、floating、float-dock 选项）为主，
     *        宽度比例兜底；只有旁边真的放得下才走「旁边」，否则继续按铺满条带探测空白段 */
    if ((g_wr.side == 0 && (g_wr.style == 2 || g_wr.style == 11 || g_wr.floating || g_wr.float_dock) ||
         tr.right - tr.left < (mon_r.right - mon_r.left) * 7 / 10) &&
        (eff.left - mon_r.left >= barw + DP(8) || mon_r.right - eff.right >= barw + DP(8))) {
        /* 内容宽的悬浮条：放到它左侧或右侧，不盖图标 */
        int x = eff.left - mon_r.left >= barw + DP(8) ? eff.left - DP(8) - barw : eff.right + DP(8);
        g_wr_dbg_kind = 2;
        p->x = x;
        p->w = barw;
        p->top = tr.top + inset;
        p->bottom = tr.bottom - inset;
        return 1;
    }

    {
        WrRun runs[64];
        int nr = wr_scan_runs(&tr, &eff, runs, 64);
        g_wr_dbg_runs = nr;
        RECT br;
        int bar_vis, k, best = -1, bestd = 0x7fffffff, need;

        memset(&br, 0, sizeof(br));
        bar_vis = g_bar && IsWindowVisible(g_bar) && GetWindowRect(g_bar, &br) &&
                  br.bottom > eff.top && br.top < eff.bottom && br.right > eff.left && br.left < eff.right;
        if (bar_vis && br.top >= tr.top - DP(2) && br.bottom <= tr.bottom + DP(2)) {
            int lm = -1, rm = -1, bw = br.right - br.left;
            int bx = br.left, bxe = br.right;
            for (k = 0; k < nr; k++) {
                if (runs[k].x1 == bx) lm = runs[k].x1 - runs[k].x0;
                if (runs[k].x0 == bxe) rm = runs[k].x1 - runs[k].x0;
            }
            if (bx <= eff.left + 1) lm = pad;
            if (bxe >= eff.right - 1) rm = pad;
            /* 两侧都还留白：已稳稳落在空白里，位置不动 */
            if (bw >= minw && lm >= pad && rm >= pad) {
                p->x = bx;
                p->w = bw;
                p->top = tr.top + inset;
                p->bottom = tr.bottom - inset;
                return 1;
            }
        }
        need = minw + 2 * pad;
        for (k = 0; k < nr; k++) {
            int len = runs[k].x1 - runs[k].x0;
            int d = 0;
            if (len < need) continue;
            if (bar_vis) {
                int bc = (br.left + br.right) / 2, rc = (runs[k].x0 + runs[k].x1) / 2;
                d = bc > rc ? bc - rc : rc - bc;
            }
            if (best < 0 || d < bestd) { best = k; bestd = d; }
        }
        if (best >= 0) {
            int len = runs[best].x1 - runs[best].x0;
            int w = barw;
            if (w > len - 2 * pad) w = len - 2 * pad;
            p->x = runs[best].x0 + (len - w) / 2;
            p->w = w;
            p->top = tr.top + inset;
            p->bottom = tr.bottom - inset;
            return 1;
        }
        /* 条带里放不下：退到条带相邻位置（底条上面 / 顶条下面），不压条带内容 */
        {
            int x = eff.left + DP(8);
            if (bar_vis) {
                x = br.left;
                if (x + barw > eff.right - DP(4)) x = eff.right - DP(4) - barw;
                if (x < eff.left + DP(4)) x = eff.left + DP(4);
            }
            if (tr.top - mon_r.top >= barh + DP(4)) { p->top = tr.top - barh; p->bottom = tr.top; }
            else if (mon_r.bottom - tr.bottom >= barh + DP(4)) { p->top = tr.bottom; p->bottom = tr.bottom + barh; }
            else return 0;
            p->x = x;
            p->w = barw;
            p->outside = 1;
            g_wr_dbg_kind = 3;
            return 1;
        }
    }
}

/* v5.29：--diag-winrust 用——落位结果有变化就记一行（宿主 rect、空白段数、选用位置、类型） */
static int bar_place_winrust(HWND tb, BarPlace *p) {
    static RECT ltr, lp;
    static int lok = -1, lkind = -1, lruns = -1;
    static DWORD lsum = 0;
    RECT tr;
    DWORD now = GetTickCount();
    int ok = bar_place_winrust_impl(tb, p);
    int changed;
    if (GetWindowRect(tb, &tr) == 0) memset(&tr, 0, sizeof(tr));
    if (ok) {
        lp.left = p->x; lp.right = p->w; lp.top = p->top; lp.bottom = p->bottom;
    }
    changed = ok != lok || !EqualRect(&tr, &ltr) ||
              (ok && (lp.left != p->x || lp.right != p->w || lp.top != p->top || lp.bottom != p->bottom)) ||
              g_wr_dbg_kind != lkind || g_wr_dbg_runs != lruns;
    if (changed || now - lsum >= 10000) {
        if (ok) {
            wr_diag(L"[place] host=%ls tr=(%d,%d,%d,%d) kind=%d runs=%d → x=%d w=%d y=%d..%d outside=%d",
                    winrust_class_of(tb), (int)tr.left, (int)tr.top, (int)tr.right, (int)tr.bottom,
                    g_wr_dbg_kind, g_wr_dbg_runs, p->x, p->w, p->top, p->bottom, p->outside);
        } else {
            wr_diag(L"[place] host=%ls tr=(%d,%d,%d,%d) kind=%d runs=%d → none",
                    winrust_class_of(tb), (int)tr.left, (int)tr.top, (int)tr.right, (int)tr.bottom,
                    g_wr_dbg_kind, g_wr_dbg_runs);
        }
        ltr = tr; lok = ok; lkind = g_wr_dbg_kind; lruns = g_wr_dbg_runs; lsum = now;
    }
    return ok;
}

/* 计算覆盖层落位：
 * 落位侧只在首次（或拖到另一块屏）自动选一次：左侧空区放得下就左侧，否则通知区左侧；
 * 之后固定在该侧，不因开/关应用导致图标组变化而自动换边（换边=“乱跑”的主要来源）。
 * 位置用固定锚点：左侧=任务栏左端 190px 处（给天气/组件留位，不贴开始按钮），
 * 右侧=右缘贴通知区左侧。宽度固定两档（380 / 260）。 */
static int bar_place_calc(HWND tb, BarPlace *p) {
    RECT tr;
    if (!GetWindowRect(tb, &tr)) return 0;
    if (winrust_is_host(tb)) return bar_place_winrust(tb, p);
    int tw = tr.right - tr.left, th = tr.bottom - tr.top;
    if (tw <= th) return 0; /* 竖向任务栏不覆盖 */
    int barw = DP(bar_w_base()), minw = DP(bar_min_w());

    /* 左侧范围 [tr.left+190, Start.left-12] */
    RECT sr;
    int have_start = 0, start_lim = 0;
    HWND st = FindWindowExW(tb, NULL, L"Start", NULL);
    if (st && GetWindowRect(st, &sr) && sr.right > sr.left) {
        have_start = 1;
        start_lim = sr.left - DP(12);
    }
    int left_l = tr.left + DP(190);
    int fits_left = have_start && (start_lim - left_l) >= minw;

    /* 右侧范围 [右界, TrayNotifyWnd.left-6] */
    int right_r = tr.right - DP(6);
    RECT nr;
    HWND tray = FindWindowExW(tb, NULL, L"TrayNotifyWnd", NULL);
    if (tray && GetWindowRect(tray, &nr)) right_r = nr.left - DP(6);

    /* 落位侧：设置里明确指定就留在该侧（Left/Right）；自动模式则首次选一次后写入，
     * 且自动模式下若原选左侧已放不下则纠回右侧，不来回跳 */
    int side = g_bar_side;
    if (side != 1 && side != 2) {
        side = fits_left ? 1 : 2;
        g_bar_side = side;
        cfg_save_side(side);
    } else if (side == 1 && !fits_left && !g_side_lock) {
        side = 2;
        g_bar_side = 2;
        cfg_save_side(2);
    }

    int lim_l, lim_r;
    if (side == 1) { lim_l = left_l; lim_r = start_lim ? start_lim : left_l + barw; }
    else { lim_l = tr.left + DP(8); lim_r = right_r; }
    int avail = lim_r - lim_l;
    int w, x;
    if (side == 1) {
        if (avail >= barw) { w = barw; x = lim_l; }
        else if (g_side_lock) {
            /* 明确选了左侧：尽量收窄放下，实在放不下就贴着开始按钮（盖住部分图标），不偷偷换边 */
            w = avail >= minw ? avail : minw;
            x = lim_r - w;
            if (x < tr.left + DP(4)) x = tr.left + DP(4);
        } else { w = barw; x = lim_l; }
    } else {
        w = avail >= barw ? barw : minw;
        x = lim_r - w;
        if (x < tr.left + DP(4)) x = tr.left + DP(4);
    }
    int inset = bar_rows() == 2 ? DP(1) : DP(3); /* 双行只留 1px 边，给两行腾出高度 */

    p->side = side;
    p->x = x;
    p->w = w;
    p->top = tr.top + inset;
    p->bottom = tr.bottom - inset;
    return 1;
}

/* 应用落位 */
static void overlay_apply_rect(const RECT *r) {
    if (!g_bar) return;
    SetWindowPos(g_bar, HWND_TOPMOST, r->left, r->top,
                 r->right - r->left, r->bottom - r->top,
                 SWP_NOACTIVATE | SWP_SHOWWINDOW);
    bar_round_region();
    g_overlay_applied = 1;
    g_ov_cand_valid = 0;
}

static int foreground_is_fullscreen(void) {
    HWND fg = GetForegroundWindow();
    if (!fg || fg == g_bar) return 0;
    wchar_t cls[64] = L"";
    GetClassNameW(fg, cls, 64);
    if (!wcscmp(cls, L"Progman") || !wcscmp(cls, L"WorkerW") ||
        !wcscmp(cls, L"Shell_TrayWnd") || !wcscmp(cls, L"Shell_SecondaryTrayWnd") ||
        winrust_bar_class(cls))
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

/* 每 300ms 跟着任务栏走：位置/显隐（任务栏自动隐藏）、全屏程序时让位。
 * 位置带防抖：新位置要连续稳定 1 秒才应用（首次就位/窗口不可见时立即应用），
 * 避免任务栏瞬时变化导致条左右跳。 */
/* v5.29：事件驱动——落位/截屏只在「条带 rect 变了、宿主换了、WinRust 设置变了、或兜底周期(1.2s；自动隐藏时 400ms)
 * 到了」才重算；其余 tick 只做便宜的可见性/全屏判断。条带在滑动（自动隐藏）时把轮询临时加密到 70ms 跟住动画。 */
static int      g_ovp_valid, g_ovp_ok;
static HWND     g_ovp_tb;
static RECT     g_ovp_tr;
static BarPlace g_ovp_p;
static DWORD    g_ovp_tick;
static unsigned g_ovp_cfg_gen;
static DWORD    g_ov_fast_until;
static int      g_tick_ms_cur = 300;

static void overlay_pace(int moving) {
    DWORD now = GetTickCount();
    int want;
    if (!g_app) return;
    if (moving) g_ov_fast_until = now + 700;
    want = now < g_ov_fast_until ? 70 : 300;
    if (want != g_tick_ms_cur) {
        g_tick_ms_cur = want;
        SetTimer(g_app, TIMER_TICK, (UINT)want, NULL);
    }
}

static void overlay_update(void) {
    if (!g_overlay || !g_bar) return;
    HWND tb = g_taskbar;
    BarPlace p;
    RECT want, tr;
    int want_show = 0, have_tr = 0, rect_changed;
    DWORD now = GetTickCount();

    memset(&p, 0, sizeof(p));
    memset(&tr, 0, sizeof(tr));
    wr_cfg_load(0);
    if (tb) have_tr = GetWindowRect(tb, &tr) != 0;
    rect_changed = !g_ovp_valid || g_ovp_tb != tb || !have_tr || !EqualRect(&tr, &g_ovp_tr);
    overlay_pace(rect_changed);

    if (rect_changed || g_ovp_cfg_gen != g_wr_cfg_gen ||
        (DWORD)(now - g_ovp_tick) >= (g_wr.autohide ? 400u : 1200u)) {
        memset(&p, 0, sizeof(p));
        g_ovp_ok = tb && bar_place_calc(tb, &p);
        g_ovp_p = p;
        g_ovp_tb = tb;
        g_ovp_valid = 1;
        g_ovp_tick = now;
        g_ovp_cfg_gen = g_wr_cfg_gen;
        g_ovp_tr = tr;
    }
    p = g_ovp_p;
    if (tb && g_ovp_ok) {
        want.left = p.x;
        want.right = p.x + p.w;
        want.top = p.top;
        want.bottom = p.bottom;
        if (have_tr) {
            HMONITOR mon = MonitorFromRect(&tr, MONITOR_DEFAULTTONEAREST);
            MONITORINFO mi;
            RECT inter;
            mi.cbSize = sizeof(mi);
            int vis = IsWindowVisible(tb) && !window_cloaked(tb) && GetMonitorInfoW(mon, &mi);
            if (vis) {
                if (p.outside) {
                    /* 退到条带相邻位置：条带本体在屏上就显示 */
                    RECT vr;
                    vis = IntersectRect(&vr, &tr, &mi.rcMonitor) && (vr.bottom - vr.top) >= DP(12);
                } else {
                    vis = IntersectRect(&inter, &tr, &want) && (inter.bottom - inter.top) >= DP(12);
                }
            }
            want_show = vis && !(foreground_is_fullscreen() && taskbar_covered(tb));
        }
    }
    if (want_show) {
        RECT cur;
        int visible = IsWindowVisible(g_bar);
        int same = GetWindowRect(g_bar, &cur) &&
                   cur.left == want.left && cur.top == want.top &&
                   cur.right == want.right && cur.bottom == want.bottom;
        /* 自愈：若条的中心点被别的顶层窗（任务栏自己等）盖住，重新置顶 */
        POINT c = { (want.left + want.right) / 2, (want.top + want.bottom) / 2 };
        HWND under = WindowFromPoint(c);
        int covered = under && under != g_bar && !IsChild(g_bar, under);

        if (!same) {
            DWORD now = GetTickCount();
            if (!g_ov_cand_valid ||
                g_ov_cand.left != want.left || g_ov_cand.top != want.top ||
                g_ov_cand.right != want.right || g_ov_cand.bottom != want.bottom) {
                g_ov_cand = want;
                g_ov_cand_tick = now;
                g_ov_cand_valid = 1;
            }
            /* 首次就位 / 当前不可见立即生效；其余等候选位置稳定 1 秒 */
            if (g_overlay_applied && visible && (DWORD)(now - g_ov_cand_tick) < 1000)
                return;
            overlay_apply_rect(&g_ov_cand);
            theme_refresh(); /* 就位后重新采样任务栏底色 */
            RedrawWindow(g_bar, NULL, NULL,
                         RDW_INVALIDATE | RDW_ERASE | RDW_ALLCHILDREN | RDW_UPDATENOW);
            return;
        }
        g_ov_cand_valid = 0;
        g_overlay_applied = 1;
        if (!visible || covered) {
            SetWindowPos(g_bar, HWND_TOPMOST, want.left, want.top,
                         want.right - want.left, want.bottom - want.top,
                         SWP_NOACTIVATE | SWP_SHOWWINDOW);
            bar_round_region();
            theme_refresh();
            RedrawWindow(g_bar, NULL, NULL,
                         RDW_INVALIDATE | RDW_ERASE | RDW_ALLCHILDREN | RDW_UPDATENOW);
        }
    } else if (IsWindowVisible(g_bar)) {
        ShowWindow(g_bar, SW_HIDE);
    }
}

/* 任务栏此刻是否真的被别的窗口盖住（全屏程序等）。
 * 在任务栏左端选一个不在底栏内的点，看 WindowFromPoint 落到的根窗是不是任务栏自己。
 * 开始菜单/搜索/通知中心弹出时任务栏仍在最上面点得到，所以不会再被误判成全屏而隐藏底栏。 */
static int taskbar_covered(HWND tb) {
    RECT tr;
    if (!GetWindowRect(tb, &tr)) return 0;
    POINT p = { tr.left + DP(40), (tr.top + tr.bottom) / 2 };
    HWND under = WindowFromPoint(p);
    if (!under) return 0;
    HWND root = GetAncestor(under, GA_ROOT);
    if (under == tb || root == tb || IsChild(tb, under)) return 0;
    if (g_bar && (under == g_bar || root == g_bar || IsChild(g_bar, under))) return 0;
    return 1;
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
    g_overlay_applied = 0;
    g_ov_cand_valid = 0;
    g_ovp_valid = 0;   /* v5.29：落位缓存失效，下一个 tick 重新算 */
    HWND prev_host = g_attach_host;
    HWND tb = bar_host_for_monitor(g_target_mon);
    g_attach_host = tb;
    if (tb) {
        if (winrust_is_host(tb) && prev_host != tb) {
            /* 刚换到 WinRust 条带：先藏掉底栏，下面的空白区探测才能看见条带原样（不然自己会被当成占用） */
            ShowWindow(g_bar, SW_HIDE);
        }
        if (!winrust_is_host(tb) && !taskbar_is_xaml(tb) && taskbar_try_embed(g_bar, tb)) {
            bar_round_region();
            theme_refresh(); /* 就位后采样任务栏实际底色 */
            return;
        }
        BarPlace p;
        memset(&p, 0, sizeof(p));
        if (bar_place_calc(tb, &p)) {
            RECT want;
            want.left = p.x;
            want.right = p.x + p.w;
            want.top = p.top;
            want.bottom = p.bottom;
            g_overlay = 1;
            g_taskbar = tb;
            overlay_apply_rect(&want);
            theme_refresh(); /* 就位后采样任务栏实际底色 */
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
    theme_refresh();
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
    g_overlay_applied = 0;
    g_ov_cand_valid = 0;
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
    HMONITOR old_mon = g_target_mon;
    refresh_target_monitor(); /* 同时切到目标屏的 DPI */
    if (g_target_mon != old_mon) {
        /* 拖到另一块屏：按新屏布局重新自动选一次落位侧 */
        g_bar_side = 0;
        cfg_save_side(0);
        g_side_lock = 0;
        cfg_save_side_lock(0);
    }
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
    g_embedded = 0;
    g_overlay = 0;
    g_taskbar = NULL;
    g_appbar_registered = 0;
    DestroyWindow(b);
}

static void bar_open(void) {
    if (g_bar) return;
    g_bar = CreateWindowExW(WS_EX_TOOLWINDOW, L"ExcelCalcBar", L"Excel \u8ba1\u7b97\u5668",
                            WS_POPUP | WS_CLIPCHILDREN, 0, 0, DP(bar_w_base()), DP(bar_h_base()), NULL, NULL, g_hinst, NULL);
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

/* ---------- v5.30：累计器 Σ ---------- */
static void result_set(const wchar_t *t);
static void bar_preview(void);
static void sum_save(void) {
    wchar_t b[64];
    if (g_sum_on) swprintf(b, 64, L"%.15g", g_sum); else b[0] = 0;
    reg_set_sz(L"Sum", b);
}
/* 在结果行短暂显示「= Σ 值」，1.7 秒后由 TIMER_SUM 调 bar_preview 恢复 */
static void sum_show(void) {
    if (!g_sum_on) return;
    wchar_t b[64], s[128];
    fmt_num_str(g_sum, b, 64, g_group);
    swprintf(s, 128, L"= \u03a3 %ls", b);
    result_set(s);
    g_sum_tick = GetTickCount();
    if (g_bar) SetTimer(g_bar, TIMER_SUM, 1700, NULL);
}
static void sum_add_current(void) {
    if (g_last_result[0]) {
        double v = wcstod(g_last_result, NULL);
        if (isfinite(v)) { g_sum += v; g_sum_on = 1; sum_save(); }
    }
    sum_show();
}
static void sum_copy(void) {
    if (!g_sum_on) return;
    wchar_t b[64];
    fmt_num_str(g_sum, b, 64, 0);
    copy_to_clipboard(g_bar, b);
    g_copied_tick = GetTickCount();
    sum_show();
}
static void sum_clear(void) {
    g_sum_on = 0;
    g_sum = 0.0;
    g_sum_tick = 0;
    sum_save();
    bar_preview();
}

/* ---------- v5.9：底栏内联单位换算（10 m to mm → 结果） ---------- */
#define UC_MAX 240
typedef struct { wchar_t name[24]; double mul, add; int cat; } UcUnit;
typedef struct { wchar_t name[40]; int first, count; } UcCat;
static UcUnit g_uc[UC_MAX];
static int g_uc_n = 0;
static UcCat g_ucc[24];
static int g_ucc_n = 0;
static void uc_load_dict(void);

/* ==== UNITCONV BAR (START) ==== */
static const wchar_t *jws(const wchar_t *p) { while (*p == L' ' || *p == L'\t' || *p == L'\r' || *p == L'\n') p++; return p; }

static int jhex4(const wchar_t *p, wchar_t *out) {
    int v = 0;
    for (int i = 0; i < 4; i++) {
        wchar_t c = p[i]; int d;
        if (c >= L'0' && c <= L'9') d = c - L'0';
        else if (c >= L'a' && c <= L'f') d = c - L'a' + 10;
        else if (c >= L'A' && c <= L'F') d = c - L'A' + 10;
        else return 0;
        v = v * 16 + d;
    }
    *out = (wchar_t)v;
    return 1;
}

/* 解析 JSON 字符串，p 指向起始引号；返回串尾后的位置（失败返回 NULL） */
static const wchar_t *jstr(const wchar_t *p, wchar_t *out, int cap) {
    if (*p != L'"') return NULL;
    p++;
    int o = 0;
    while (*p && *p != L'"') {
        wchar_t c = *p++;
        if (c == L'\\' && *p) {
            wchar_t e = *p++;
            if (e == L'n') c = L'\n';
            else if (e == L't') c = L'\t';
            else if (e == L'r') c = L'\r';
            else if (e == L'u') {
                wchar_t u;
                if (jhex4(p, &u)) { c = u; p += 4; } else c = L'?';
            } else c = e;
        }
        if (out && o < cap - 1) out[o++] = c;
    }
    if (out && cap > 0) out[o] = 0;
    return (*p == L'"') ? p + 1 : NULL;
}

/* 跳过一个 JSON 值（字符串 / 对象 / 数组 / 数字 / 字面量） */
static const wchar_t *jskip(const wchar_t *p) {
    p = jws(p);
    if (*p == L'"') return jstr(p, NULL, 0);
    if (*p == L'{' || *p == L'[') {
        wchar_t end = (*p == L'{') ? L'}' : L']';
        int depth = 0;
        while (*p) {
            if (*p == L'"') { p = jstr(p, NULL, 0); if (!p) return NULL; continue; }
            if (*p == L'{' || *p == L'[') depth++;
            else if (*p == L'}' || *p == L']') { depth--; if (depth == 0) return *p == end ? p + 1 : NULL; }
            p++;
        }
        return NULL;
    }
    while (*p && *p != L',' && *p != L'}' && *p != L']' && *p != L' ' && *p != L'\t' && *p != L'\r' && *p != L'\n') p++;
    return p;
}

/* 解析单位词典 JSON（categories[].units[] { name, mul, add }）；返回单位条数 */
static int uc_parse_dict(const wchar_t *w) {
    g_uc_n = 0;
    g_ucc_n = 0;
    const wchar_t *p = wcsstr(w, L"\"categories\"");
    if (!p) return 0;
    p = jws(p + 12);
    if (*p != L':') return 0;
    p = jws(p + 1);
    if (*p != L'[') return 0;
    p++;
    for (;;) {
        p = jws(p);
        if (!p || !*p) break;
        if (*p == L',') { p++; continue; }
        if (*p != L'{') break;
        p++;
        int ci = -1;
        if (g_ucc_n < 24) {
            ci = g_ucc_n;
            g_ucc[ci].name[0] = 0;
            g_ucc[ci].first = g_uc_n;
            g_ucc[ci].count = 0;
        }
        int closed = 0;
        while (*p) {
            p = jws(p);
            if (*p == L',') { p++; continue; }
            if (*p == L'}') { p++; closed = 1; break; }
            wchar_t key[32];
            p = jstr(p, key, 32);
            if (!p) break;
            p = jws(p);
            if (*p != L':') break;
            p = jws(p + 1);
            if (!wcscmp(key, L"name")) {
                wchar_t nm[40];
                p = jstr(p, nm, 40);
                if (!p) break;
                if (ci >= 0) { wcsncpy(g_ucc[ci].name, nm, 39); g_ucc[ci].name[39] = 0; }
            } else if (!wcscmp(key, L"units") && *p == L'[') {
                p++;
                for (;;) {
                    p = jws(p);
                    if (!*p) break;
                    if (*p == L',') { p++; continue; }
                    if (*p == L']') { p++; break; }
                    if (*p != L'{') break;
                    p++;
                    UcUnit u;
                    wcscpy(u.name, L"");
                    u.mul = 0; u.add = 0; u.cat = ci;
                    int bad = 0;
                    for (;;) {
                        p = jws(p);
                        if (!*p) break;
                        if (*p == L',') { p++; continue; }
                        if (*p == L'}') { p++; break; }
                        wchar_t uk[32];
                        p = jstr(p, uk, 32);
                        if (!p) break;
                        p = jws(p);
                        if (*p != L':') break;
                        p = jws(p + 1);
                        if (!wcscmp(uk, L"name")) {
                            p = jstr(p, u.name, 24);
                            if (!p) break;
                        } else if (!wcscmp(uk, L"mul") || !wcscmp(uk, L"add")) {
                            wchar_t *end = NULL;
                            double d = wcstod(p, &end);
                            if (end == p) { p = jskip(p); bad = 1; }
                            else { p = end; if (!wcscmp(uk, L"mul")) { u.mul = d; if (d == 0) bad = 1; } else u.add = d; }
                        } else {
                            p = jskip(p);
                        }
                        if (!p) break;
                    }
                    if (!p) break;
                    if (!bad && u.name[0] && u.mul != 0 && g_uc_n < UC_MAX) {
                        g_uc[g_uc_n++] = u;
                        if (ci >= 0) g_ucc[ci].count++;
                    }
                }
            } else {
                p = jskip(p);
            }
            if (!p) break;
        }
        if (ci >= 0 && closed) g_ucc_n++;
        if (!closed) break;
    }
    return g_uc_n;
}

static int uc_ieq(const wchar_t *a, const wchar_t *b) {
    for (; *a && *b; a++, b++) {
        wchar_t x = *a, y = *b;
        if (x >= L'A' && x <= L'Z') x += 32;
        if (y >= L'A' && y <= L'Z') y += 32;
        if (x != y) return 0;
    }
    return *a == *b;
}

static void trim_range(const wchar_t *s, const wchar_t *e, wchar_t *out, int cap) {
    while (s < e && (*s == L' ' || *s == L'\t')) s++;
    while (e > s && (e[-1] == L' ' || e[-1] == L'\t')) e--;
    int n = (int)(e - s);
    if (n > cap - 1) n = cap - 1;
    memcpy(out, s, (size_t)n * sizeof(wchar_t));
    out[n] = 0;
}

/* 找换算分隔符 to / -> / →（第一个）；sep 指向分隔符起点，sep2 指向目标部分起点 */
static int uc_find_sep(const wchar_t *in, const wchar_t **sep, const wchar_t **sep2) {
    for (const wchar_t *r = in; *r; r++) {
        if (*r == L'\u2192' || *r == L'\u21d2') { *sep = r; *sep2 = r + 1; return 1; }
        if (r[0] == L'-' && r[1] == L'>') { *sep = r; *sep2 = r + 2; return 1; }
        if ((r[0] == L' ' || r[0] == L'\t') &&
            (r[1] == L't' || r[1] == L'T') && (r[2] == L'o' || r[2] == L'O') &&
            (r[3] == L' ' || r[3] == L'\t' || r[3] == 0)) { *sep = r; *sep2 = r[3] ? r + 4 : r + 3; return 1; }
    }
    return 0;
}

/* 从 left 末尾认源单位：取词典里最长的、位于末尾且边界成立的单位名；返回 g_uc 下标（-1 没找到），*ulen 返回单位名长度 */
static int uc_tail_unit(const wchar_t *left, size_t *ulen) {
    int fidx = -1;
    size_t llen = wcslen(left), best = 0;
    for (int i = 0; i < g_uc_n; i++) {
        size_t ul = wcslen(g_uc[i].name);
        if (!ul || ul > llen || ul <= best) continue;
        const wchar_t *tail = left + (llen - ul);
        if (!uc_ieq(tail, g_uc[i].name)) continue;
        if (llen > ul) {
            wchar_t pre = left[llen - ul - 1];
            if (!(pre == L' ' || pre == L'\t' || iswdigit((wint_t)pre) || pre == L')' || pre == L'.' || pre == L'%')) continue;
        }
        best = ul;
        fidx = i;
    }
    if (ulen) *ulen = best;
    return fidx;
}

static int uc_ipfx(const wchar_t *tok, int tl, const wchar_t *name) {
    for (int i = 0; i < tl; i++) {
        if (!name[i]) return 0;
        wchar_t a = tok[i], b = name[i];
        if (a >= L'A' && a <= L'Z') a += 32;
        if (b >= L'A' && b <= L'Z') b += 32;
        if (a != b) return 0;
    }
    return 1;
}

/* 换算目标联想：光标前文本是否 "<算式> <源单位> [to|->|→] <目标前缀>"。
   是则把同类（除源单位外、匹配前缀）的单位下标写进 out（最多 cap 个）并返回个数，
   *src = 源单位下标，*ts = 目标前缀在 in 中的起始下标；不是换算语境返回 -1。 */
static int uc_conv_ctx(const wchar_t *in, int caret, int *out, int cap, int *src, int *ts) {
    if (!in || caret <= 0) return -1;
    wchar_t pre[512];
    if (caret > 511) caret = 511;
    memcpy(pre, in, (size_t)caret * sizeof(wchar_t));
    pre[caret] = 0;
    const wchar_t *sep = NULL, *sep2 = NULL;
    if (!uc_find_sep(pre, &sep, &sep2)) return -1;
    wchar_t left[256];
    trim_range(pre, sep, left, 256);
    if (!left[0]) return -1;
    /* 目标前缀：分隔符后只跳前导空白；中间再出现空白或过长说明已经写完了 */
    const wchar_t *t = sep2;
    while (*t == L' ' || *t == L'\t') t++;
    for (const wchar_t *q = t; *q; q++) if (*q == L' ' || *q == L'\t') return -1;
    int tl = (int)wcslen(t);
    if (tl > 24) return -1;
    uc_load_dict();      /* 文件没变时只比较签名（一次 stat），用户改了词典立刻生效 */
    if (g_uc_n == 0) return -1;
    int si = uc_tail_unit(left, NULL);
    if (si < 0) return -1;
    int cat = g_uc[si].cat;
    if (cat < 0 || cat >= g_ucc_n) return -1;
    int n = 0;
    for (int i = g_ucc[cat].first; i < g_ucc[cat].first + g_ucc[cat].count && i < g_uc_n; i++) {
        if (i == si) continue;
        if (tl && !uc_ipfx(t, tl, g_uc[i].name)) continue;
        if (n < cap) out[n] = i;
        if (++n >= cap) break;
    }
    if (src) *src = si;
    if (ts) *ts = (int)(t - pre);
    return n;
}

/* 1 = 换算成功；0 = 不像换算写法（走算式报错）；-1 = 是换算但失败（err 写明原因） */
/* 单位换算：<算式> <源单位> [to|->|→] <目标单位>
   左边先当算式求值（(2+3)*1000 mm to m、1,234 mm to m 都能算），再按单位词典换算。 */
static int uc_try(const wchar_t *in, double *out, wchar_t *outunit, int ocap, wchar_t *err, int ecap) {
    if (err && ecap > 0) err[0] = 0;
    const wchar_t *sep = NULL, *sep2 = NULL;
    if (!uc_find_sep(in, &sep, &sep2)) return 0;
    wchar_t left[256], to[40], from[40], exprpart[256], lerr[64];
    trim_range(in, sep, left, 256);
    trim_range(sep2, sep2 + wcslen(sep2), to, 40);
    if (!left[0] || !to[0]) {
        if (err && ecap > 1) { wcsncpy(err, L"换算写法：10 m to mm", (size_t)ecap - 1); err[ecap - 1] = 0; }
        return -1;
    }
    uc_load_dict();
    /* v6.0：先走量纲路径——把 left 整个当带单位的算式求值，再按目标单位的量纲换算
       （3.5m + 250mm to cm、10kN*2m to kJ 这类左边本身就是算式的写法） */
    {
        Q qv;
        wchar_t lerr2[64];
        if (eval_q(left, &qv, lerr2, 64, NULL, NULL) && (qv.dl || qv.dm || qv.dt)) {
            for (int i = 0; i < g_uc_n; i++) {
                if (!uc_ieq(g_uc[i].name, to)) continue;
                signed char dl = 0, dm = 0, dt = 0;
                if (uc_q_dim(i, &dl, &dm, &dt) && dl == qv.dl && dm == qv.dm && dt == qv.dt) {
                    double res = (qv.v - uc_q_add(i)) / uc_q_mul(i);
                    if (isfinite(res)) {
                        *out = res;
                        if (ocap > 0) { wcsncpy(outunit, g_uc[i].name, (size_t)ocap - 1); outunit[ocap - 1] = 0; }
                        return 1;
                    }
                }
            }
        }
    }
    /* 从 left 末尾认源单位：取词典里最长的、位于 left 末尾且边界成立的单位名 */
    int fidx = uc_tail_unit(left, NULL);
    size_t llen = wcslen(left), best = (fidx >= 0) ? wcslen(g_uc[fidx].name) : 0;
    if (fidx >= 0) {
        wcsncpy(from, g_uc[fidx].name, 39);
        from[39] = 0;
        size_t el = llen - best;
        trim_range(left, left + el, exprpart, 256);
        if (!exprpart[0]) {
            if (err && ecap > 1) { wcsncpy(err, L"换算左边要有数值", (size_t)ecap - 1); err[ecap - 1] = 0; }
            return -1;
        }
    } else {
        /* 末尾不是已知单位：按写法拆出「数字 单位」给后面的报错用（未知单位「xxx」） */
        const wchar_t *lastsp = NULL;
        for (const wchar_t *r = left; *r; r++) if (*r == L' ' || *r == L'\t') lastsp = r;
        if (lastsp) {
            trim_range(left, lastsp, exprpart, 256);
            trim_range(lastsp + 1, left + llen, from, 40);
        } else {
            exprpart[0] = 0;
            wcsncpy(from, left, 39);
            from[39] = 0;
        }
    }
    double v;
    if (exprpart[0]) {
        if (!eval_expression(exprpart, &v, lerr, 64)) {
            if (err && ecap > 1) { wcsncpy(err, lerr[0] ? lerr : L"换算左边算式有误", (size_t)ecap - 1); err[ecap - 1] = 0; }
            return -1;
        }
        if (!isfinite(v)) {
            if (err && ecap > 1) { wcsncpy(err, L"换算结果超出范围", (size_t)ecap - 1); err[ecap - 1] = 0; }
            return -1;
        }
    } else {
        /* 没写数值：不像换算写法，交回算式报错 */
        return 0;
    }
    for (int c = 0; c < g_ucc_n; c++) {
        int si = -1, di = -1;
        for (int i = g_ucc[c].first; i < g_ucc[c].first + g_ucc[c].count && i < g_uc_n; i++) {
            if (uc_ieq(g_uc[i].name, from)) si = i;
            if (uc_ieq(g_uc[i].name, to)) di = i;
        }
        if (si >= 0 && di >= 0) {
            double base = v * g_uc[si].mul + g_uc[si].add;
            double res = (base - g_uc[di].add) / g_uc[di].mul;
            if (!isfinite(res)) {
                if (err && ecap > 1) { wcsncpy(err, L"换算结果超出范围", (size_t)ecap - 1); err[ecap - 1] = 0; }
                return -1;
            }
            *out = res;
            if (ocap > 0) { wcsncpy(outunit, g_uc[di].name, (size_t)ocap - 1); outunit[ocap - 1] = 0; }
            return 1;
        }
    }
    wchar_t msg[96];
    int have_f = 0, have_t = 0;
    for (int i = 0; i < g_uc_n; i++) {
        if (uc_ieq(g_uc[i].name, from)) have_f = 1;
        if (uc_ieq(g_uc[i].name, to)) have_t = 1;
    }
    if (!g_uc_n) swprintf(msg, 96, L"没有单位词典 unitconv.json");
    else if (!have_f) swprintf(msg, 96, L"未知单位「%ls」", from);
    else if (!have_t) swprintf(msg, 96, L"未知单位「%ls」", to);
    else { swprintf(msg, 96, L"「%ls」和「%ls」不是同一类单位", from, to); }
    if (err && ecap > 1) { wcsncpy(err, msg, (size_t)ecap - 1); err[ecap - 1] = 0; }
    return -1;
}
/* 算式里把单位名单独写成名字（如只写 10 m）时，用来在报错里提示换算写法 */
static int uc_hint_unit(const wchar_t *nm) {
    if (!nm || !nm[0]) return 0;
    uc_load_dict();
    for (int i = 0; i < g_uc_n; i++) if (uc_ieq(g_uc[i].name, nm)) return 1;
    return 0;
}

/* ---- v6.0：量纲访问器（算式解析器用）---- */
static int uc_q_n(void) { return g_uc_n; }
static const wchar_t *uc_q_name(int idx) { return (idx >= 0 && idx < g_uc_n) ? g_uc[idx].name : L""; }
static double uc_q_mul(int idx) { return (idx >= 0 && idx < g_uc_n) ? g_uc[idx].mul : 1.0; }
static double uc_q_add(int idx) { return (idx >= 0 && idx < g_uc_n) ? g_uc[idx].add : 0.0; }
/* 类别名 → 量纲。温度/角度不算（角度在算式里按无量纲处理，温度留给换算走仿射换算） */
static int uc_q_catdim(const wchar_t *nm, signed char *dl, signed char *dm, signed char *dt) {
    *dl = 0; *dm = 0; *dt = 0;
    if (!nm) return 0;
    if (!wcscmp(nm, L"力")) { *dl = 1; *dm = 1; *dt = -2; return 1; }
    if (!wcscmp(nm, L"长度")) { *dl = 1; return 1; }
    if (!wcscmp(nm, L"应力/模量")) { *dl = -1; *dm = 1; *dt = -2; return 1; }
    if (!wcscmp(nm, L"质量")) { *dm = 1; return 1; }
    if (!wcscmp(nm, L"密度")) { *dl = -3; *dm = 1; return 1; }
    if (!wcscmp(nm, L"弯矩/扭矩")) { *dl = 2; *dm = 1; *dt = -2; return 1; }
    if (!wcscmp(nm, L"线荷载")) { *dm = 1; *dt = -2; return 1; }
    if (!wcscmp(nm, L"面积")) { *dl = 2; return 1; }
    if (!wcscmp(nm, L"惯性矩")) { *dl = 4; return 1; }
    if (!wcscmp(nm, L"截面模量")) { *dl = 3; return 1; }
    return 0;
}
static int uc_q_dim(int idx, signed char *dl, signed char *dm, signed char *dt) {
    if (idx < 0 || idx >= g_uc_n) return 0;
    int cat = g_uc[idx].cat;
    if (cat < 0 || cat >= g_ucc_n) return 0;
    return uc_q_catdim(g_ucc[cat].name, dl, dm, dt);
}
/* 当前位置 s 起、最长且右边界成立的「有量纲单位」；返回 g_uc 下标，-1 = 没有 */
static int uc_q_find_at(const wchar_t *s, int *ulen) {
    int best = -1; size_t bl = 0;
    for (int i = 0; i < g_uc_n; i++) {
        signed char dl, dm, dt;
        if (!uc_q_dim(i, &dl, &dm, &dt)) continue;
        size_t ul = wcslen(g_uc[i].name);
        if (!ul || ul <= bl) continue;
        if (!uc_ipfx(s, (int)ul, g_uc[i].name)) continue;
        if (iswalnum((wint_t)s[ul]) || s[ul] == L'_') continue;
        best = i; bl = ul;
    }
    if (ulen) *ulen = (int)bl;
    return best;
}

/* ==== UNITCONV BAR (END) ==== */

/* 词典文件签名（大小 + 最后写入时间）。用户在外面改完 unitconv.json（编辑器/记事本/覆盖），
   下一次按键弹候选或求值时会比对签名自动重读，并把新词典推给表格页，不必重启程序。 */
static ULONGLONG g_uc_sig = 0;
static ULONGLONG uc_dict_sig(const wchar_t *path) {
    WIN32_FILE_ATTRIBUTE_DATA fa;
    if (!GetFileAttributesExW(path, GetFileExInfoStandard, &fa)) return 0;
    ULONGLONG sig = ((ULONGLONG)fa.nFileSizeHigh << 32) | fa.nFileSizeLow;
    sig ^= ((ULONGLONG)fa.ftLastWriteTime.dwHighDateTime << 32) | fa.ftLastWriteTime.dwLowDateTime;
    return sig ? sig : 1;
}
static void uc_load_dict(void) {
    const wchar_t *path = g_dict_path; /* 路径在 init_paths 里算好；每次按键都走这里，不再重复取 exe 路径 */
    ULONGLONG sig = uc_dict_sig(path);
    if (sig && sig == g_uc_sig && g_uc_n > 0) return;   /* 文件没变，不重复解析 */
    ULONGLONG prev = g_uc_sig;
    g_uc_sig = 0;
    HANDLE f = CreateFileW(path, GENERIC_READ, FILE_SHARE_READ | FILE_SHARE_WRITE, NULL,
                           OPEN_EXISTING, FILE_ATTRIBUTE_NORMAL, NULL);
    if (f == INVALID_HANDLE_VALUE) { g_uc_n = 0; g_ucc_n = 0; return; }
    LARGE_INTEGER sz;
    if (!GetFileSizeEx(f, &sz) || sz.QuadPart <= 0 || sz.QuadPart > 1024 * 1024) {
        CloseHandle(f); g_uc_n = 0; g_ucc_n = 0; return;
    }
    DWORD n = (DWORD)sz.QuadPart;
    unsigned char *buf = (unsigned char *)malloc(n + 1);
    DWORD got = 0;
    int ok = buf && ReadFile(f, buf, n, &got, NULL) && got == n;
    CloseHandle(f);
    if (!ok) { free(buf); g_uc_n = 0; g_ucc_n = 0; return; }
    int wn = MultiByteToWideChar(CP_UTF8, 0, (const char *)buf, (int)n, NULL, 0);
    wchar_t *w = (wn > 0) ? (wchar_t *)malloc((size_t)(wn + 1) * sizeof(wchar_t)) : NULL;
    if (w) {
        MultiByteToWideChar(CP_UTF8, 0, (const char *)buf, (int)n, w, wn);
        w[wn] = 0;
        uc_parse_dict(w);
        free(w);
    } else { g_uc_n = 0; g_ucc_n = 0; }
    free(buf);
    if (g_uc_n > 0) {
        g_uc_sig = sig;
        if (prev && prev != sig && g_panel && g_page_ready) dict_send();  /* 词典换了：同步给表格页 */
    }
}

/* ==== DATE CALC (START) ==== */
/* v5.30：日期计算——今天+30天、2026-12-28 + 2月、2026-12-28 - 2026-12-01 得 27 天。
 * 日历换算用天数序（Howard Hinnant 的 days_from_civil），不依赖 mktime 的时区/范围坑。 */
static long long date_from_civil(int y, int m, int d) {
    y -= m <= 2;
    long long era = (y >= 0 ? y : y - 399) / 400;
    unsigned yoe = (unsigned)(y - era * 400);
    unsigned doy = (unsigned)((153 * (m + (m > 2 ? -3 : 9)) + 2) / 5 + d - 1);
    unsigned doe = yoe * 365 + yoe / 4 - yoe / 100 + doy;
    return era * 146097 + (long long)doe - 719468;
}
static void date_to_civil(long long z, int *py, int *pm, int *pd) {
    z += 719468;
    long long era = (z >= 0 ? z : z - 146096) / 146097;
    unsigned doe = (unsigned)(z - era * 146097);
    unsigned yoe = (doe - doe / 1460 + doe / 36524 - doe / 146096) / 365;
    int y = (int)yoe + (int)(era * 400);
    unsigned doy = doe - (365 * yoe + yoe / 4 - yoe / 100);
    unsigned mp = (5 * doy + 2) / 153;
    unsigned d = doy - (153 * mp + 2) / 5 + 1;
    unsigned m = mp + (mp < 10 ? 3 : -9);
    *py = y + (m <= 2);
    *pm = (int)m;
    *pd = (int)d;
}
static int date_leap(int y) { return (y % 4 == 0 && y % 100 != 0) || y % 400 == 0; }
static int date_dim(int y, int m) {
    static const int dims[12] = { 31, 28, 31, 30, 31, 30, 31, 31, 30, 31, 30, 31 };
    if (m == 2 && date_leap(y)) return 29;
    return dims[m - 1];
}
static long long date_today_days(void) {
    SYSTEMTIME st;
    GetLocalTime(&st);
    return date_from_civil(st.wYear, st.wMonth, st.wDay);
}

/* 日期字面量：关键字 今天/明天/后天/昨天/前天；或 YYYY-M-D / YYYY/M/D / YYYY.M.D。
 * 返回 1=成功，0=不是日期，-1=像日期但无效（如 2026-13-45） */
static int date_parse_at(const wchar_t *s, long long today, long long *out, int *used) {
    static const struct { const wchar_t *w; int off; } kw[] = {
        { L"\u4eca\u5929", 0 }, { L"\u660e\u5929", 1 }, { L"\u540e\u5929", 2 },
        { L"\u6628\u5929", -1 }, { L"\u524d\u5929", -2 },
    };
    for (size_t i = 0; i < sizeof(kw) / sizeof(kw[0]); i++) {
        size_t n = wcslen(kw[i].w);
        if (!wcsncmp(s, kw[i].w, n)) { *out = today + kw[i].off; *used = (int)n; return 1; }
    }
    if (!iswdigit((wint_t)s[0])) return 0;
    int y = 0, i = 0;
    while (i < 4 && iswdigit((wint_t)s[i])) { y = y * 10 + (s[i] - L'0'); i++; }
    if (i != 4) return 0;                       /* 不是 4 位年份：普通数字 */
    wchar_t sep = s[i];
    if (sep != L'-' && sep != L'/' && sep != L'.') return 0;
    i++;
    int m = 0, md = 0;
    while (md < 2 && iswdigit((wint_t)s[i])) { m = m * 10 + (s[i] - L'0'); i++; md++; }
    /* v5.33：缺第二个分隔符就不是日期写法（1555.5/60、1234/5、2026-1、2026.12 都是普通算式；
     * 以前这里返回 -1，会被当「日期写法有误」拦在求值之前）。只有两个同种分隔符齐全才算日期候选。 */
    if (md == 0 || s[i] != sep) return 0;
    i++;
    int d = 0, dd = 0;
    while (dd < 2 && iswdigit((wint_t)s[i])) { d = d * 10 + (s[i] - L'0'); i++; dd++; }
    if (dd == 0) return -1;
    if (iswdigit((wint_t)s[i])) return -1;       /* 2026-12-281 这种写坏了 */
    if (y < 1 || y > 9999 || m < 1 || m > 12 || d < 1 || d > date_dim(y, m)) return -1;
    *out = date_from_civil(y, m, d);
    *used = i;
    return 1;
}

/* 按单位加减日期：0=天 1=周 2=月 3=年（月/年按日历走，日超出当月天数就收到月末） */
static long long date_add_units(long long days, double n, int unit, int *ok) {
    *ok = 1;
    if (unit == 0 || unit == 1) {
        double x = (unit == 1) ? n * 7.0 : n;
        long long delta = (long long)(x >= 0 ? floor(x + 0.5) : -floor(-x + 0.5));
        return days + delta;
    }
    if (n != floor(n)) { *ok = 0; return days; }
    int y, m, d;
    date_to_civil(days, &y, &m, &d);
    if (unit == 2) {
        long long total = (long long)y * 12 + (m - 1) + (long long)n;
        int ny = (int)(total / 12), nm = (int)(total % 12) + 1;
        if (ny < 1 || ny > 9999) { *ok = 0; return days; }
        int nd = d > date_dim(ny, nm) ? date_dim(ny, nm) : d;
        return date_from_civil(ny, nm, nd);
    }
    int ny = y + (int)n;
    if (ny < 1 || ny > 9999) { *ok = 0; return days; }
    int nd = d > date_dim(ny, m) ? date_dim(ny, m) : d;
    return date_from_civil(ny, m, nd);
}

#define DATE_FAIL(msg) do { if (err && ecap > 0) { wcsncpy(err, msg, (size_t)ecap - 1); err[ecap - 1] = 0; } return -1; } while (0)

/* 返回 1=日期算式（结果写 plain/disp），0=不是日期算式，-1=日期写法有错（err 给原因） */
static int date_eval(const wchar_t *in, long long today, wchar_t *plain, int pcap,
                     wchar_t *disp, int dcap, wchar_t *err, int ecap) {
    const wchar_t *p = in;
    if (err && ecap > 0) err[0] = 0;
    while (*p == L' ' || *p == L'\t' || *p == L'\u3000') p++;
    int used = 0;
    long long d1 = 0;
    int r = date_parse_at(p, today, &d1, &used);
    if (r == 0) return 0;
    if (r < 0) DATE_FAIL(L"日期不存在或写法有误（例：2026-12-28）");
    p += used;
    int is_interval = 0;
    long long iv = 0;
    for (;;) {
        while (*p == L' ' || *p == L'\t' || *p == L'\u3000') p++;
        if (!*p) break;
        wchar_t op = *p;
        if (op != L'+' && op != L'-') DATE_FAIL(L"日期后面只能接 + 或 -");
        p++;
        while (*p == L' ' || *p == L'\t' || *p == L'\u3000') p++;
        int u2 = 0;
        long long d2 = 0;
        int r2 = date_parse_at(p, today, &d2, &u2);
        if (r2 != 0) {
            if (op != L'-') DATE_FAIL(L"两个日期只能相减（算天数）");
            if (r2 < 0) DATE_FAIL(L"日期不存在或写法有误（例：2026-12-28）");
            p += u2;
            while (*p == L' ' || *p == L'\t' || *p == L'\u3000') p++;
            if (*p) DATE_FAIL(L"日期相减后不能再接运算");
            iv = d1 - d2;
            is_interval = 1;
            break;
        }
        const wchar_t *q = p;
        wchar_t nb[48];
        int nn = 0;
        while (iswdigit((wint_t)*q) && nn < 46) nb[nn++] = *q++;
        if (*q == L'.') { nb[nn++] = L'.'; q++; while (iswdigit((wint_t)*q) && nn < 46) nb[nn++] = *q++; }
        if (nn == 0) DATE_FAIL(L"日期运算缺少数值（例：今天+30天）");
        nb[nn] = 0;
        double n = wcstod(nb, NULL);
        p = q;
        while (*p == L' ' || *p == L'\t' || *p == L'\u3000') p++;
        int unit = 0;
        if (!wcsncmp(p, L"\u5929", 1) || !wcsncmp(p, L"\u65e5", 1)) { unit = 0; p += 1; }
        else if (!wcsncmp(p, L"\u5468", 1)) { unit = 1; p += 1; }
        else if (!wcsncmp(p, L"\u6708", 1)) { unit = 2; p += 1; }
        else if (!wcsncmp(p, L"\u5e74", 1)) { unit = 3; p += 1; }
        else if (*p == L'd' || *p == L'D') { unit = 0; p += 1; }
        else if (*p == L'w' || *p == L'W') { unit = 1; p += 1; }
        int ok = 1;
        d1 = date_add_units(d1, op == L'-' ? -n : n, unit, &ok);
        if (!ok) DATE_FAIL(L"日期运算结果超出范围");
    }
    if (is_interval) {
        swprintf(plain, (size_t)pcap, L"%lld", iv);
        swprintf(disp, (size_t)dcap, L"= %lld \u5929", iv);
        return 1;
    }
    int y, m, d;
    date_to_civil(d1, &y, &m, &d);
    if (y < 1 || y > 9999) DATE_FAIL(L"日期运算结果超出范围");
    swprintf(plain, (size_t)pcap, L"%04d-%02d-%02d", y, m, d);
    static const wchar_t *wdn[7] = { L"\u5468\u65e5", L"\u5468\u4e00", L"\u5468\u4e8c", L"\u5468\u4e09", L"\u5468\u56db", L"\u5468\u4e94", L"\u5468\u516d" };
    int wd = (int)((((d1 + 4) % 7) + 7) % 7);
    swprintf(disp, (size_t)dcap, L"= %04d-%02d-%02d\uff08%ls\uff09", y, m, d, wdn[wd]);
    return 1;
}
#undef DATE_FAIL
/* ==== DATE CALC (END) ==== */

/* ==== RESULT FORMAT (START) ==== */
/* v5.30：结果格式——分数（连分数近似，分母≤10000 且误差≤1e-10 才显示，否则回退小数） */
static int fmt_fraction(double v, wchar_t *out, int cap) {
    if (!isfinite(v) || fabs(v) > 1e12) return 0;
    if (v == 0) { swprintf(out, (size_t)cap, L"0"); return 1; }
    double av = fabs(v);
    double x = av;
    long long h0 = 0, h1 = 1, k0 = 1, k1 = 0;
    long long pn = 0, qd = 1;
    int found = 0;
    for (int i = 0; i < 40; i++) {
        double af = floor(x);
        if (af > 1e9) break;
        long long a = (long long)af;
        long long h2 = (long long)((double)a * (double)h1) + h0;
        long long k2 = a * k1 + k0;
        if (k2 > 10000) break;
        h0 = h1; h1 = h2;
        k0 = k1; k1 = k2;
        double ap = (double)h1 / (double)k1;
        double tol = 1e-10 * (av > 1.0 ? av : 1.0);
        if (fabs(ap - av) <= tol) { pn = h1; qd = k1; found = 1; break; }
        double fr = x - af;
        if (fr < 1e-13) { pn = h1; qd = k1; found = 1; break; }
        x = 1.0 / fr;
    }
    if (!found) return 0;
    if (qd == 1) swprintf(out, (size_t)cap, L"%ls%lld", v < 0 ? L"-" : L"", pn);
    else swprintf(out, (size_t)cap, L"%ls%lld/%lld", v < 0 ? L"-" : L"", pn, qd);
    return 1;
}

static void fmt_disp_num(double v, wchar_t *out, int cap, int group) {
    if (g_fmt == 1) {
        wchar_t fr[64];
        if (fmt_fraction(v, fr, 64)) {
            wcsncpy(out, fr, (size_t)cap - 1);
            out[cap - 1] = 0;
            return;
        }
    } else if (g_fmt == 2) {
        if (v == 0) {
            wcsncpy(out, L"0", (size_t)cap - 1);
            out[cap - 1] = 0;
            return;
        }
        wchar_t s[96];
        swprintf(s, 96, L"%.*e", g_prec - 1, v);
        wchar_t *e = wcschr(s, L'e');
        wchar_t *dot = wcschr(s, L'.');
        if (e && dot && dot < e) {
            wchar_t *z = e - 1;
            while (z > dot && *z == L'0') z--;
            if (z == dot) z--;
            wmemmove(z + 1, e, wcslen(e) + 1);
        }
        wcsncpy(out, s, (size_t)cap - 1);
        out[cap - 1] = 0;
        return;
    }
    if (g_dec >= 0) { fmt_fixed(v, out, cap, g_dec, group); return; }
    fmt_num_str(v, out, cap, group);
}

/* ---- v6.0：带单位的量显示（plain=复制用纯数字 / grp=显示用分组数字 / uname=单位名，空=无量纲）---- */
typedef struct { signed char dl, dm, dt; const wchar_t *sym; int pf; } QCanon;
static const QCanon g_qcanon[] = {
    { 1, 0, 0, L"m", 1 },
    { 2, 0, 0, L"m²", 1 },
    { 3, 0, 0, L"m³", 1 },
    { 4, 0, 0, L"m⁴", 1 },
    { 0, 1, 0, L"kg", 0 },
    { -3, 1, 0, L"kg/m³", 0 },
    { 1, 1, -2, L"N", 1 },
    { -1, 1, -2, L"Pa", 1 },
    { 2, 1, -2, L"J", 1 },
    { 0, 1, -2, L"N/m", 1 }
};
/* 没有对应常见单位的量纲：拼一个由 m/kg/s 组成的名（只用于显示） */
static void q_gen_sym(int dl, int dm, int dt, wchar_t *out, int cap) {
    wchar_t num[60] = L"", den[40] = L"";
    const wchar_t *bn[3] = { L"m", L"kg", L"s" };
    int ex[3] = { dl, dm, dt };
    int n1 = 0, n2 = 0;
    for (int i = 0; i < 3; i++) {
        if (!ex[i]) continue;
        wchar_t part[16];
        int e = ex[i] > 0 ? ex[i] : -ex[i];
        if (e == 1) swprintf(part, 16, L"%ls", bn[i]);
        else swprintf(part, 16, L"%ls^%d", bn[i], e);
        if (ex[i] > 0) {
            if (num[0] && n1 + (int)wcslen(part) < 56) wcscat(num, L"·");
            if (n1 + (int)wcslen(part) < 56) wcscat(num, part);
            n1 += (int)wcslen(part) + 1;
        } else {
            if (den[0] && n2 + (int)wcslen(part) < 36) wcscat(den, L"·");
            if (n2 + (int)wcslen(part) < 36) wcscat(den, part);
            n2 += (int)wcslen(part) + 1;
        }
    }
    if (!num[0]) wcscpy(num, L"1");
    if (den[0]) swprintf(out, (size_t)cap, L"%ls/%ls", num, den);
    else wcsncpy(out, num, (size_t)cap - 1);
    out[cap - 1] = 0;
}
static void q_display(const Q *q, wchar_t *plain, int pcap, wchar_t *grp, int gcap, wchar_t *uname, int ucap) {
    double val = q->v;
    if (ucap > 0) uname[0] = 0;
    if (q->radix && q->dl == 0 && q->dm == 0 && q->dt == 0) {
        /* v6.0：进制显示（hex/oct/bin） */
        long long iv = (long long)val;
        wchar_t t[80];
        if (q->radix == 16) swprintf(t, 80, iv < 0 ? L"-0x%llX" : L"0x%llX", iv < 0 ? (unsigned long long)(-iv) : (unsigned long long)iv);
        else if (q->radix == 8) swprintf(t, 80, iv < 0 ? L"-0o%llo" : L"0o%llo", iv < 0 ? (unsigned long long)(-iv) : (unsigned long long)iv);
        else {
            /* 二进制手动拼 */
            wchar_t bits[80];
            int k = 0;
            unsigned long long uv = (unsigned long long)(iv < 0 ? -iv : iv);
            if (!uv) bits[k++] = L'0';
            while (uv && k < 70) { bits[k++] = (wchar_t)(L'0' + (uv & 1)); uv >>= 1; }
            int o = swprintf(t, 80, L"%ls0b", iv < 0 ? L"-" : L"");
            for (int i = k - 1; i >= 0 && o < 78; i--) t[o++] = bits[i];
            t[o] = 0;
        }
        if (plain && pcap > 0) { wcsncpy(plain, t, (size_t)pcap - 1); plain[pcap - 1] = 0; }
        if (grp && gcap > 0) { wcsncpy(grp, t, (size_t)gcap - 1); grp[gcap - 1] = 0; }
        return;
    }
    if (q->dl || q->dm || q->dt) {
        /* 1) 运算里带来的首选单位，量纲吻合就用它（3.5m + 250mm → 3.75 m） */
        if (q->unit >= 0) {
            signed char dl, dm, dt;
            if (uc_q_dim(q->unit, &dl, &dm, &dt) && dl == q->dl && dm == q->dm && dt == q->dt) {
                val = (q->v - uc_q_add(q->unit)) / uc_q_mul(q->unit);
                wcsncpy(uname, uc_q_name(q->unit), (size_t)ucap - 1);
                uname[ucap - 1] = 0;
            }
        }
        /* 2) 按量纲找 SI 单位，自动配前缀（11750 N → 11.75 kN） */
        if (!uname[0]) {
            int ci = -1;
            for (int i = 0; i < (int)(sizeof(g_qcanon) / sizeof(g_qcanon[0])); i++)
                if (g_qcanon[i].dl == q->dl && g_qcanon[i].dm == q->dm && g_qcanon[i].dt == q->dt) { ci = i; break; }
            if (ci >= 0) {
                double av = fabs(val), sc = 1.0;
                const wchar_t *pf = L"";
                /* 纯幂量纲（m²、m³、1/m）的前缀要按指数缩放：1 mm² = 1e-6 m² 而不是 1e-3 m² */
                int pure = ((q->dl != 0) + (q->dm != 0) + (q->dt != 0)) == 1;
                int ex = 1;
                if (pure) ex = q->dl ? q->dl : (q->dm ? q->dm : q->dt);
                if (g_qcanon[ci].pf && av > 0) {
                    static const struct { const wchar_t *p; double s; } pfx[] = {
                        { L"G", 1e9 }, { L"M", 1e6 }, { L"k", 1e3 }, { L"", 1.0 },
                        { L"m", 1e-3 }, { L"µ", 1e-6 }, { L"n", 1e-9 }
                    };
                    int hit = 0;
                    /* 0) 用户自己写的单位带指数（50mm^2）→ 保留那个前缀 */
                    if (q->pref > 0 && pure) {
                        for (int i = 0; i < (int)(sizeof(pfx) / sizeof(pfx[0])); i++) {
                            double f = pow(pfx[i].s, (double)ex);
                            if (fabs(f - q->pref) <= 1e-9 * q->pref) { pf = pfx[i].p; sc = f; hit = 1; break; }
                        }
                    }
                    for (int i = 0; !hit && i < (int)(sizeof(pfx) / sizeof(pfx[0])); i++) {
                        double f = pure ? pow(pfx[i].s, (double)ex) : pfx[i].s;
                        double t = av / f;
                        if (t >= 1.0 && t < 1000.0) { pf = pfx[i].p; sc = f; }
                    }
                }
                val = val / sc;
                swprintf(uname, (size_t)ucap, L"%ls%ls", pf, g_qcanon[ci].sym);
            } else {
                wchar_t sym[80];
                q_gen_sym(q->dl, q->dm, q->dt, sym, 80);
                wcsncpy(uname, sym, (size_t)ucap - 1);
                uname[ucap - 1] = 0;
            }
        }
    }
    fmt_num_str(val, plain, pcap, 0);
    fmt_disp_num(val, grp, gcap, g_group);
}

/* ==== RESULT FORMAT (END) ==== */

/* 换算结果格式化：plain 用于复制（纯数字），disp 用于显示（带单位） */
static int bar_conv(const wchar_t *in, wchar_t *plain, int pcap, wchar_t *disp, int dcap, wchar_t *err, int ecap) {
    double cv;
    wchar_t cu[40];
    int r = uc_try(in, &cv, cu, 40, err, ecap);
    if (r != 1) return r;
    wchar_t grp[128];
    fmt_num_str(cv, plain, pcap, 0);
    fmt_num_str(cv, grp, 128, g_group);
    swprintf(disp, (size_t)dcap, L"= %ls %ls", grp, cu);
    /* v6.0：复制用的纯数字带上单位名（"10000 mm"），这样 ans / 接着算都认得 */
    if ((int)wcslen(plain) + (int)wcslen(cu) + 2 < pcap) { wcscat(plain, L" "); wcscat(plain, cu); }
    return 1;
}

static void result_set(const wchar_t *t) {
    wcsncpy(g_result_text, t ? t : L"", 95);
    g_result_text[95] = 0;
    g_result_echo[0] = 0;
    bar_layout(); /* 结果出现/消失会改变复制按钮与输入框宽度 */
}

/* 记下「算式 = 结果」回显（去首尾空格；结果区放得下才显示，否则只显示结果） */
static void result_echo(const wchar_t *expr, const wchar_t *disp) {
    if (!expr || !disp || !disp[0] || !expr[0]) { g_result_echo[0] = 0; return; }
    const wchar_t *a = expr;
    while (*a == L' ' || *a == L'\t' || *a == L'\u3000') a++;
    size_t n = wcslen(a);
    while (n > 0 && (a[n - 1] == L' ' || a[n - 1] == L'\t' || a[n - 1] == L'\u3000')) n--;
    wchar_t ex[150];
    if (n > 149) n = 149;
    memcpy(ex, a, n * sizeof(wchar_t));
    ex[n] = 0;
    swprintf(g_result_echo, 240, L"%ls %ls", ex, disp);
}

static void compose_expr(const wchar_t *in, wchar_t *out, int cap) {
    /* 以运算符开头 → 接上一次结果继续算 */
    const wchar_t *t = in;
    while (*t == L' ' || *t == L'\t' || *t == L'\u3000') t++;
    wchar_t c0 = *t;
    int op = (c0 == L'+' || c0 == L'-' || c0 == L'*' || c0 == L'/' || c0 == L'^' ||
              c0 == L'\u00d7' || c0 == L'\u00f7' || c0 == L'\u2217' || c0 == L'\uff0a' ||
              c0 == L'\uff0f' || c0 == L'\uff3e');
    if (op && g_last_result[0]) swprintf(out, (size_t)cap, L"%ls%ls", g_last_result, t);
    else {
        wcsncpy(out, in, (size_t)cap - 1);
        out[cap - 1] = 0;
    }
}

/* v5.30：compose_expr 前面接了多少个字符（= 上次结果长度）；错误位置换算回用户输入时减掉 */
static int compose_prefix_len(const wchar_t *in) {
    const wchar_t *t = in;
    while (*t == L' ' || *t == L'\t' || *t == L'\u3000') t++;
    wchar_t c0 = *t;
    int op = (c0 == L'+' || c0 == L'-' || c0 == L'*' || c0 == L'/' || c0 == L'^' ||
              c0 == L'\u00d7' || c0 == L'\u00f7' || c0 == L'\u2217' || c0 == L'\uff0a' ||
              c0 == L'\uff0f' || c0 == L'\uff3e');
    return (op && g_last_result[0]) ? (int)wcslen(g_last_result) : 0;
}

static int is_open_paren(wchar_t c) { return c == L'(' || c == 0xFF08; }
static int is_close_paren(wchar_t c) { return c == L')' || c == 0xFF09; }

/* 求值前统一走这里：全角括号归一成半角；左括号没闭合的在末尾补上差额的 ')'
   （底栏输入 sqrt(9 直接回车 / 预览也能得到结果；多余的右括号不处理，照旧报错） */
static void finish_expr(const wchar_t *in, wchar_t *out, int cap) {
    wchar_t tmp[612];
    compose_expr(in, tmp, 612);
    int n = (int)wcslen(tmp), depth = 0, w = 0;
    for (int i = 0; i < n && w < cap - 1; i++) {
        wchar_t c = tmp[i];
        if (c == 0xFF08) c = L'(';
        else if (c == 0xFF09) c = L')';
        if (c == L'(') depth++;
        else if (c == L')' && depth > 0) depth--;
        out[w++] = c;
    }
    while (depth > 0 && w < cap - 1) { out[w++] = L')'; depth--; }
    out[w] = 0;
}

static void preview_schedule(void) {
    if (g_bar) SetTimer(g_bar, TIMER_PREVIEW, 150, NULL);
}

/* 边输入边出结果（150ms 防抖）：成功就更新结果与复制目标；失败不覆盖上次显示，按回车才报错误原因 */
static void bar_preview(void) {
    if (!g_edit) return;
    wchar_t in[512];
    GetWindowTextW(g_edit, in, 512);
    if (!in[0]) {
        g_last_result[0] = 0;
        result_set(L"");
        return;
    }
    wchar_t expr[612], err[64];
    finish_expr(in, expr, 612);
    /* v5.30：先看是不是日期算式（今天+30天 / 2026-12-28 - 2026-12-01） */
    {
        wchar_t dplain[96], ddisp[128], derr[64];
        int dr = date_eval(in, date_today_days(), dplain, 96, ddisp, 128, derr, 64);
        if (dr != 0) {
            if (dr == 1) {
                wcsncpy(g_last_result, dplain, 95);
                g_last_result[95] = 0;
                result_set(ddisp);
                result_echo(in, ddisp);
            }
            return;   /* dr<0：日期写法错，等回车再报原因，不覆盖上次显示 */
        }
    }
    Q q;
    if (eval_q(expr, &q, err, 64, NULL, NULL)) {
        wchar_t plain[96], grp[128], disp[128], un[48];
        q_display(&q, plain, 96, grp, 128, un, 48);
        if (un[0]) {
            swprintf(disp, 128, L"= %ls %ls", grp, un);
            swprintf(g_last_result, 96, L"%ls %ls", plain, un);
        } else {
            swprintf(disp, 128, L"= %ls", grp);
            wcsncpy(g_last_result, plain, 95);
            g_last_result[95] = 0;
        }
        result_set(disp);
        result_echo(expr, disp);
        return;
    }
    {   /* 不是算式：试一下内联单位换算（10 m to mm） */
        wchar_t cplain[96], cdisp[128], cerr[64];
        if (bar_conv(in, cplain, 96, cdisp, 128, cerr, 64) == 1) {
            wcsncpy(g_last_result, cplain, 95);
            g_last_result[95] = 0;
            result_set(cdisp);
            result_echo(in, cdisp);
        }
    }
}

/* 输入框 ↑/↓ 翻历史：从最近一条往更早翻，翻过最老一条后回到正在输入的草稿 */
static void hist_nav(int dir) {
    if (!g_edit || g_hist_n == 0) return;
    if (dir < 0) {
        if (g_hist_idx == -1) {
            GetWindowTextW(g_edit, g_hist_draft, 160);
            g_hist_idx = 0;
        } else if (g_hist_idx < g_hist_n - 1) g_hist_idx++;
        else return;
    } else {
        if (g_hist_idx == -1) return;
        if (g_hist_idx > 0) g_hist_idx--;
        else {
            g_hist_idx = -1;
            SetWindowTextW(g_edit, g_hist_draft);
            int len0 = GetWindowTextLengthW(g_edit);
            SendMessageW(g_edit, EM_SETSEL, len0, len0);
            return;
        }
    }
    SetWindowTextW(g_edit, g_hist[g_hist_idx]);
    int len = GetWindowTextLengthW(g_edit);
    SendMessageW(g_edit, EM_SETSEL, len, len);
}

static void hist_pick(int i) {
    if (!g_edit || i < 0 || i >= g_hist_n) return;
    g_hist_idx = i;
    SetWindowTextW(g_edit, g_hist[i]);
    int len = GetWindowTextLengthW(g_edit);
    SendMessageW(g_edit, EM_SETSEL, len, len);
    bar_preview();
    SetFocus(g_edit);
}


/* v6.0：底栏命令——记忆键 M+/M-/MR/MC/MS、赋值 a=3、自定义函数 def / undef、删变量 del。
   处理了返回 1，out 写好要显示的一行。 */
static int bar_command(const wchar_t *in, wchar_t *out, int ocap) {
    wchar_t t[512];
    const wchar_t *s = in;
    while (*s == L' ' || *s == L'\t') s++;
    wcsncpy(t, s, 511);
    t[511] = 0;
    int n = (int)wcslen(t);
    while (n > 0 && (t[n - 1] == L' ' || t[n - 1] == L'\t')) t[--n] = 0;
    if (!t[0]) return 0;
    if (!wcsicmp(t, L"m+") || !wcsicmp(t, L"m-") || !wcsicmp(t, L"mr") || !wcsicmp(t, L"mc") || !wcsicmp(t, L"ms")) {
        wchar_t plain[96], grp[128], un[48];
        if (!wcsicmp(t, L"mc")) { g_mem_ok = 0; mem_save(); swprintf(out, (size_t)ocap, L"记忆已清空"); return 1; }
        if (!wcsicmp(t, L"mr")) {
            if (!g_mem_ok) { swprintf(out, (size_t)ocap, L"记忆里是 0"); return 1; }
            q_display(&g_mem, plain, 96, grp, 128, un, 48);
            if (un[0]) { swprintf(out, (size_t)ocap, L"= %ls %ls", grp, un); swprintf(g_last_result, 96, L"%ls %ls", plain, un); }
            else { swprintf(out, (size_t)ocap, L"= %ls", grp); wcsncpy(g_last_result, plain, 95); g_last_result[95] = 0; }
            return 1;
        }
        if (!g_last_result[0]) { swprintf(out, (size_t)ocap, L"还没有可存入的结果"); return 1; }
        Q q; wchar_t e[64];
        if (!eval_q(g_last_result, &q, e, 64, NULL, NULL)) { swprintf(out, (size_t)ocap, L"存不进记忆：%ls", e); return 1; }
        Q m;
        if (!wcsicmp(t, L"ms") || !g_mem_ok) m = q;
        else {
            int sub = !wcsicmp(t, L"m-");
            if (!q_addsub2(g_mem, q, sub, &m)) { swprintf(out, (size_t)ocap, L"记忆里和结果单位不一致，不能相加减"); return 1; }
        }
        g_mem = m; g_mem_ok = 1; mem_save();
        q_display(&g_mem, plain, 96, grp, 128, un, 48);
        if (un[0]) swprintf(out, (size_t)ocap, L"M = %ls %ls", grp, un);
        else swprintf(out, (size_t)ocap, L"M = %ls", grp);
        return 1;
    }
    /* 自定义函数：def name(a,b)=… */
    if ((t[0] == L'd' || t[0] == L'D') && (t[1] == L'e' || t[1] == L'E') && (t[2] == L'f' || t[2] == L'F')) {
        UserFn f;
        if (def_parse(t, &f)) {
            if (!def_add(&f)) { swprintf(out, (size_t)ocap, L"自定义函数太多（最多 %d 个）", DEF_MAX); return 1; }
            defs_save();
            swprintf(out, (size_t)ocap, L"已定义 %ls()：%ls", f.name, f.body);
            return 1;
        }
        swprintf(out, (size_t)ocap, L"自定义函数写法：def hole(a,b)=sqrt(a^2+b^2)");
        return 1;
    }
    if (!_wcsnicmp(t, L"undef ", 6)) {
        wchar_t nm[32];
        const wchar_t *r = t + 6;
        int k = 0;
        while (*r == L' ') r++;
        while ((iswalnum((wint_t)*r) || *r == L'_') && k < 31) { nm[k++] = (wchar_t)towlower((wint_t)*r); r++; }
        nm[k] = 0;
        if (k && def_del(nm)) { defs_save(); swprintf(out, (size_t)ocap, L"已删除自定义函数 %ls", nm); return 1; }
        swprintf(out, (size_t)ocap, L"没有自定义函数 %ls", nm);
        return 1;
    }
    if (!_wcsnicmp(t, L"del ", 4)) {
        wchar_t nm[32];
        const wchar_t *r = t + 4;
        int k = 0;
        while (*r == L' ') r++;
        while ((iswalnum((wint_t)*r) || *r == L'_') && k < 31) { nm[k++] = (wchar_t)towlower((wint_t)*r); r++; }
        nm[k] = 0;
        if (k && var_del(nm)) { vars_save(); swprintf(out, (size_t)ocap, L"已删除变量 %ls", nm); return 1; }
        swprintf(out, (size_t)ocap, L"没有变量 %ls", nm);
        return 1;
    }
    {
        wchar_t nm[32];
        const wchar_t *rhs = NULL;
        if (assign_split(t, nm, 32, &rhs)) {
            Q q; wchar_t e[64];
            if (!eval_q(rhs, &q, e, 64, NULL, NULL)) { swprintf(out, (size_t)ocap, L"= 错误：%ls", e); return 1; }
            if (!var_set(nm, q, rhs)) { swprintf(out, (size_t)ocap, L"变量太多（最多 %d 个）", VAR_MAX); return 1; }
            vars_save();
            wchar_t plain[96], grp[128], un[48];
            q_display(&q, plain, 96, grp, 128, un, 48);
            if (un[0]) swprintf(out, (size_t)ocap, L"%ls = %ls %ls", nm, grp, un);
            else swprintf(out, (size_t)ocap, L"%ls = %ls", nm, grp);
            return 1;
        }
    }
    return 0;
}

/* v6.0：这个 '=' 是当文本插入而不是「出结果」吗？ */
static int eq_as_text(HWND h) {
    wchar_t t[512];
    GetWindowTextW(h, t, 512);
    int depth = 0;
    for (int i = 0; t[i]; i++) {
        if (t[i] == L'(' || t[i] == 0xFF08) depth++;
        else if ((t[i] == L')' || t[i] == 0xFF09) && depth > 0) depth--;
    }
    if (depth > 0) return 1;   /* solve(0.5*x*235=11.75, x) 里的等号 */
    const wchar_t *s = t;
    while (*s == L' ' || *s == L'\t') s++;
    if ((s[0] == L'd' || s[0] == L'D') && (s[1] == L'e' || s[1] == L'E') && (s[2] == L'f' || s[2] == L'F') &&
        (s[3] == L' ' || s[3] == L'\t')) return 1;
    const wchar_t *e = s + wcslen(s);
    while (e > s && (e[-1] == L' ' || e[-1] == L'\t')) e--;
    int k = 0, ok = 1;
    for (const wchar_t *r = s; r < e; r++, k++) {
        if (k == 0) { if (!(iswalpha((wint_t)*r) || *r == L'_')) ok = 0; }
        else if (!(iswalnum((wint_t)*r) || *r == L'_')) ok = 0;
    }
    return ok && k > 0;   /* a= / a = 这种整段只有一个变量名 */
}

/* v6.0：粘贴清洗——从剪贴板文字里挑第一条能算的算式（去掉 = 前缀、全角空格、尾部分号等） */
static int paste_clean(HWND h) {
    if (!IsClipboardFormatAvailable(CF_UNICODETEXT)) return 0;
    if (!OpenClipboard(h)) return 0;
    HANDLE hd = GetClipboardData(CF_UNICODETEXT);
    if (!hd) { CloseClipboard(); return 0; }
    const wchar_t *p = (const wchar_t *)GlobalLock(hd);
    if (!p) { CloseClipboard(); return 0; }
    wchar_t buf[1200];
    wcsncpy(buf, p, 1199);
    buf[1199] = 0;
    GlobalUnlock(hd);
    CloseClipboard();
    wchar_t cand[512];
    cand[0] = 0;
    const wchar_t *lp = buf;
    int lines = 0;
    while (*lp && lines < 40 && !cand[0]) {
        const wchar_t *le = lp;
        while (*le && *le != L'\n' && *le != L'\r') le++;
        wchar_t line[512];
        int n1 = (int)(le - lp);
        if (n1 > 511) n1 = 511;
        wmemcpy(line, lp, (size_t)n1);
        line[n1] = 0;
        /* 去掉首尾空白、全角空格、引号、列表符号、= 前缀、尾部分号/逗号/等号 */
        wchar_t tmp[512];
        const wchar_t *a = line;
        for (;;) {
            while (*a == L' ' || *a == L'\t' || *a == L'\u3000' || *a == L'"' || *a == L'\'' ||
                   *a == L'\u201c' || *a == L'\u201d' || *a == L'\u2018' || *a == L'\u2019' ||
                   *a == L'\u2022' || *a == L'-' && (a == line || a[-1] == L' ')) a++;
            if (*a == L'=' || *a == L'\uff1d') a++;
            else break;
        }
        int m = (int)wcslen(a);
        while (m > 0 && (a[m - 1] == L' ' || a[m - 1] == L'\t' || a[m - 1] == L'\u3000' || a[m - 1] == L';' ||
                         a[m - 1] == L'\uff1b' || a[m - 1] == L',' || a[m - 1] == L'\uff0c' || a[m - 1] == L'=' ||
                         a[m - 1] == L'\uff1d')) m--;
        if (m > 511) m = 511;
        wmemcpy(tmp, a, (size_t)m);
        tmp[m] = 0;
        if (tmp[0]) {
            Q q; wchar_t e[64];
            const wchar_t *sp1 = NULL, *sp2 = NULL;
            if (eval_q(tmp, &q, e, 64, NULL, NULL) || uc_find_sep(tmp, &sp1, &sp2)) {
                wcsncpy(cand, tmp, 511);
                cand[511] = 0;
            }
        }
        if (!*le) break;
        lp = le + 1;
        lines++;
    }
    if (!cand[0]) return 0;   /* 认不出来就按原样粘贴 */
    SendMessageW(h, EM_REPLACESEL, TRUE, (LPARAM)cand);
    return 1;
}

/* v5.30：把输入框选区落在出错的 token 上（原因显示在结果行） */
static void select_error_span(const wchar_t *in, int pos, int len) {
    if (!g_edit) return;
    int ilen = (int)wcslen(in);
    if (ilen <= 0 || pos < 0) return;
    if (pos >= ilen) { pos = ilen - 1; len = 1; }
    if (len < 1) len = 1;
    if (pos + len > ilen) len = ilen - pos;
    SendMessageW(g_edit, EM_SETSEL, pos, pos + len);
}

static void do_eval(void) {
    if (!g_edit) return;
    ac_hide();            /* 求值/切换时收起联想候选 */
    if (g_bar) KillTimer(g_bar, TIMER_PREVIEW);
    wchar_t in[512];
    GetWindowTextW(g_edit, in, 512);
    g_hist_idx = -1;
    if (!in[0]) {
        /* 空输入回车：把上一次结果填回输入框，便于接着改 */
        if (g_last_result[0]) {
            wchar_t last[96];
            wcsncpy(last, g_last_result, 95);
            last[95] = 0;
            SetWindowTextW(g_edit, last);
            int len = GetWindowTextLengthW(g_edit);
            SendMessageW(g_edit, EM_SETSEL, len, len);
        } else {
            g_last_result[0] = 0;
            result_set(L"");
        }
        return;
    }
    /* v6.0：底栏命令（M+/M-/MR/MC/MS、a=3、def f(x)=…、del a、undef f） */
    {
        wchar_t cmd[512], cout[128];
        wcsncpy(cmd, in, 511);
        cmd[511] = 0;
        if (bar_command(cmd, cout, 128)) {
            result_set(cout);
            result_echo(cmd, cout);
            hist_push(cmd);
            do_copy();
            SendMessageW(g_edit, EM_SETSEL, 0, -1);
            return;
        }
    }
    wchar_t expr[612], err[64], out[128], plain[96], grp[128];
    finish_expr(in, expr, 612);
    /* v5.30：日期算式先算（今天+30天 / 2026-12-28 - 2026-12-01），别让 2026-12-28 被当普通减法 */
    {
        wchar_t dplain[96], ddisp[128], derr[64];
        int dr = date_eval(in, date_today_days(), dplain, 96, ddisp, 128, derr, 64);
        if (dr != 0) {
            if (dr == 1) {
                wcsncpy(g_last_result, dplain, 95);
                g_last_result[95] = 0;
                result_set(ddisp);
                result_echo(in, ddisp);
                hist_push(in);
                do_copy();
                SendMessageW(g_edit, EM_SETSEL, 0, -1);
            } else {
                swprintf(out, 128, L"= 错误：%ls", derr[0] ? derr : L"日期写法有误");
                result_set(out);
                result_echo(in, out);
            }
            return;
        }
    }
    int epos = -1, elen = 0;
    Q q;
    if (eval_q(expr, &q, err, 64, &epos, &elen)) {
        wchar_t un[48];
        q_display(&q, plain, 96, grp, 128, un, 48);
        if (un[0]) {
            swprintf(out, 128, L"= %ls %ls", grp, un);
            swprintf(g_last_result, 96, L"%ls %ls", plain, un);
        } else {
            swprintf(out, 128, L"= %ls", grp);
            wcsncpy(g_last_result, plain, 95);
            g_last_result[95] = 0;
        }
        result_set(out);   /* 先定复制按钮显隐（bar_layout），再复制高亮 */
        result_echo(expr, out);
        hist_push(expr);
        do_copy(); /* 回车即复制结果 */
        SendMessageW(g_edit, EM_SETSEL, 0, -1); /* 选中算式，直接输入下一个数即替换 */
    } else {
        wchar_t cerr[64];
        if (bar_conv(in, plain, 96, out, 128, cerr, 64) == 1) {
            wcsncpy(g_last_result, plain, 95);
            g_last_result[95] = 0;
            result_set(out);
            result_echo(in, out);
            hist_push(in);
            do_copy();
            SendMessageW(g_edit, EM_SETSEL, 0, -1);
        } else {
            /* 报错只改显示，保留上次正确结果（复制按钮与 ans 仍可用） */
            swprintf(out, 128, L"= 错误：%ls", cerr[0] ? cerr : err);
            result_set(out);
            result_echo(in, out);
            /* v5.30：算式解析出错时，选中出问题的那一段（换算报错不选） */
            if (!cerr[0] && epos >= 0) {
                int pre = compose_prefix_len(in);
                int p0 = epos - pre;
                if (p0 >= 0) select_error_span(in, p0, elen);
            }
        }
    }
}

/* 底栏双击判定：整条底栏（含输入框）都算，容忍间隔/位移比系统默认略大 */
static int dbl_click_hit(HWND h) {
    POINT p;
    GetCursorPos(&p);
    DWORD now = GetTickCount();
    DWORD dct = GetDoubleClickTime();
    if (!dct || dct > 900) dct = 500;
    int tx = GetSystemMetrics(SM_CXDOUBLECLK), ty = GetSystemMetrics(SM_CYDOUBLECLK);
    if (tx < DP(10)) tx = DP(10);
    if (ty < DP(8)) ty = DP(8);
    int hit = g_last_click_hwnd == h && g_last_click_tick &&
              (now - g_last_click_tick) <= dct &&
              abs(p.x - g_last_click_pt.x) <= tx &&
              abs(p.y - g_last_click_pt.y) <= ty;
    if (hit) {
        g_last_click_tick = 0;
        g_last_click_hwnd = NULL;
        return 1;
    }
    g_last_click_tick = now;
    g_last_click_hwnd = h;
    g_last_click_pt = p;
    return 0;
}

/* ---- 括号自动成对（底栏输入框）：输入 ( 立刻补 )，光标留在中间 ---- */
static int paren_auto_open(HWND h, wchar_t open) {
    DWORD sel = (DWORD)SendMessageW(h, EM_GETSEL, 0, 0);
    int s = LOWORD(sel), e = HIWORD(sel);
    if (s != e) return 0;                    /* 有选区时走默认替换，不自动补 */
    wchar_t pair[3];
    pair[0] = open;
    pair[1] = (open == L'(') ? L')' : 0xFF09;
    pair[2] = 0;
    SendMessageW(h, EM_REPLACESEL, TRUE, (LPARAM)pair);
    SendMessageW(h, EM_SETSEL, s + 1, s + 1);
    return 1;
}
/* 键入 ) 时若光标后紧邻一个 ) 且前面还有没闭合的 (，就跳过它（不重复插入） */
static int paren_auto_close(HWND h, wchar_t close) {
    wchar_t buf[512];
    DWORD sel = (DWORD)SendMessageW(h, EM_GETSEL, 0, 0);
    int s = LOWORD(sel), e = HIWORD(sel);
    if (s != e) return 0;
    GetWindowTextW(h, buf, 512);
    int len = (int)wcslen(buf);
    if (s >= len || !is_close_paren(buf[s])) return 0;
    int bal = 0;
    for (int i = 0; i < s; i++) {
        if (is_open_paren(buf[i])) bal++;
        else if (is_close_paren(buf[i]) && bal > 0) bal--;
    }
    if (bal <= 0) return 0;                  /* 前面没有待闭合的左括号：照常插入 */
    SendMessageW(h, EM_SETSEL, s + 1, s + 1);
    return 1;
}
/* 退格删掉紧邻的 "(" 且光标后就是 ")" 时成对一起删 */
static int paren_auto_bs(HWND h) {
    wchar_t buf[512];
    DWORD sel = (DWORD)SendMessageW(h, EM_GETSEL, 0, 0);
    int s = LOWORD(sel), e = HIWORD(sel);
    if (s != e || s < 1) return 0;
    GetWindowTextW(h, buf, 512);
    int len = (int)wcslen(buf);
    if (s >= len || !is_open_paren(buf[s - 1]) || !is_close_paren(buf[s])) return 0;
    SendMessageW(h, EM_SETSEL, s - 1, s + 1);
    SendMessageW(h, EM_REPLACESEL, TRUE, (LPARAM)L"");
    SendMessageW(h, EM_SETSEL, s - 1, s - 1);
    return 1;
}

static LRESULT CALLBACK edit_proc(HWND h, UINT msg, WPARAM wp, LPARAM lp) {
    if (msg == WM_KEYDOWN && wp == VK_TAB) {
        /* Tab 接受联想候选（底栏里 Tab 本来没有用途）；候选没弹时不拦截 */
        if (ac_visible()) { ac_accept(); return 0; }
    }
    if (msg == WM_KEYDOWN && wp == VK_RETURN) {
        if (GetKeyState(VK_CONTROL) & 0x8000) {   /* v5.30：Ctrl+Enter 把当前结果累加进 Σ */
            sum_add_current();
            return 0;
        }
        do_eval();
        return 0;
    }
    if (msg == WM_KEYDOWN && wp == VK_ESCAPE) {
        if (ac_visible()) { ac_hide(); return 0; }   /* 先只收候选窗，不清输入 */
        /* 输入非空先清空输入（结果一并清掉），空了再收起表格面板 */
        if (GetWindowTextLengthW(g_edit) > 0) {
            g_hist_idx = -1;
            SetWindowTextW(g_edit, L"");
            bar_preview();
        } else {
            hide_panel();
        }
        return 0;
    }
    if (msg == WM_KEYDOWN && wp == VK_F1) { show_help(); return 0; }
    if (msg == WM_MOUSEWHEEL && ac_visible()) {   /* 焦点在输入框时滚轮也能滚候选列表 */
        int d = GET_WHEEL_DELTA_WPARAM(wp);
        ac_scroll(d > 0 ? -3 : 3);
        return 0;
    }
    if (msg == WM_KEYDOWN && (wp == VK_UP || wp == VK_DOWN)) {
        if (ac_visible()) { ac_move(wp == VK_UP ? -1 : 1); return 0; }
        hist_nav(wp == VK_UP ? -1 : 1);
        return 0;
    }
    if (msg == WM_KILLFOCUS) ac_hide();   /* 失焦（点了别处/面板）收起候选窗 */
    if (msg == WM_PASTE) {
        if (paste_clean(h)) { ac_update(); return 0; }
    }
    if (msg == WM_CHAR) {
        if (wp == L'\r' || wp == L'\n' || wp == 27) return 0;
        /* 按 = 直接出结果；但 a=3 / def f(x)=… / solve(x=…) 里的等号要当文本 */
        if ((wp == L'=' || wp == 0xFF1D) && !eq_as_text(h)) { do_eval(); return 0; }
        if (wp >= 0x20 && wp != 0x7f) g_hist_idx = -1;
        /* 括号自动成对：输入 ( 补 )；光标后已有 ) 时跳过；退格把空 () 成对删掉 */
        int ph = 0;
        if (wp == L'(' || wp == 0xFF08) ph = paren_auto_open(h, (wchar_t)wp);
        else if (wp == L')' || wp == 0xFF09) ph = paren_auto_close(h, (wchar_t)wp);
        else if (wp == 8) ph = paren_auto_bs(h);
        if (ph) { ac_update(); return 0; }
    }
    if (msg == WM_CONTEXTMENU) { show_menu(); return 0; } /* 输入框上右键也弹底栏菜单 */
    if (msg == WM_LBUTTONDBLCLK) {
        /* 输入框里双击也开合表格（原生 EDIT 会吃掉双击做选词） */
        g_last_click_tick = 0;
        g_last_click_hwnd = NULL;
        toggle_panel();
        return 0;
    }
    if (msg == WM_LBUTTONDOWN && dbl_click_hit(h)) {
        toggle_panel();
        return 0;
    }
    LRESULT ac_r = CallWindowProcW(g_edit_old, h, msg, wp, lp);
    /* 打字 / 退格 / 删除后按光标前的词刷新联想候选 */
    if (msg == WM_CHAR && (wp == 8 || wp == 0x7f || wp >= 0x20)) ac_update();
    return ac_r;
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

/* ==== AUTOCOMPLETE (START) ==== */
/* 底栏输入联想：函数表 + 单位词典 + 历史算式，输入到第 2 个字母才弹。
 * 换算语境（"... MPa to " / "... m -> "）改列同类可换算单位，右侧顺手显示换算结果预览（ac_conv_fill）。
 * 候选窗是不抢焦点的 topmost 弹窗（底栏嵌在任务栏里），默认向上弹以免出屏；
 * Tab/点击接受，↑↓ 选择，Esc 关闭（都由 edit_proc 转发）。 */
#define AC_MAX 64           /* 换算目标候选上限（整类单位全列，不再截到 8 条） */
#define AC_VIS 8            /* 候选窗一次可见 8 行，超出用滚轮 / ↑↓ 滚动 */
#define AC_CAP 5            /* 函数 / 单位 / 历史候选最多 5 行 */
#define AC_ROW_H 26
#define AC_HINT_H 22
#define AC_POP_W 252

typedef struct {
    wchar_t ins[44];    /* 接受后插入输入框的文本 */
    wchar_t sig[44];    /* 候选行主文本：函数签名 / 单位名 / 历史算式 */
    wchar_t desc[28];   /* 右侧中文说明（换算目标候选放换算结果预览） */
    int kind;           /* 0 函数 1 单位 2 历史 3 换算目标 */
    int s, e;           /* 接受时要替换的输入框字符范围 [s,e) */
} AcItem;

typedef struct { const wchar_t *name, *sig, *desc; } AcFunc;
/* 顺序即同前缀时的排列顺序（log 先 log(x)，再 log10，再 log(x, b)） */
static const AcFunc g_ac_funcs[] = {
    { L"sqrt",  L"sqrt(x)",     L"开平方" },
    { L"sin",   L"sin(x)",      L"正弦（弧度）" },
    { L"sinh",  L"sinh(x)",     L"双曲正弦" },
    { L"cos",   L"cos(x)",      L"余弦（弧度）" },
    { L"cosh",  L"cosh(x)",     L"双曲余弦" },
    { L"tan",   L"tan(x)",      L"正切（弧度）" },
    { L"tanh",  L"tanh(x)",     L"双曲正切" },
    { L"sind",  L"sind(x)",     L"正弦（角度）" },
    { L"cosd",  L"cosd(x)",     L"余弦（角度）" },
    { L"tand",  L"tand(x)",     L"正切（角度）" },
    { L"asin",  L"asin(x)",     L"反正弦（弧度）" },
    { L"acos",  L"acos(x)",     L"反余弦（弧度）" },
    { L"atan",  L"atan(x)",     L"反正切（弧度）" },
    { L"atan2", L"atan2(y, x)", L"坐标反正切（弧度）" },
    { L"asind", L"asind(x)",    L"反正弦（角度）" },
    { L"acosd", L"acosd(x)",    L"反余弦（角度）" },
    { L"atand", L"atand(x)",    L"反正切（角度）" },
    { L"atanh", L"atanh(x)",    L"反双曲正切" },
    { L"asinh", L"asinh(x)",    L"反双曲正弦" },
    { L"acosh", L"acosh(x)",    L"反双曲余弦" },
    { L"abs",   L"abs(x)",      L"绝对值" },
    { L"ln",    L"ln(x)",       L"自然对数" },
    { L"log",   L"log(x)",      L"对数（底 10）" },
    { L"log10", L"log10(x)",    L"常用对数" },
    { L"log2",  L"log2(x)",     L"以 2 为底的对数" },
    { L"log",   L"log(x, b)",   L"以 b 为底的对数" },
    { L"exp",   L"exp(x)",      L"e 的 x 次方" },
    { L"cbrt",  L"cbrt(x)",     L"立方根" },
    { L"hypot", L"hypot(a, b)", L"直角三角形斜边" },
    { L"deg",   L"deg(x)",      L"弧度转角度" },
    { L"rad",   L"rad(x)",      L"角度转弧度" },
    { L"gcd",   L"gcd(a, b)",   L"最大公约数" },
    { L"lcm",   L"lcm(a, b)",   L"最小公倍数" },
    { L"floor", L"floor(x)",    L"向下取整" },
    { L"ceil",  L"ceil(x)",     L"向上取整" },
    { L"round", L"round(x)",    L"四舍五入取整" },
    { L"round", L"round(x, n)", L"四舍五入到 n 位" },
    { L"mod",   L"mod(a, b)",   L"取余" },
    { L"pow",   L"pow(a, b)",   L"a 的 b 次方" },
    { L"min",   L"min(a, …)",   L"最小值" },
    { L"max",   L"max(a, …)",   L"最大值" },
    { L"c",     L"C(n, k)",     L"组合数" },
    { L"p",     L"P(n, k)",     L"排列数" },
};

static AcItem g_ac_items[AC_MAX];
static int g_ac_n = 0, g_ac_sel = 0, g_ac_top = 0;   /* g_ac_top = 候选窗首行下标（滚动） */
static int ac_vis_n(void) { return g_ac_n < AC_VIS ? g_ac_n : AC_VIS; }
static void ac_sync_top(void) {
    int vis = ac_vis_n();
    if (vis <= 0) { g_ac_top = 0; return; }
    if (g_ac_sel < g_ac_top) g_ac_top = g_ac_sel;
    if (g_ac_sel >= g_ac_top + vis) g_ac_top = g_ac_sel - vis + 1;
    if (g_ac_top > g_ac_n - vis) g_ac_top = g_ac_n - vis;
    if (g_ac_top < 0) g_ac_top = 0;
}
static HWND g_ac_wnd = NULL;

static int ac_rowh(void) { return DP(AC_ROW_H); }
static int ac_hinth(void) { return DP(AC_HINT_H); }

/* 取词字符：字母 + 单位名里会出现的符号（² ³ · ° µ Ω /），数字与运算符断开 */
static int ac_is_tok(wchar_t c) {
    if ((c >= L'a' && c <= L'z') || (c >= L'A' && c <= L'Z')) return 1;
    return c == L'\u00b0' || c == L'\u00b2' || c == L'\u00b3' || c == L'\u00b7' ||
           c == L'\u00b5' || c == L'\u03bc' || c == L'\u03a9' || c == L'/';
}

static int ac_lower(wchar_t c) {
    return (c >= L'A' && c <= L'Z') ? (int)(c + 32) : (int)c;
}

/* 不区分大小写的前缀匹配（tok 可短于 name 也可等于 name） */
static int ac_pfx(const wchar_t *tok, int tl, const wchar_t *name) {
    for (int i = 0; i < tl; i++) {
        if (!name[i]) return 0;
        if (ac_lower(tok[i]) != ac_lower(name[i])) return 0;
    }
    return 1;
}

static int ac_dup(const wchar_t *s) {
    for (int i = 0; i < g_ac_n; i++) if (!wcscmp(g_ac_items[i].sig, s)) return 1;
    return 0;
}

static void ac_paint(HDC dc, int w, int h) {
    int dark = g_theme.dark;
    COLORREF bg = dark ? RGB(44, 44, 44) : RGB(255, 255, 255);
    COLORREF bd = dark ? RGB(74, 74, 74) : RGB(207, 207, 207);
    COLORREF fg = dark ? RGB(242, 242, 242) : RGB(26, 26, 26);
    COLORREF mu = dark ? RGB(154, 154, 154) : RGB(106, 106, 106);
    COLORREF sl = dark ? RGB(31, 74, 107) : RGB(219, 234, 247);
    COLORREF mk = dark ? RGB(76, 194, 255) : RGB(0, 120, 212);
    COLORREF hb = dark ? RGB(35, 35, 35) : RGB(245, 245, 245);
    RECT rc = { 0, 0, w, h };
    HBRUSH b = CreateSolidBrush(bg);
    FillRect(dc, &rc, b);
    DeleteObject(b);
    SetBkMode(dc, TRANSPARENT);
    int rh = ac_rowh(), hh = ac_hinth();
    HFONT fs = CreateFontW(-DP(10), 0, 0, 0, FW_NORMAL, 0, 0, 0, DEFAULT_CHARSET,
                           OUT_DEFAULT_PRECIS, CLIP_DEFAULT_PRECIS, CLEARTYPE_QUALITY,
                           DEFAULT_PITCH | FF_SWISS, L"Microsoft YaHei");
    HGDIOBJ old_font = SelectObject(dc, g_font_ui ? g_font_ui : GetStockObject(DEFAULT_GUI_FONT)); /* 删 fs 前要还回去 */
    int nvis = ac_vis_n(), has_sb = (g_ac_n > nvis);
    for (int k = 0; k < nvis; k++) {
        int i = g_ac_top + k;
        if (i >= g_ac_n) break;
        RECT rr = { DP(1), DP(1) + k * rh, w - DP(1), DP(1) + (k + 1) * rh };
        if (i == g_ac_sel) {
            HBRUSH sb = CreateSolidBrush(sl);
            FillRect(dc, &rr, sb);
            DeleteObject(sb);
            RECT mr = { DP(1), rr.top + DP(3), DP(1) + DP(3), rr.bottom - DP(3) };
            HBRUSH mb = CreateSolidBrush(mk);
            FillRect(dc, &mr, mb);
            DeleteObject(mb);
        }
        SelectObject(dc, g_font_ui ? g_font_ui : GetStockObject(DEFAULT_GUI_FONT));
        SetTextColor(dc, fg);
        RECT tr = { DP(11), rr.top, w - DP(82), rr.bottom };
        DrawTextW(dc, g_ac_items[i].sig, -1, &tr,
                  DT_LEFT | DT_VCENTER | DT_SINGLELINE | DT_NOPREFIX | DT_END_ELLIPSIS);
        SelectObject(dc, fs);
        SetTextColor(dc, mu);
        RECT dr = { w - DP(82), rr.top, w - (has_sb ? DP(13) : DP(8)), rr.bottom };
        DrawTextW(dc, g_ac_items[i].desc, -1, &dr,
                  DT_RIGHT | DT_VCENTER | DT_SINGLELINE | DT_NOPREFIX | DT_END_ELLIPSIS);
    }
    /* 超过一屏时右侧画滚动条（轨道 + 按 g_ac_top 比例定位的滑块） */
    if (has_sb && nvis > 0) {
        int th = DP(1) + nvis * rh;
        RECT trk = { w - DP(5), DP(3), w - DP(2), th - DP(1) };
        HBRUSH tbr = CreateSolidBrush(dark ? RGB(58, 58, 58) : RGB(228, 228, 228));
        FillRect(dc, &trk, tbr);
        DeleteObject(tbr);
        int kh = th - DP(4), thumb = kh * nvis / g_ac_n;
        if (thumb < DP(14)) thumb = DP(14);
        int span = g_ac_n - nvis;
        int ty = DP(3) + (span > 0 ? (kh - thumb) * g_ac_top / span : 0);
        RECT bar = { w - DP(5), ty, w - DP(2), ty + thumb };
        HBRUSH bbr = CreateSolidBrush(dark ? RGB(110, 110, 110) : RGB(150, 150, 150));
        FillRect(dc, &bar, bbr);
        DeleteObject(bbr);
    }
    /* 底部提示条 + 序号计数 */
    RECT hr = { DP(1), h - hh - DP(1), w - DP(1), h - DP(1) };
    HBRUSH hbr = CreateSolidBrush(hb);
    FillRect(dc, &hr, hbr);
    DeleteObject(hbr);
    RECT ln = { DP(1), hr.top, w - DP(1), hr.top + DP(1) };
    HBRUSH lbr = CreateSolidBrush(bd);
    FillRect(dc, &ln, lbr);
    DeleteObject(lbr);
    SelectObject(dc, fs);
    SetTextColor(dc, mu);
    RECT tr = { DP(10), hr.top, w - DP(44), hr.bottom };
    DrawTextW(dc, L"↑↓ 选择   Tab 接受   Esc 关闭", -1, &tr,
              DT_LEFT | DT_VCENTER | DT_SINGLELINE | DT_NOPREFIX);
    wchar_t cnt[16];
    swprintf(cnt, 16, L"%d/%d", g_ac_sel + 1, g_ac_n);
    RECT cr = { w - DP(46), hr.top, w - DP(8), hr.bottom };
    DrawTextW(dc, cnt, -1, &cr, DT_RIGHT | DT_VCENTER | DT_SINGLELINE | DT_NOPREFIX);
    SelectObject(dc, old_font);   /* 先把旧字体选回去；fs 还选在 dc 里时 DeleteObject 会失败、每画一次漏一个字体句柄 */
    DeleteObject(fs);
    HBRUSH fb = CreateSolidBrush(bd);
    FrameRect(dc, &rc, fb);
    DeleteObject(fb);
}

static LRESULT CALLBACK ac_proc(HWND h, UINT msg, WPARAM wp, LPARAM lp) {
    (void)wp;
    switch (msg) {
    case WM_MOUSEACTIVATE:
        return MA_NOACTIVATE;            /* 点候选不抢输入框焦点 */
    case WM_ERASEBKGND:
        return 1;
    case WM_PAINT: {
        PAINTSTRUCT ps;
        HDC dc = BeginPaint(h, &ps);
        RECT rc;
        GetClientRect(h, &rc);
        ac_paint(dc, rc.right, rc.bottom);
        EndPaint(h, &ps);
        return 0;
    }
    case WM_SETCURSOR:
        SetCursor(LoadCursorW(NULL, IDC_HAND));
        return TRUE;
    case WM_MOUSEMOVE: {
        int i = g_ac_top + (GET_Y_LPARAM(lp) - DP(1)) / ac_rowh();
        if (i >= 0 && i < g_ac_top + ac_vis_n() && i < g_ac_n && i != g_ac_sel) {
            g_ac_sel = i;
            InvalidateRect(h, NULL, FALSE);
        }
        return 0;
    }
    case WM_LBUTTONDOWN: {
        int i = g_ac_top + (GET_Y_LPARAM(lp) - DP(1)) / ac_rowh();
        if (i >= 0 && i < g_ac_top + ac_vis_n() && i < g_ac_n) {
            g_ac_sel = i;
            ac_accept();
        }
        return 0;
    }
    case WM_MOUSEWHEEL: {
        int d = GET_WHEEL_DELTA_WPARAM(wp);
        ac_scroll(d > 0 ? -3 : 3);
        return 0;
    }
    }
    return DefWindowProcW(h, msg, wp, lp);
}

static HWND ac_ensure(void) {
    if (g_ac_wnd && IsWindow(g_ac_wnd)) return g_ac_wnd;
    g_ac_wnd = CreateWindowExW(WS_EX_TOOLWINDOW | WS_EX_NOACTIVATE | WS_EX_TOPMOST,
                               L"ExcelCalcCand", L"", WS_POPUP,
                               0, 0, 10, 10, NULL, NULL, g_hinst, NULL);
    return g_ac_wnd;
}

static int ac_visible(void) { return g_ac_wnd && IsWindowVisible(g_ac_wnd); }

static void ac_hide(void) {
    if (g_ac_wnd && IsWindowVisible(g_ac_wnd)) ShowWindow(g_ac_wnd, SW_HIDE);
    g_ac_n = 0;
    g_ac_sel = 0;
    g_ac_top = 0;
}

static void ac_place(void) {
    HWND h = g_ac_wnd;
    if (!h) return;
    RECT er = { 0, 0, 0, 0 }, br = { 0, 0, 0, 0 };
    if (g_edit) GetWindowRect(g_edit, &er);
    if (g_bar) GetWindowRect(g_bar, &br);
    else br = er;
    int w = DP(AC_POP_W);
    int ew = er.right - er.left;
    if (ew > w) w = ew;
    if (w > DP(320)) w = DP(320);
    if (w < DP(180)) w = DP(180);
    int hgt = ac_vis_n() * ac_rowh() + ac_hinth() + DP(2);
    MONITORINFO mi;
    memset(&mi, 0, sizeof(mi));
    mi.cbSize = sizeof(mi);
    HMONITOR mon = MonitorFromWindow(g_bar ? g_bar : g_edit, MONITOR_DEFAULTTONEAREST);
    GetMonitorInfoW(mon, &mi);
    int x = er.left;
    if (x + w > mi.rcWork.right) x = mi.rcWork.right - w;
    if (x < mi.rcWork.left) x = mi.rcWork.left;
    /* 底栏贴在任务栏里（屏幕底）：候选窗向上弹，不挡输入行也不出屏；上方放不下才向下 */
    int y = br.top - hgt - DP(4);
    if (y < mi.rcWork.top) y = br.bottom + DP(4);
    SetWindowPos(h, HWND_TOPMOST, x, y, w, hgt, SWP_NOACTIVATE | SWP_NOOWNERZORDER);
    HRGN rgn = CreateRoundRectRgn(0, 0, w + 1, hgt + 1, DP(10), DP(10));
    if (rgn) SetWindowRgn(h, rgn, TRUE);
    ShowWindow(h, SW_SHOWNOACTIVATE);
    InvalidateRect(h, NULL, TRUE);
}

static void ac_show(void) {
    if (!ac_ensure()) return;
    ac_place();
}

static void ac_move(int dir) {
    if (!ac_visible() || g_ac_n <= 0) return;
    g_ac_sel = (g_ac_sel + dir + g_ac_n) % g_ac_n;
    ac_sync_top();
    InvalidateRect(g_ac_wnd, NULL, FALSE);
}

/* 滚轮滚动候选列表（只滚动，不改选中项；选中项被滚出可视区时跟着夹回边界）。 */
static void ac_scroll(int rows) {
    if (!ac_visible() || g_ac_n <= 0) return;
    int vis = ac_vis_n(), max = g_ac_n - vis;
    if (max < 0) max = 0;
    g_ac_top += rows;
    if (g_ac_top > max) g_ac_top = max;
    if (g_ac_top < 0) g_ac_top = 0;
    if (g_ac_sel < g_ac_top) g_ac_sel = g_ac_top;
    if (g_ac_sel >= g_ac_top + vis) g_ac_sel = g_ac_top + vis - 1;
    InvalidateRect(g_ac_wnd, NULL, FALSE);
}

static void ac_accept(void) {
    if (!ac_visible() || g_ac_n <= 0 || !g_edit) return;
    AcItem *it = &g_ac_items[g_ac_sel];
    wchar_t ins[52];
    int add_sp = 0;
    /* 换算目标：输入停在 "to"（或 ->/→）后面没打空格时，接受单位要自动补一个空格，
       否则会拼成 "MPatoGPa" 认不出换算写法 */
    if (it->kind == 3 && it->s > 0) {
        wchar_t cur[512];
        GetWindowTextW(g_edit, cur, 512);
        int cl = (int)wcslen(cur);
        if (it->s <= cl) {
            wchar_t pc = cur[it->s - 1];
            if (pc != L' ' && pc != L'\t') add_sp = 1;
        }
    }
    int off = 0;
    if (add_sp) ins[off++] = L' ';
    wcsncpy(ins + off, it->ins, 47);
    ins[off + 47] = 0;
    int nl = (int)wcslen(ins), in_paren = 0;
    if (nl > 0 && (ins[nl - 1] == L'(' || ins[nl - 1] == 0xFF08) && nl < 51) {
        ins[nl] = (ins[nl - 1] == L'(') ? L')' : 0xFF09;   /* 函数名后自动补右括号 */
        ins[nl + 1] = 0;
        nl++;
        in_paren = 1;
    }
    SendMessageW(g_edit, EM_SETSEL, it->s, it->e);
    SendMessageW(g_edit, EM_REPLACESEL, FALSE, (LPARAM)ins);
    int np = it->s + nl - in_paren;   /* 光标放在括号中间 */
    SendMessageW(g_edit, EM_SETSEL, np, np);
    ac_hide();
    SetFocus(g_edit);
    if (it->kind == 0) funcuse_push(it->ins);   /* v5.30：记下常用函数，下次联想排前 */
    preview_schedule();   /* 接受后马上刷新预览（EN_CHANGE 已排 150ms 防抖） */
}

/* 换算目标候选：输入 "... <单位> to " 后列出同类可换算单位，右侧顺手显示换算结果预览。
   不是换算语境返回 -1（调用方继续做函数 / 单位 / 历史联想）。 */
static int ac_conv_fill(const wchar_t *in, int caret) {
    int idx[AC_MAX], si = -1, ts = 0;
    int n = uc_conv_ctx(in, caret, idx, AC_MAX, &si, &ts);
    if (n < 0 || si < 0) return -1;
    /* 左边算式求值，给每行算换算结果 */
    double v = 0;
    int hasv = 0;
    wchar_t pre[512], left[256], expr[256], lerr[64];
    if (caret > 511) caret = 511;
    memcpy(pre, in, (size_t)caret * sizeof(wchar_t));
    pre[caret] = 0;
    const wchar_t *sep = NULL, *sep2 = NULL;
    if (uc_find_sep(pre, &sep, &sep2)) {
        trim_range(pre, sep, left, 256);
        size_t ul = wcslen(g_uc[si].name), ll = wcslen(left);
        if (ll >= ul) {
            trim_range(left, left + (ll - ul), expr, 256);
            if (expr[0] && eval_expression(expr, &v, lerr, 64) && isfinite(v)) hasv = 1;
        }
    }
    const wchar_t *cn = (g_uc[si].cat >= 0 && g_uc[si].cat < g_ucc_n) ? g_ucc[g_uc[si].cat].name : L"单位";
    /* 光标后面还接着同类字（在中间改写目标单位）时，把整段目标词都替换掉 */
    int e = caret;
    while (in[e] && ac_is_tok(in[e]) && e - ts < 40) e++;
    for (int k = 0; k < n && g_ac_n < AC_MAX; k++) {
        int ui = idx[k];
        AcItem *it = &g_ac_items[g_ac_n++];
        swprintf(it->sig, 44, L"%ls", g_uc[ui].name);
        swprintf(it->desc, 28, L"%ls", cn);
        if (hasv) {
            double res = (v * g_uc[si].mul + g_uc[si].add - g_uc[ui].add) / g_uc[ui].mul;
            if (isfinite(res)) {
                wchar_t pv[28];
                swprintf(pv, 28, L"%.6g", res);
                swprintf(it->desc, 28, L"%ls", pv);
            }
        }
        swprintf(it->ins, 44, L"%ls", g_uc[ui].name);
        it->kind = 3;
        it->s = ts; it->e = e;
    }
    return n;
}

/* 读取输入框文本，取光标前的词，与函数表 / 单位词典 / 历史匹配并弹窗 */
static int ac_func_in_use(const wchar_t *name) {
    const wchar_t *p = g_func_use;
    while (*p) {
        const wchar_t *e = wcschr(p, L',');
        size_t n = e ? (size_t)(e - p) : wcslen(p);
        if (n == wcslen(name) && !wcsncmp(p, name, n)) return 1;
        if (!e) break;
        p = e + 1;
    }
    return 0;
}
static void ac_add_func(size_t idx, int ts, int caret) {
    const AcFunc *f = &g_ac_funcs[idx];
    if (ac_dup(f->sig)) return;
    AcItem *it = &g_ac_items[g_ac_n++];
    swprintf(it->sig, 44, L"%ls", f->sig);
    swprintf(it->desc, 28, L"%ls", f->desc);
    const wchar_t *p = wcschr(f->sig, L'(');
    size_t nl = p ? (size_t)(p - f->sig) + 1 : wcslen(f->sig);
    if (nl > 43) nl = 43;
    wcsncpy(it->ins, f->sig, nl);
    it->ins[nl] = 0;
    it->kind = 0;
    it->s = ts; it->e = caret;
}
/* v5.30：记下用过的函数（小写名，最近在前，最多 12 个），下次联想时排前面 */
static void funcuse_push(const wchar_t *ins) {
    wchar_t key[32];
    int k = 0;
    for (const wchar_t *p = ins; *p && *p != L'(' && *p != 0xFF08 && k < 30; p++)
        key[k++] = (wchar_t)ac_lower(*p);
    key[k] = 0;
    if (!key[0]) return;
    wchar_t out[200];
    swprintf(out, 200, L"%ls", key);
    int cnt = 1;
    const wchar_t *p = g_func_use;
    while (*p && cnt < 12) {
        const wchar_t *e = wcschr(p, L',');
        size_t n = e ? (size_t)(e - p) : wcslen(p);
        if (n > 0 && n < 31) {
            wchar_t tok[32];
            wcsncpy(tok, p, n);
            tok[n] = 0;
            if (wcscmp(tok, key)) {
                size_t cur = wcslen(out);
                if (cur + n + 2 < 200) {
                    out[cur] = L',';
                    wcsncpy(out + cur + 1, tok, n);
                    out[cur + 1 + n] = 0;
                    cnt++;
                }
            }
        }
        if (!e) break;
        p = e + 1;
    }
    wcscpy(g_func_use, out);
    reg_set_sz(L"FuncUse", g_func_use);
}

static void ac_update(void) {
    if (!g_edit) return;
    uc_load_dict();      /* 词典被外部更新时在这里自动重读 */
    wchar_t in[512];
    GetWindowTextW(g_edit, in, 512);
    int len = (int)wcslen(in);
    DWORD sel = (DWORD)SendMessageW(g_edit, EM_GETSEL, 0, 0);
    int caret = (int)HIWORD(sel);
    if (caret < 0 || caret > len) caret = len;
    g_ac_n = 0;
    g_ac_sel = 0;
    /* 换算语境（"... MPa to " / "... m -> "）：只列同类可换算单位，独占候选列表 */
    if (ac_conv_fill(in, caret) < 0) {
    int ts = caret;
    while (ts > 0 && ac_is_tok(in[ts - 1]) && caret - ts < 40) ts--;
    while (ts < caret && in[ts] == L'/') ts++;
    int tl = caret - ts;
    /* v5.30：历史优先——输入满 2 字符先列命中的历史（最多 3 条），接受时替换整段输入 */
    if (len >= 2) {
        for (int i = 0; i < g_hist_n && g_ac_n < 3; i++) {
            if (!g_hist[i][0]) continue;
            int ok = 1;
            for (int k = 0; k < len; k++) {
                if (!g_hist[i][k] || ac_lower(g_hist[i][k]) != ac_lower(in[k])) { ok = 0; break; }
            }
            if (!ok || !g_hist[i][len]) continue;
            if (ac_dup(g_hist[i])) continue;
            AcItem *it = &g_ac_items[g_ac_n++];
            swprintf(it->sig, 44, L"%ls", g_hist[i]);
            swprintf(it->desc, 28, L"历史");
            swprintf(it->ins, 44, L"%ls", g_hist[i]);
            it->kind = 2;
            it->s = 0; it->e = len;
        }
    }
    /* 函数 / 单位：光标前词满 2 个字母才匹配，接受时替换该词 */
    if (tl >= 2) {
        size_t nf = sizeof(g_ac_funcs) / sizeof(g_ac_funcs[0]);
        /* 函数：最近用过的（g_func_use）排前 */
        const wchar_t *fp = g_func_use;
        while (*fp && g_ac_n < AC_CAP) {
            const wchar_t *fe = wcschr(fp, L',');
            size_t fn = fe ? (size_t)(fe - fp) : wcslen(fp);
            wchar_t tok[32];
            if (fn > 0 && fn < 31) {
                wcsncpy(tok, fp, fn);
                tok[fn] = 0;
                if (ac_pfx(in + ts, tl, tok)) {
                    for (size_t i = 0; i < nf && g_ac_n < AC_CAP; i++)
                        if (!wcscmp(g_ac_funcs[i].name, tok)) ac_add_func(i, ts, caret);
                }
            }
            if (!fe) break;
            fp = fe + 1;
        }
        /* 其余函数按表里顺序 */
        for (size_t i = 0; i < nf && g_ac_n < AC_CAP; i++) {
            if (ac_func_in_use(g_ac_funcs[i].name)) continue;
            if (!ac_pfx(in + ts, tl, g_ac_funcs[i].name)) continue;
            ac_add_func(i, ts, caret);
        }
        for (int i = 0; i < g_uc_n && g_ac_n < AC_CAP; i++) {
            if (!ac_pfx(in + ts, tl, g_uc[i].name)) continue;
            if (ac_dup(g_uc[i].name)) continue;
            AcItem *it = &g_ac_items[g_ac_n++];
            swprintf(it->sig, 44, L"%ls", g_uc[i].name);
            const wchar_t *cn = (g_uc[i].cat >= 0 && g_uc[i].cat < g_ucc_n) ? g_ucc[g_uc[i].cat].name : L"单位";
            swprintf(it->desc, 28, L"%ls", cn);
            swprintf(it->ins, 44, L"%ls", g_uc[i].name);
            it->kind = 1;
            it->s = ts; it->e = caret;
        }
    }
    /* v6.0：变量 / 自定义函数（1 个字符起提示，排在单位后面） */
    if (tl >= 1) {
        for (int i = g_vars_n - 1; i >= 0 && g_ac_n < AC_CAP; i--) {
            if (!ac_pfx(in + ts, tl, g_vars[i].name)) continue;
            if (ac_dup(g_vars[i].name)) continue;
            AcItem *it = &g_ac_items[g_ac_n++];
            swprintf(it->sig, 44, L"%ls", g_vars[i].name);
            if (g_vars[i].def[0]) swprintf(it->desc, 28, L"= %ls", g_vars[i].def);
            else swprintf(it->desc, 28, L"变量");
            swprintf(it->ins, 44, L"%ls", g_vars[i].name);
            it->kind = 4;
            it->s = ts; it->e = caret;
        }
        for (int i = 0; i < g_defs_n && g_ac_n < AC_CAP; i++) {
            if (!ac_pfx(in + ts, tl, g_defs[i].name)) continue;
            if (ac_dup(g_defs[i].name)) continue;
            AcItem *it = &g_ac_items[g_ac_n++];
            swprintf(it->sig, 44, L"%ls(", g_defs[i].name);
            swprintf(it->desc, 28, L"自定义");
            swprintf(it->ins, 44, L"%ls(", g_defs[i].name);
            it->kind = 0;
            it->s = ts; it->e = caret;
        }
    }
    }
    g_ac_sel = 0;
    g_ac_top = 0;
    if (!g_ac_n) { ac_hide(); return; }
    ac_show();
}
/* ==== AUTOCOMPLETE (END) ==== */

/* 底栏背景：与任务栏实际底色一致的横向渐变（采不到时退回系统主题底色），不再画独立卡片 */
static void bar_fill_bg(HDC dc, int w, int h) {
    if (g_tb_valid) {
        TRIVERTEX v[2];
        memset(v, 0, sizeof(v));
        v[0].x = 0; v[0].y = 0;
        v[0].Red = (COLOR16)(GetRValue(g_tb_l) << 8);
        v[0].Green = (COLOR16)(GetGValue(g_tb_l) << 8);
        v[0].Blue = (COLOR16)(GetBValue(g_tb_l) << 8);
        v[0].Alpha = 0xff00;
        v[1].x = (SHORT)w; v[1].y = (SHORT)h;
        v[1].Red = (COLOR16)(GetRValue(g_tb_r) << 8);
        v[1].Green = (COLOR16)(GetGValue(g_tb_r) << 8);
        v[1].Blue = (COLOR16)(GetBValue(g_tb_r) << 8);
        v[1].Alpha = 0xff00;
        GRADIENT_RECT gr = { 0, 1 };
        if (GradientFill(dc, v, 2, &gr, 1, GRADIENT_FILL_RECT_H)) return;
    }
    RECT rc = { 0, 0, w, h };
    FillRect(dc, &rc, g_br_bar);
}

static void bar_paint(HDC dc, int w, int h) {
    bar_fill_bg(dc, w, h);
    SetBkMode(dc, TRANSPARENT);

    BarGeom g;
    bar_geom(w, h, &g);
    int copied = g_copied_tick && (GetTickCount() - g_copied_tick < 1200);

    /* 输入框：一条细描边的小圆角底，直接浮在任务栏底色上（无外框、无额外卡片） */
    RECT er = { g.fl, g.ft, g.fr, g.fb };
    fill_round(dc, &er, g_theme.edit_bg, DP(8), 1, g_theme.edit_border);

    /* 复制按钮悬停底色 */
    if (g_hover == 2 && g.has_copy) {
        RECT hr = { g.copy_x, g.copy_y, g.copy_x + g.copy_w, g.copy_y + g.copy_h };
        fill_round(dc, &hr, g_theme.hover, DP(8), 0, 0);
    }
    if (g_hover == 3 && g.has_copy && g.has_res) {
        RECT rr0 = { g.res_x, g.res_y, g.res_x + g.res_w, g.res_y + g.res_h };
        fill_round(dc, &rr0, g_theme.hover, DP(6), 0, 0);
    }
    if (g_hover == 5 && g.has_sum) {
        RECT hr = { g.sum_x, g.sum_y, g.sum_x + g.sum_w, g.sum_y + g.sum_h };
        fill_round(dc, &hr, g_theme.hover, DP(8), 0, 0);
    }

    HGDIOBJ old = SelectObject(dc, g_font_ui ? g_font_ui : GetStockObject(DEFAULT_GUI_FONT));

    /* 结果文字：单行在输入框内右侧；双行独占输入框下方一行（左对齐） */
    if (g.has_res) {
        int is_err = (wcsncmp(g_result_text, L"= \u9519\u8bef", 3) == 0);   /* 「= 错误：…」用告警色 */
        SetTextColor(dc, is_err ? g_theme.err : accent_text_color());
        RECT rr = { g.res_x, g.res_y, g.res_x + g.res_w, g.res_y + g.res_h };
        UINT align = g.rows == 2 ? DT_LEFT : DT_RIGHT;
        const wchar_t *rt = g_result_text;
        if (g_result_echo[0]) {
            SIZE ez;
            if (GetTextExtentPoint32W(dc, g_result_echo, (int)wcslen(g_result_echo), &ez) &&
                ez.cx + DP(2) <= rr.right - rr.left) {
                rt = g_result_echo;   /* 放得下就带算式回显：算式 = 结果 */
            }
        }
        if (g.rows == 2 && rt == g_result_echo) rr.left += DP(2);
        DrawTextW(dc, rt, -1, &rr,
                  align | DT_VCENTER | DT_SINGLELINE | DT_END_ELLIPSIS | DT_NOPREFIX);
    }

    /* 复制按钮：只在有结果时出现 */
    if (g.has_copy) {
        SetTextColor(dc, copied ? g_theme.ok : g_theme.text);
        RECT cr = { g.copy_x, g.copy_y, g.copy_x + g.copy_w, g.copy_y + g.copy_h };
        DrawTextW(dc, copied ? L"\u5df2\u590d\u5236" : L"\u590d\u5236", -1, &cr,
                  DT_CENTER | DT_VCENTER | DT_SINGLELINE);
    }

    /* v5.30：累计器 Σ 按钮（点一下把当前结果加进 Σ；有累计值时右上角带小圆点） */
    if (g.has_sum) {
        SetTextColor(dc, g_sum_on ? accent_text_color() : g_theme.text);
        RECT sr = { g.sum_x, g.sum_y, g.sum_x + g.sum_w, g.sum_y + g.sum_h };
        DrawTextW(dc, L"\u03a3", -1, &sr, DT_CENTER | DT_VCENTER | DT_SINGLELINE);
        if (g_sum_on) {
            int r = DP(2);
            int cxp = g.sum_x + g.sum_w - DP(7), cyp = g.sum_y + DP(6);
            HBRUSH dot = CreateSolidBrush(accent_text_color());
            HPEN no = (HPEN)GetStockObject(NULL_PEN);
            HGDIOBJ ob = SelectObject(dc, dot), op = SelectObject(dc, no);
            Ellipse(dc, cxp - r, cyp - r, cxp + r + 1, cyp + r + 1);
            SelectObject(dc, ob);
            SelectObject(dc, op);
            DeleteObject(dot);
        }
    }

    SelectObject(dc, old);
}

static LRESULT CALLBACK bar_proc(HWND hwnd, UINT msg, WPARAM wp, LPARAM lp) {
    switch (msg) {
    case WM_CREATE: {
        g_edit = CreateWindowExW(0, L"EDIT", L"", WS_CHILD | WS_VISIBLE | ES_AUTOHSCROLL | ES_LEFT,
                                 0, 0, 10, 10, hwnd, (HMENU)IDC_BAR_EDIT, g_hinst, NULL);
        SendMessageW(g_edit, WM_SETFONT, (WPARAM)GetStockObject(DEFAULT_GUI_FONT), TRUE);
        g_edit_old = (WNDPROC)SetWindowLongPtrW(g_edit, GWLP_WNDPROC, (LONG_PTR)edit_proc);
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
    case WM_TIMER:
        if (wp == TIMER_PREVIEW) {
            KillTimer(hwnd, TIMER_PREVIEW);
            bar_preview();
            return 0;
        }
        if (wp == TIMER_SUM) {   /* v5.30：Σ 提示 1.7 秒后恢复结果行 */
            KillTimer(hwnd, TIMER_SUM);
            g_sum_tick = 0;
            bar_preview();
            return 0;
        }
        break;
    case WM_CTLCOLOREDIT: {
        HDC dc = (HDC)wp;
        SetTextColor(dc, g_theme.text);
        SetBkColor(dc, g_theme.edit_bg);
        return (LRESULT)g_br_edit;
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
        BarGeom g;
        bar_geom(rc.right, rc.bottom, &g);
        int hv = bar_hit_button(&g, GET_X_LPARAM(lp), GET_Y_LPARAM(lp));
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
        int x = GET_X_LPARAM(lp), y = GET_Y_LPARAM(lp);
        RECT rc;
        GetClientRect(hwnd, &rc);
        BarGeom g;
        bar_geom(rc.right, rc.bottom, &g);
        int hb = bar_hit_button(&g, x, y);
        if (hb == 5) {   /* v5.30：Σ 按钮——累加当前结果 */
            g_last_click_tick = 0;
            g_last_click_hwnd = NULL;
            sum_add_current();
            return 0;
        }
        if (g.has_copy && (hb == 2 || hb == 3)) {
            g_last_click_tick = 0;
            g_last_click_hwnd = NULL;
            do_copy();
            return 0;
        }
        if (dbl_click_hit(hwnd)) {
            g_drag_pending = 0;
            g_drag_active = 0;
            ReleaseCapture();
            toggle_panel();
            return 0;
        }
        /* 输入框以外的底栏区域：按住即拖（整条可拖），拖到别的屏幕就挂到那块屏的任务栏 */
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
    case WM_LBUTTONDBLCLK: {
        /* 双击底栏任意处开合表格面板 */
        g_last_click_tick = 0;
        g_last_click_hwnd = NULL;
        g_drag_pending = 0;
        g_drag_active = 0;
        ReleaseCapture();
        toggle_panel();
        return 0;
    }
    case WM_RBUTTONUP:
    case WM_CONTEXTMENU: {
        /* 右键底栏直接弹菜单（原 ≡ 入口） */
        if (msg == WM_CONTEXTMENU && (HWND)wp == hwnd) {
            POINT p = { GET_X_LPARAM(lp), GET_Y_LPARAM(lp) };
            if (p.x == -1 && p.y == -1) GetCursorPos(&p);
            POINT q = p;
            ScreenToClient(hwnd, &q);
            RECT rc;
            GetClientRect(hwnd, &rc);
            if (q.x < 0 || q.y < 0 || q.x >= rc.right || q.y >= rc.bottom) return 0;
        } else if (msg == WM_CONTEXTMENU) {
            return 0; /* 来自子控件（EDIT）的右键已由 edit_proc 处理 */
        }
        show_menu();
        return 0;
    }
    case WM_LBUTTONUP:
        if (g_drag_pending || g_drag_active) {
            int a = g_drag_active;
            g_drag_pending = 0;
            g_drag_active = 0;
            ReleaseCapture();
            if (a) {
                g_last_click_tick = 0; /* 拖动过就不算双击的前半次 */
                g_last_click_hwnd = NULL;
                bar_drop(1);
            }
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
        if (LOWORD(lp) == HTCLIENT && hwnd == g_bar) {
            POINT p;
            GetCursorPos(&p);
            ScreenToClient(hwnd, &p);
            RECT rc;
            GetClientRect(hwnd, &rc);
            BarGeom g;
            bar_geom(rc.right, rc.bottom, &g);
            int hb2 = bar_hit_button(&g, p.x, p.y);
            int oncopy = (g.has_copy && (hb2 == 2 || hb2 == 3)) || (g.has_sum && hb2 == 5);
            SetCursor(LoadCursorW(NULL, oncopy ? IDC_HAND : IDC_SIZEALL));
            return TRUE;
        }
        break;
    case WM_COMMAND:
        if (LOWORD(wp) == IDC_BAR_EDIT && HIWORD(wp) == EN_CHANGE) { sync_schedule(); preview_schedule(); }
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
            ac_hide();
            g_bar = NULL;
            g_edit = NULL;
            g_embedded = 0;
            g_overlay = 0;
            g_taskbar = NULL;
            g_attach_host = NULL;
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
    if (g_msg_wr_style && msg == g_msg_wr_style) {
        /* WinRust 换了样式/配色：立即重读它的设置与调色文件并重画，落位缓存作废（v5.29） */
        wr_cfg_load(1);
        g_ovp_valid = 0;
        theme_refresh();
        return 0;
    }
    if (msg == WM_QUERYENDSESSION) {
        /* v5.34：系统关机/注销/重启会先问这里；记一行日志，允许结束 */
        diag_log(L"系统请求结束会话（关机/注销/重启）");
        return TRUE;
    }
    if (msg == WM_ENDSESSION) {
        /* v5.34：真在关机/注销 → 清掉 running.flag 并写「退出」，下次启动不再误报上次没正常退出 */
        if (wp) {
            diag_log(L"系统正在关机/注销，按正常退出处理");
            diag_shutdown();
        }
        return 0;
    }
    switch (msg) {
    case WM_TRAY:
        if (LOWORD(lp) == WM_LBUTTONUP || LOWORD(lp) == NIN_BALLOONUSERCLICK) toggle_panel();
        else if (LOWORD(lp) == WM_RBUTTONUP) show_menu();
        return 0;
    case WM_APP_UPD:
        switch (wp) {
        case 1: { /* 下载进度 */
            wchar_t pct[24];
            swprintf(pct, 24, L"%d", (int)lp);
            upd_push(L"downloading", pct, L"");
            break;
        }
        case 4: upd_push(L"extracting", L"", L""); break; /* 下载线程启动脚本后请求 UI 线程推「正在解压」状态 */
        case 2: PostMessageW(hwnd, WM_CLOSE, 0, 0); break; /* 脚本已启动，主程序退出让位 */
        case 3: /* 下载/校验失败 */
            g_upd_busy = 0;
            diag_log(L"更新安装失败：%ls", g_upd_err);
            upd_push(L"error", g_upd_err, L"install");
            break;
        case 10: g_upd_busy = 0; break; /* 自动检查失败：静默 */
        case 11: /* 手动检查失败 */
            g_upd_busy = 0;
            diag_log(L"检查更新失败：%ls", g_upd_err);
            upd_push(L"error", g_upd_err, L"check");
            break;
        case 20: g_upd_busy = 0; break; /* 自动检查：已是最新 */
        case 21: g_upd_busy = 0; diag_log(L"检查更新：已是最新 v%ls", APP_VERSION); upd_push(L"latest", APP_VERSION, L""); break;
        case 22: g_upd_busy = 0; break; /* 已跳过/今日不再提醒 */
        case 30: { /* 发现新版本 */
            int manual = (int)lp;
            g_upd_busy = 0;
            g_upd_have = 1;
            diag_log(L"发现新版本 v%ls", g_upd.ver);
            upd_copy(g_upd_notes, UPD_NOTES_MAX, g_upd.notes);
            upd_push(L"available", APP_VERSION, g_upd.ver);
            if (manual) {
                show_panel();
            } else {
                NOTIFYICONDATAW ni;
                memset(&ni, 0, sizeof(ni));
                ni.cbSize = sizeof(ni);
                ni.hWnd = g_app;
                ni.uID = 1;
                ni.uFlags = NIF_INFO;
                ni.dwInfoFlags = NIIF_INFO;
                wcscpy(ni.szInfoTitle, L"Excel \u8ba1\u7b97\u5668\u6709\u66f4\u65b0");
                if (ver_cmp(g_upd.ver, APP_VERSION) < 0)
                    swprintf(ni.szInfo, 256, L"服务器已将版本切换为 v%ls，点击托盘图标查看", g_upd.ver);
                else
                    swprintf(ni.szInfo, 256, L"\u53d1\u73b0\u65b0\u7248\u672c v%ls\uff0c\u70b9\u51fb\u6258\u76d8\u56fe\u6807\u67e5\u770b", g_upd.ver);
                ni.uVersion = NOTIFYICON_VERSION_4;
                Shell_NotifyIconW(NIM_MODIFY, &ni);
                if (g_panel_visible) upd_push_stored();
            }
            break;
        }
        }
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
            /* 任务栏条带换了（WinRust 启动接管 / 退出还原、explorer 重启）：重挂一次。
               嵌入模式没有轮询，靠这里才能从旧任务栏里搬出来。 */
            if (!g_drag_active) {
                if (!g_bar) {
                    /* 底边栏被宿主连带销毁（WinRust 接管、explorer 重启会销毁子窗口）：重建 */
                    bar_open();
                } else {
                    HWND hst = bar_host_for_monitor(g_target_mon);
                    if (hst != g_attach_host) bar_attach();
                }
            }
            if (g_copied_tick && GetTickCount() - g_copied_tick >= 1200) {
                g_copied_tick = 0;
                if (g_bar) InvalidateRect(g_bar, NULL, FALSE);
            }
            if (++g_timer_div >= 10) { /* 3 秒兜底轮询一次主题，防漏广播 */
                g_timer_div = 0;
                theme_poll();
            }
            if (g_overlay) overlay_update();
            dict_editor_poll();
            if (g_panel_visible) {
                if (!g_pinned) {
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
                } else if (g_panel) {
                    /* 钉住：保持置顶，不被别的窗口压住 */
                    SetWindowPos(g_panel, HWND_TOPMOST, 0, 0, 0, 0,
                                 SWP_NOMOVE | SWP_NOSIZE | SWP_NOACTIVATE);
                }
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
        diag_shutdown();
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
    HMONITOR mon = MonitorFromWindow(g_bar, MONITOR_DEFAULTTONEAREST);
    MONITORINFO mi;
    mi.cbSize = sizeof(mi);
    GetMonitorInfoW(mon, &mi);
    int pw = DP(g_panel_wl), ph = DP(g_panel_hl);
    int maxw = (mi.rcWork.right - mi.rcWork.left) - DP(8);
    int maxh = (mi.rcWork.bottom - mi.rcWork.top) - DP(8);
    if (pw > maxw) pw = maxw;
    if (ph > maxh) ph = maxh;
    int x = (br.left + br.right) / 2 - pw / 2;
    int y = br.top - ph - DP(8);
    if (y < mi.rcWork.top + DP(4)) y = br.bottom + DP(8);
    if (x < mi.rcWork.left + DP(4)) x = mi.rcWork.left + DP(4);
    if (x + pw > mi.rcWork.right - DP(4)) x = mi.rcWork.right - DP(4) - pw;
    SetWindowPos(g_panel, HWND_TOPMOST, x, y, pw, ph, SWP_NOACTIVATE);
}

/* ==== PANEL RESIZE (START) ==== */
/* 由起始窗口矩形 + 光标位移 + 拖动边标志（1 左 2 右 4 上 8 下）算出新窗口矩形；
   不小于 minw/minh，且不超出 work（显示器工作区）。纯计算，便于探针单测。 */
static void panel_resize_calc(const RECT *start, int dx, int dy, int flags,
                              int minw, int minh, const RECT *work, RECT *out) {
    RECT r = *start;
    if (flags & 1) { /* 左边 */
        r.left = start->left + dx;
        if (r.right - r.left < minw) r.left = r.right - minw;
        if (r.left < work->left) r.left = work->left;
    }
    if (flags & 2) { /* 右边 */
        r.right = start->right + dx;
        if (r.right - r.left < minw) r.right = r.left + minw;
        if (r.right > work->right) r.right = work->right;
    }
    if (flags & 4) { /* 上边 */
        r.top = start->top + dy;
        if (r.bottom - r.top < minh) r.top = r.bottom - minh;
        if (r.top < work->top) r.top = work->top;
    }
    if (flags & 8) { /* 下边 */
        r.bottom = start->bottom + dy;
        if (r.bottom - r.top < minh) r.bottom = r.top + minh;
        if (r.bottom > work->bottom) r.bottom = work->bottom;
    }
    *out = r;
}
/* ==== PANEL RESIZE (END) ==== */

/* 页面边缘 5px 拖拽消息：panel-resize|start|flags / move / end
   光标位置由宿主 GetCursorPos 直接读（物理像素），不依赖页面坐标换算 */
static void panel_resize_msg(const wchar_t *msg) {
    const wchar_t *a = msg + 13;
    if (wcsncmp(a, L"start", 5) == 0) {
        const wchar_t *p = wcschr(a, L'|');
        int flags = p ? _wtoi(p + 1) : 0;
        if (!g_panel || !flags) return;
        g_rz_flags = flags;
        GetCursorPos(&g_rz_cur);
        GetWindowRect(g_panel, &g_rz_rect);
        g_rz_on = 1;
        return;
    }
    if (wcsncmp(a, L"move", 4) == 0) {
        if (!g_rz_on || !g_panel) return;
        POINT pt;
        GetCursorPos(&pt);
        RECT r;
        HMONITOR mon = MonitorFromWindow(g_panel, MONITOR_DEFAULTTONEAREST);
        MONITORINFO mi;
        mi.cbSize = sizeof(mi);
        if (!GetMonitorInfoW(mon, &mi)) return;
        panel_resize_calc(&g_rz_rect, pt.x - g_rz_cur.x, pt.y - g_rz_cur.y, g_rz_flags,
                          DP(PANEL_MIN_W), DP(PANEL_MIN_H), &mi.rcWork, &r);
        SetWindowPos(g_panel, HWND_TOPMOST, r.left, r.top, r.right - r.left, r.bottom - r.top,
                     SWP_NOACTIVATE);
        return;
    }
    if (wcsncmp(a, L"end", 3) == 0) {
        if (!g_rz_on || !g_panel) return;
        g_rz_on = 0;
        RECT r;
        GetWindowRect(g_panel, &r);
        int wl = MulDiv(r.right - r.left, 96, g_dpi);
        int hl = MulDiv(r.bottom - r.top, 96, g_dpi);
        if (wl < PANEL_MIN_W) wl = PANEL_MIN_W;
        if (hl < PANEL_MIN_H) hl = PANEL_MIN_H;
        g_panel_wl = wl;
        g_panel_hl = hl;
        cfg_save_dword(L"PanelW", (DWORD)wl);
        cfg_save_dword(L"PanelH", (DWORD)hl);
    }
}

static void panel_size_load(void) {
    DWORD w = 0, h = 0;
    if (reg_read_dword(CFG_KEY, L"PanelW", &w) && w >= PANEL_MIN_W && w <= 4000) g_panel_wl = (int)w;
    if (reg_read_dword(CFG_KEY, L"PanelH", &h) && h >= PANEL_MIN_H && h <= 4000) g_panel_hl = (int)h;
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

/* v5.13：显示表格并打开「算式与单位说明」帮助弹窗（页面未就绪时暂存，就绪后补开） */
static void show_help(void) {
    if (!g_panel_visible) show_panel();
    if (!g_panel_visible) return;
    if (g_page_ready) webview_exec(L"window.__ecShowHelp&&window.__ecShowHelp()");
    else g_pend_help = 1;
}

static LRESULT CALLBACK panel_proc(HWND hwnd, UINT msg, WPARAM wp, LPARAM lp) {
    switch (msg) {
    case WM_DROPFILES: {
        /* 兜底：WebView2 没有接手拖放时，直接由面板窗口接收拖入的文件 */
        HDROP hd = (HDROP)wp;
        wchar_t f[MAX_PATH * 2];
        if (DragQueryFileW(hd, 0xFFFFFFFF, NULL, 0) >= 1 && DragQueryFileW(hd, 0, f, MAX_PATH * 2)) {
            show_panel();
            if (g_page_ready) do_open_path(f, 1);
            else { wcsncpy(g_pend_open_path, f, MAX_PATH * 2 - 1); g_pend_open_path[MAX_PATH * 2 - 1] = 0; }
        }
        DragFinish(hd);
        return 0;
    }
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
    /* v5.32：托盘提示直接取 APP_VERSION（原来写死 v5.29，升版后右下角悬停还是老版本号） */
    swprintf(g_nid.szTip, sizeof(g_nid.szTip) / sizeof(g_nid.szTip[0]), L"Excel \u8ba1\u7b97\u5668 v%ls", APP_VERSION);
    Shell_NotifyIconW(NIM_ADD, &g_nid);
}

static void bar_apply_view(void) {
    ui_fonts_update();
    if (g_bar) {
        bar_attach(); /* 宽度/高度/字号变了：按新形态重挂并重新落位 */
        bar_layout();
        RedrawWindow(g_bar, NULL, NULL,
                     RDW_INVALIDATE | RDW_ERASE | RDW_ALLCHILDREN | RDW_UPDATENOW);
    }
    if (g_panel_visible) panel_place();
}

/* 编辑单位词典：优先启动同目录的可视化编辑器 UnitConvEditor.exe；
   没有编辑器就用系统默认程序打开 unitconv.json。编辑器退出后重读词典并推给页面。 */
static void edit_unit_dict(void) {
    wchar_t editor[MAX_PATH * 2 + 32], dict[MAX_PATH * 2 + 32];
    if (!g_exe_dir[0]) return;
    swprintf(editor, MAX_PATH * 2 + 32, L"%lsUnitConvEditor.exe", g_exe_dir);
    swprintf(dict, MAX_PATH * 2 + 32, L"%ls", g_dict_path);
    if (GetFileAttributesW(editor) != INVALID_FILE_ATTRIBUTES) {
        SHELLEXECUTEINFOW sei;
        memset(&sei, 0, sizeof(sei));
        sei.cbSize = sizeof(sei);
        sei.fMask = SEE_MASK_NOCLOSEPROCESS;
        sei.lpVerb = L"open";
        sei.lpFile = editor;
        sei.lpDirectory = g_exe_dir;
        sei.nShow = SW_SHOWNORMAL;
        if (ShellExecuteExW(&sei) && sei.hProcess) {
            if (g_dict_proc) CloseHandle(g_dict_proc);
            g_dict_proc = sei.hProcess;
            return;
        }
    }
    if (GetFileAttributesW(dict) != INVALID_FILE_ATTRIBUTES) {
        if ((INT_PTR)ShellExecuteW(NULL, L"open", dict, NULL, g_exe_dir, SW_SHOWNORMAL) > 32) return;
    }
    MessageBoxW(g_panel_visible && g_panel ? g_panel : NULL,
                L"\u627e\u4e0d\u5230\u5355\u4f4d\u8bcd\u5178 unitconv.json\u3002\n\u8bf7\u786e\u8ba4\u5b83\u4e0e ExcelCalc.exe \u5728\u540c\u4e00\u6587\u4ef6\u5939\u3002",
                L"Excel \u8ba1\u7b97\u5668", MB_ICONINFORMATION | MB_OK);
}

static void dict_editor_poll(void) {
    if (!g_dict_proc) return;
    if (WaitForSingleObject(g_dict_proc, 0) != WAIT_OBJECT_0) return;
    CloseHandle(g_dict_proc);
    g_dict_proc = NULL;
    uc_load_dict();
    if (g_panel && g_page_ready) dict_send();
}

static void show_menu(void) {
    HMENU m = CreatePopupMenu();
    AppendMenuW(m, MF_STRING, IDM_TOGGLE,
                g_panel_visible ? L"\u9690\u85cf\u8868\u683c" : L"\u663e\u793a\u8868\u683c");
    AppendMenuW(m, MF_STRING | (autostart_get() ? MF_CHECKED : 0), IDM_AUTOSTART,
                L"\u5f00\u673a\u542f\u52a8");

    /* 设置：显示行数 / 字号 / 底栏位置（三组互斥勾选） */
    HMENU sm = CreatePopupMenu();
    AppendMenuW(sm, MF_STRING, IDM_ROWS_2, L"\u53cc\u884c\uff08\u4e0a\u884c\u8f93\u5165\uff0c\u4e0b\u884c\u7ed3\u679c\uff09");
    AppendMenuW(sm, MF_STRING, IDM_ROWS_1, L"\u5355\u884c\uff08\u8f93\u5165\u548c\u7ed3\u679c\u540c\u4e00\u884c\uff09");
    CheckMenuRadioItem(sm, IDM_ROWS_1, IDM_ROWS_2, bar_rows() == 2 ? IDM_ROWS_2 : IDM_ROWS_1, MF_BYCOMMAND);
    AppendMenuW(sm, MF_SEPARATOR, 0, NULL);
    AppendMenuW(sm, MF_STRING, IDM_FONT_AUTO, L"\u5b57\u53f7\uff1a\u81ea\u52a8");
    AppendMenuW(sm, MF_STRING, IDM_FONT_11, L"\u5b57\u53f7\uff1a\u5c0f 11px");
    AppendMenuW(sm, MF_STRING, IDM_FONT_13, L"\u5b57\u53f7\uff1a\u4e2d 13px");
    AppendMenuW(sm, MF_STRING, IDM_FONT_15, L"\u5b57\u53f7\uff1a\u5927 15px");
    int fid = IDM_FONT_AUTO;
    if (g_font_px == 11) fid = IDM_FONT_11;
    else if (g_font_px == 13) fid = IDM_FONT_13;
    else if (g_font_px == 15) fid = IDM_FONT_15;
    CheckMenuRadioItem(sm, IDM_FONT_AUTO, IDM_FONT_15, fid, MF_BYCOMMAND);
    AppendMenuW(sm, MF_SEPARATOR, 0, NULL);
    AppendMenuW(sm, MF_STRING, IDM_POS_AUTO, L"\u4f4d\u7f6e\uff1a\u81ea\u52a8");
    AppendMenuW(sm, MF_STRING, IDM_POS_LEFT, L"\u4f4d\u7f6e\uff1a\u5c4f\u5e55\u5de6\u4fa7");
    AppendMenuW(sm, MF_STRING, IDM_POS_RIGHT, L"\u4f4d\u7f6e\uff1a\u5c4f\u5e55\u53f3\u4fa7");
    int pid = IDM_POS_AUTO;
    if (g_side_lock && g_bar_side == 1) pid = IDM_POS_LEFT;
    else if (g_side_lock && g_bar_side == 2) pid = IDM_POS_RIGHT;
    CheckMenuRadioItem(sm, IDM_POS_AUTO, IDM_POS_RIGHT, pid, MF_BYCOMMAND);
    AppendMenuW(sm, MF_SEPARATOR, 0, NULL);
    AppendMenuW(sm, MF_STRING, IDM_PREC_10, L"\u7ed3\u679c\u6709\u6548\u4f4d\uff1a10 \u4f4d");
    AppendMenuW(sm, MF_STRING, IDM_PREC_12, L"\u7ed3\u679c\u6709\u6548\u4f4d\uff1a12 \u4f4d");
    AppendMenuW(sm, MF_STRING, IDM_PREC_15, L"\u7ed3\u679c\u6709\u6548\u4f4d\uff1a15 \u4f4d");
    {
        int prd = (g_prec == 12) ? IDM_PREC_12 : (g_prec == 15 ? IDM_PREC_15 : IDM_PREC_10);
        CheckMenuRadioItem(sm, IDM_PREC_10, IDM_PREC_15, prd, MF_BYCOMMAND);
    }
    AppendMenuW(sm, MF_STRING | (g_group ? MF_CHECKED : 0), IDM_GROUP, L"结果千分位分隔");
    AppendMenuW(sm, MF_SEPARATOR, 0, NULL);
    AppendMenuW(sm, MF_STRING, IDM_FMT_AUTO, L"结果格式：自动");
    AppendMenuW(sm, MF_STRING, IDM_FMT_FRAC, L"结果格式：分数");
    AppendMenuW(sm, MF_STRING, IDM_FMT_SCI, L"结果格式：科学计数");
    {
        int fd = g_fmt == 1 ? IDM_FMT_FRAC : (g_fmt == 2 ? IDM_FMT_SCI : IDM_FMT_AUTO);
        CheckMenuRadioItem(sm, IDM_FMT_AUTO, IDM_FMT_SCI, fd, MF_BYCOMMAND);
    }
    AppendMenuW(m, MF_POPUP, (UINT_PTR)sm, L"设置");

    /* v5.9：计算历史（新的在上，点一条填回输入框） */
    {
        HMENU hm = CreatePopupMenu();
        if (g_hist_n == 0) {
            AppendMenuW(hm, MF_STRING | MF_GRAYED, 0, L"\uff08\u6682\u65e0\uff09");
        } else {
            for (int i = 0; i < g_hist_n && i < HIST_MENU_MAX; i++) {
                wchar_t lab[280];
                wchar_t ex[48];
                wcsncpy(ex, g_hist[i], 40);
                ex[40] = 0;
                if (wcslen(g_hist[i]) > 40) wcscat(ex, L"\u2026");
                double hv;
                wchar_t herr[64];
                wchar_t dp2[96], dd2[128], de2[64];
                if (date_eval(g_hist[i], date_today_days(), dp2, 96, dd2, 128, de2, 64) == 1) {
                    swprintf(lab, 280, L"%ls %ls", ex, dd2);
                } else if (eval_expression(g_hist[i], &hv, herr, 64)) {
                    wchar_t res[64];
                    fmt_num_str(hv, res, 64, 0);
                    swprintf(lab, 280, L"%ls = %ls", ex, res);
                } else {
                    wchar_t cp[96], cd[128], ce[64];
                    if (bar_conv(g_hist[i], cp, 96, cd, 128, ce, 64) == 1)
                        swprintf(lab, 280, L"%ls %ls", ex, cd);
                    else { wcsncpy(lab, ex, 279); lab[279] = 0; }
                }
                AppendMenuW(hm, MF_STRING, IDM_HIST + i, lab);
            }
            if (g_hist_n > HIST_MENU_MAX)
                AppendMenuW(hm, MF_STRING | MF_GRAYED, 0, L"（更多历史请在工具面板「历史」里搜索）");
        }
        if (g_hist_n > 0) {
            AppendMenuW(hm, MF_SEPARATOR, 0, NULL);
            AppendMenuW(hm, MF_STRING, IDM_HIST_CLEAR, L"\u6e05\u7a7a\u5386\u53f2\u8bb0\u5f55");
        }
        AppendMenuW(m, MF_POPUP, (UINT_PTR)hm, L"历史记录");
    }

    /* v5.30：累计器 Σ（把当前结果一笔笔加起来；点 Σ 按钮或 Ctrl+Enter 累加） */
    {
        HMENU um = CreatePopupMenu();
        wchar_t ulab[128];
        if (g_sum_on) {
            wchar_t sv[64];
            fmt_num_str(g_sum, sv, 64, 0);
            swprintf(ulab, 128, L"累计器 \u03a3 = %ls", sv);
        } else {
            wcscpy(ulab, L"累计器 \u03a3");
        }
        AppendMenuW(um, MF_STRING | (g_last_result[0] ? 0 : MF_GRAYED), IDM_SUM_ADD, L"累加当前结果 (Ctrl+Enter)");
        AppendMenuW(um, MF_STRING | (g_sum_on ? 0 : MF_GRAYED), IDM_SUM_COPY, L"复制累计值");
        AppendMenuW(um, MF_STRING | (g_sum_on ? 0 : MF_GRAYED), IDM_SUM_CLEAR, L"清空累计");
        AppendMenuW(m, MF_POPUP, (UINT_PTR)um, ulab);
    }

    /* 最近打开的子菜单：显示文件名（完整路径见提示不显示），点击直接打开 */
    HMENU rm = CreatePopupMenu();
    if (g_recent_n == 0) {
        AppendMenuW(rm, MF_STRING | MF_GRAYED, 0, L"\uff08\u6682\u65e0\uff09");
    } else {
        for (int i = 0; i < g_recent_n; i++) {
            const wchar_t *base = g_recent[i];
            for (const wchar_t *p = g_recent[i]; *p; p++) if (*p == L'\\' || *p == L'/') base = p + 1;
            wchar_t label[MAX_PATH * 2 + 16];
            swprintf(label, MAX_PATH * 2 + 16, L"%ls", base);
            AppendMenuW(rm, MF_STRING, IDM_RECENT + i, label);
        }
    }
    AppendMenuW(m, MF_POPUP, (UINT_PTR)rm, L"\u6700\u8fd1\u6253\u5f00");

    AppendMenuW(m, MF_SEPARATOR, 0, NULL);
    AppendMenuW(m, MF_STRING, IDM_EDIT_DICT, L"\u7f16\u8f91\u5355\u4f4d\u8bcd\u5178\u2026");
    AppendMenuW(m, MF_STRING, IDM_HELP, L"\u4f7f\u7528\u5e2e\u52a9\uff08\u7b97\u5f0f\u4e0e\u5355\u4f4d\uff09");
    AppendMenuW(m, MF_STRING, IDM_OPEN_LOGS, L"\u6253\u5f00\u65e5\u5fd7\u76ee\u5f55");
    AppendMenuW(m, MF_STRING, IDM_SEND_DIAG, L"\u53d1\u9001\u8bca\u65ad\u4fe1\u606f\u2026");
    AppendMenuW(m, MF_STRING, IDM_CHECK_UPD, L"\u68c0\u67e5\u66f4\u65b0");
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
    case IDM_EDIT_DICT: edit_unit_dict(); break;
    case IDM_OPEN_LOGS: diag_open_logs(); break;
    case IDM_SEND_DIAG: diag_send_manual(); break;
    case IDM_HELP: show_help(); break;
    case IDM_AUTOSTART: autostart_set(!autostart_get()); break;
    case IDM_ROWS_1:
    case IDM_ROWS_2: {
        int r = (cmd == IDM_ROWS_1) ? 1 : 2;
        if (r != g_rows) {
            g_rows = r;
            cfg_save_rows(r);
            bar_apply_view();
        }
        break;
    }
    case IDM_FONT_AUTO: case IDM_FONT_11: case IDM_FONT_13: case IDM_FONT_15: {
        int px = (cmd == IDM_FONT_11) ? 11 : (cmd == IDM_FONT_13 ? 13 : (cmd == IDM_FONT_15 ? 15 : 0));
        if (px != g_font_px) {
            g_font_px = px;
            cfg_save_font_px(px);
            bar_apply_view();
        }
        break;
    }
    case IDM_POS_AUTO:
        g_bar_side = 0;
        g_side_lock = 0;
        cfg_save_side(0);
        cfg_save_side_lock(0);
        bar_apply_view();
        break;
    case IDM_POS_LEFT:
    case IDM_POS_RIGHT: {
        int side = (cmd == IDM_POS_LEFT) ? 1 : 2;
        g_bar_side = side;
        g_side_lock = 1;
        cfg_save_side(side);
        cfg_save_side_lock(1);
        bar_apply_view();
        break;
    }
    case IDM_PREC_10: case IDM_PREC_12: case IDM_PREC_15: {
        int pv = (cmd == IDM_PREC_10) ? 10 : (cmd == IDM_PREC_12 ? 12 : 15);
        if (pv != g_prec) {
            g_prec = pv;
            cfg_save_dword(L"Prec", (DWORD)pv);
            bar_preview();
        }
        break;
    }
    case IDM_GROUP:
        g_group = !g_group;
        cfg_save_dword(L"Grouping", (DWORD)g_group);
        bar_preview();
        break;
    case IDM_FMT_AUTO: case IDM_FMT_FRAC: case IDM_FMT_SCI: {
        int fv = (cmd == IDM_FMT_FRAC) ? 1 : (cmd == IDM_FMT_SCI ? 2 : 0);
        if (fv != g_fmt) {
            g_fmt = fv;
            cfg_save_dword(L"Fmt", (DWORD)fv);
            bar_preview();
        }
        break;
    }
    case IDM_SUM_ADD: sum_add_current(); break;
    case IDM_SUM_COPY: sum_copy(); break;
    case IDM_SUM_CLEAR: sum_clear(); break;
    case IDM_CHECK_UPD: upd_manual_check(); break;
    case IDM_EXIT: PostMessageW(owner, WM_CLOSE, 0, 0); break;
    default:
        if (cmd == IDM_HIST_CLEAR) {
            g_hist_n = 0;
            g_hist_idx = -1;
            hist_save();
            break;
        }
        if (cmd >= IDM_HIST && cmd < IDM_HIST + HIST_MAX && cmd - IDM_HIST < g_hist_n) {
            hist_pick(cmd - IDM_HIST);
            break;
        }
        if (cmd >= IDM_RECENT && cmd < IDM_RECENT + RECENT_MAX && cmd - IDM_RECENT < g_recent_n) {
            wchar_t p[MAX_PATH * 2];
            wcsncpy(p, g_recent[cmd - IDM_RECENT], MAX_PATH * 2 - 1);
            p[MAX_PATH * 2 - 1] = 0;
            show_panel();
            if (g_page_ready) do_open_path(p, 1);
            else { wcsncpy(g_pend_open_path, p, MAX_PATH * 2 - 1); g_pend_open_path[MAX_PATH * 2 - 1] = 0; }
        }
        break;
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


/* ==== v6.0 CLI / 脚本接口 ====
   ExcelCalc.exe -e "3.5m+250mm"          → 3.75 m
   ExcelCalc.exe -e "10kN*2m" --json      → {"ok":true,...,"value":20000,"unit":"J",...}
   ExcelCalc.exe --stdin [--json]         → 逐行读算式逐行输出
   不带 -e/--stdin 时照旧启动常驻界面。 */
static void cli_json_str(wchar_t *o, int cap, const wchar_t *s) {
    int k = 0;
    if (cap < 3) { if (cap > 0) o[0] = 0; return; }
    o[k++] = L'"';
    for (; *s && k < cap - 6; s++) {
        if (*s == L'"' || *s == L'\\') { o[k++] = L'\\'; o[k++] = *s; }
        else if (*s == L'\n') { o[k++] = L'\\'; o[k++] = L'n'; }
        else if (*s == L'\r') { o[k++] = L'\\'; o[k++] = L'r'; }
        else if (*s == L'\t') { o[k++] = L'\\'; o[k++] = L't'; }
        else if ((int)*s < 0x20) { k += swprintf(o + k, (size_t)(cap - k), L"\\u%04x", (int)*s); if (k < 0) { k = 0; break; } }
        else o[k++] = *s;
    }
    o[k++] = L'"';
    o[k] = 0;
}
/* 一条算式 → 一行输出文字。返回 0=算成功 1=出错 */
static int cli_one(const wchar_t *expr, int json, wchar_t *ol, int oc) {
    Q q;
    wchar_t err[64], plain[96], grp[128], un[48];
    int epos = -1, elen = 0;
    /* v6.0：脚本里也能存变量 / 定义函数；同一次 --stdin 进程内后续行可用 */
    {
        wchar_t nm[32];
        const wchar_t *rhs = NULL;
        if (assign_split(expr, nm, 32, &rhs)) {
            Q vq;
            wchar_t e2[64], pl[96], gr2[128], u2[48];
            if (eval_q(rhs, &vq, e2, 64, NULL, NULL)) {
                var_set(nm, vq, rhs);
                q_display(&vq, pl, 96, gr2, 128, u2, 48);
                if (json) {
                    wchar_t ej[700];
                    cli_json_str(ej, 700, expr);
                    if (u2[0])
                        swprintf(ol, (size_t)oc, L"{\"ok\":true,\"expr\":%ls,\"var\":\"%ls\",\"value\":%ls,\"unit\":\"%ls\",\"display\":\"%ls %ls\"}", ej, nm, pl, u2, pl, u2);
                    else
                        swprintf(ol, (size_t)oc, L"{\"ok\":true,\"expr\":%ls,\"var\":\"%ls\",\"value\":%ls,\"unit\":\"\",\"display\":\"%ls\"}", ej, nm, pl, pl);
                } else
                    swprintf(ol, (size_t)oc, L"%ls = %ls%ls%ls", nm, pl, u2[0] ? L" " : L"", u2);
                return 0;
            }
            swprintf(ol, (size_t)oc, L"错误：%ls", e2[0] ? e2 : L"算式有误");
            return 1;
        }
        if ((expr[0] == L'd' || expr[0] == L'D') && (expr[1] == L'e' || expr[1] == L'E') &&
            (expr[2] == L'f' || expr[2] == L'F')) {
            UserFn f;
            if (def_parse(expr, &f) && def_add(&f)) {
                if (json) {
                    wchar_t ej[700];
                    cli_json_str(ej, 700, expr);
                    swprintf(ol, (size_t)oc, L"{\"ok\":true,\"expr\":%ls,\"def\":\"%ls\"}", ej, f.name);
                } else
                    swprintf(ol, (size_t)oc, L"已定义 %ls()", f.name);
                return 0;
            }
            swprintf(ol, (size_t)oc, L"错误：自定义函数写法：def hole(a,b)=sqrt(a^2+b^2)");
            return 1;
        }
    }
    int ok = eval_q(expr, &q, err, 64, &epos, &elen);
    if (!ok) {
        /* 日期算式（今天+30天 / 2026-12-28 + 2月） */
        wchar_t dplain[96], ddisp[128], derr[64];
        if (date_eval(expr, date_today_days(), dplain, 96, ddisp, 128, derr, 64) == 1) {
            wchar_t ej[700];
            const wchar_t *dd = ddisp;
            if (dd[0] == L'=' && dd[1] == L' ') dd += 2;   /* 去掉结果栏用的 "= " 前缀 */
            if (json) {
                cli_json_str(ej, 700, expr);
                swprintf(ol, (size_t)oc, L"{\"ok\":true,\"expr\":%ls,\"value\":%ls,\"unit\":\"\",\"display\":\"%ls\"}", ej, dplain, dd);
            } else swprintf(ol, (size_t)oc, L"%ls", dd);
            return 0;
        }
        /* 换算写法（10 m to mm / 20 °C to °F）走换算表 */
        const wchar_t *sp1 = NULL, *sp2 = NULL;
        if (uc_find_sep(expr, &sp1, &sp2)) {
            wchar_t cun[40], cerr[64];
            double cv = 0;
            if (uc_try(expr, &cv, cun, 40, cerr, 64) == 1) {
                q = q_mk(cv, 0, 0, 0, -1);
                ok = 1;
                wcsncpy(un, cun, 47);
                un[47] = 0;
                fmt_num_str(cv, plain, 96, 0);
                fmt_disp_num(cv, grp, 128, 0);
            } else if (cerr[0]) {
                wcsncpy(err, cerr, 63);
                err[63] = 0;
            }
        }
    }
    if (ok) {
        if (un[0] == 0) {
            q_display(&q, plain, 96, grp, 128, un, 48);
        }
        if (json) {
            wchar_t ej[700];
            cli_json_str(ej, 700, expr);
            if (un[0])
                swprintf(ol, (size_t)oc, L"{\"ok\":true,\"expr\":%ls,\"value\":%ls,\"unit\":\"%ls\",\"display\":\"%ls %ls\"}", ej, plain, un, plain, un);
            else
                swprintf(ol, (size_t)oc, L"{\"ok\":true,\"expr\":%ls,\"value\":%ls,\"unit\":\"\",\"display\":\"%ls\"}", ej, plain, plain);
        } else if (un[0]) swprintf(ol, (size_t)oc, L"%ls %ls", plain, un);
        else wcsncpy(ol, plain, (size_t)oc - 1);
        return 0;
    }
    if (json) {
        wchar_t ej[700], ee[200];
        cli_json_str(ej, 700, expr);
        cli_json_str(ee, 200, err[0] ? err : L"算式有误");
        swprintf(ol, (size_t)oc, L"{\"ok\":false,\"expr\":%ls,\"error\":%ls}", ej, ee);
    } else {
        swprintf(ol, (size_t)oc, L"错误：%ls", err[0] ? err : L"算式有误");
    }
    return 1;
}
static void cli_put(const wchar_t *w, int to_err) {
    HANDLE h = GetStdHandle(to_err ? STD_ERROR_HANDLE : STD_OUTPUT_HANDLE);
    if (!h || h == INVALID_HANDLE_VALUE) return;
    char buf[4096];
    int n = WideCharToMultiByte(CP_UTF8, 0, w, -1, buf, 4096, NULL, NULL);
    if (n > 1) { DWORD wr = 0; WriteFile(h, buf, (DWORD)(n - 1), &wr, NULL); }
}
static void cli_line(const wchar_t *w, int to_err) {
    wchar_t t[4096];
    wcsncpy(t, w, 4090);
    t[4090] = 0;
    wcscat(t, L"\r\n");
    cli_put(t, to_err);
}
/* 返回 >=0 表示已按 CLI 处理完（返回值作进程退出码）；-1 = 不是 CLI 用法，走界面 */
static int cli_main(int argc, wchar_t **argv) {
    int json = 0, stdin_mode = 0;
    const wchar_t *exprs[32];
    int ne = 0;
    for (int i = 1; i < argc; i++) {
        if (!wcscmp(argv[i], L"--json")) json = 1;
        else if (!wcscmp(argv[i], L"--stdin")) stdin_mode = 1;
        else if (!wcscmp(argv[i], L"-e") || !wcscmp(argv[i], L"--eval") || !wcscmp(argv[i], L"--calc")) {
            if (i + 1 < argc && ne < 32) exprs[ne++] = argv[++i];
        } else if (!wcscmp(argv[i], L"-h") || !wcscmp(argv[i], L"--help")) {
            cli_line(L"用法：ExcelCalc.exe -e \"3.5m + 250mm\" [--json]", 0);
            cli_line(L"      ExcelCalc.exe --stdin [--json]   逐行读算式（UTF-8）", 0);
            cli_line(L"      ExcelCalc.exe -e \"10kN*2m\" -e \"50mm^2*235MPa\"", 0);
            return 0;
        } else if (!wcscmp(argv[i], L"-v") || !wcscmp(argv[i], L"--version")) {
            cli_line(L"ExcelCalc " APP_VERSION, 0);
            return 0;
        }
    }
    if (!ne && !stdin_mode) return -1;
    init_paths();   /* 单位词典 / 设置 的路径 */
    init_paths();   /* 单位词典 / 设置 的路径 */
    /* GUI 子系统没有自带 stdout：从控制台/管道启动时父进程的控制台接上来 */
    HANDLE ho = GetStdHandle(STD_OUTPUT_HANDLE);
    if (!ho || ho == INVALID_HANDLE_VALUE) AttachConsole(ATTACH_PARENT_PROCESS);
    int rc = 0;
    wchar_t line[2048];
    for (int i = 0; i < ne; i++) {
        if (cli_one(exprs[i], json, line, 2048) != 0) rc = 1;
        cli_line(line, rc == 1);
    }
    if (stdin_mode) {
        HANDLE hi = GetStdHandle(STD_INPUT_HANDLE);
        if (!hi || hi == INVALID_HANDLE_VALUE) {
            cli_line(L"错误：--stdin 没有可读的输入", 1);
            return 2;
        }
        static char raw[65536];
        DWORD tot = 0, got = 0;
        while (tot < sizeof(raw) - 1) {
            if (!ReadFile(hi, raw + tot, (DWORD)(sizeof(raw) - 1 - tot), &got, NULL) || got == 0) break;
            tot += got;
        }
        raw[tot] = 0;
        wchar_t *wide = (wchar_t *)malloc((tot + 1) * sizeof(wchar_t));
        if (!wide) return 2;
        int wn = MultiByteToWideChar(CP_UTF8, 0, raw, (int)tot, wide, (int)tot);
        if (wn <= 0) wn = MultiByteToWideChar(CP_ACP, 0, raw, (int)tot, wide, (int)tot);
        if (wn < 0) wn = 0;
        wide[wn] = 0;
        wchar_t *p = wide;
        while (*p) {
            wchar_t *e = p;
            while (*e && *e != L'\n' && *e != L'\r') e++;
            wchar_t keep = *e;
            *e = 0;
            while (*p == L' ' || *p == L'\t') p++;
            int n = (int)wcslen(p);
            while (n > 0 && (p[n - 1] == L' ' || p[n - 1] == L'\t')) p[--n] = 0;
            if (n > 0 && !(p[0] == L'#')) {
                if (cli_one(p, json, line, 2048) != 0) rc = 1;
                cli_line(line, 0);
            }
            if (!keep) break;
            p = e + 1;
            while (*p == L'\r' || *p == L'\n') p++;
        }
        free(wide);
    }
    return rc;
}

int WINAPI WinMain(HINSTANCE hInst, HINSTANCE hPrev, LPSTR lpCmdLine, int nCmdShow) {
    (void)hPrev; (void)lpCmdLine; (void)nCmdShow;
    g_hinst = hInst;
    const wchar_t *cmdline = GetCommandLineW();
    /* v6.0：命令行 / 脚本接口（-e 算式 / --stdin 逐行 / --json）优先于界面 */
    {
        int argc = 0;
        wchar_t **argv = CommandLineToArgvW(cmdline, &argc);
        if (argv) {
            int cr = cli_main(argc, argv);
            LocalFree(argv);
            if (cr >= 0) return cr;
        }
    }
    int crash_test_now = wcsstr(cmdline, L"--crash-test-now") != NULL;
    int crash_test = crash_test_now || wcsstr(cmdline, L"--crash-test") != NULL;
    g_wr_diag_on = wcsstr(cmdline, L"--diag-winrust") != NULL;   /* v5.29：WinRust 落位/配色诊断日志 */

    HANDLE mtx = CreateMutexW(NULL, TRUE, L"ExcelCalcSingleInstance");
    if (mtx && GetLastError() == ERROR_ALREADY_EXISTS && crash_test) {
        /* 崩溃测试：先让正在运行的实例正常退出，免得它的退出清理把测试用的 running.flag 删掉 */
        HWND old = FindWindowW(L"ExcelCalcApp", NULL);
        if (old) { PostMessageW(old, WM_CLOSE, 0, 0); Sleep(1500); }
    } else if (mtx && GetLastError() == ERROR_ALREADY_EXISTS) {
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
    diag_init();
    if (crash_test) { diag_self_crash_test(crash_test_now); return 0; }
    cfg_load_monitor();
    cfg_load_pin();
    cfg_load_side();
    cfg_load_view();

    if (FAILED(CoInitializeEx(NULL, COINIT_APARTMENTTHREADED))) return 1;

    theme_load();
    brushes_update();
    refresh_target_monitor();
    g_taskbar_created = RegisterWindowMessageW(L"TaskbarCreated");
    g_msg_wr_style = RegisterWindowMessageW(L"WinRustStyleChanged");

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

    wc.lpfnWndProc = ac_proc;
    wc.style = 0;
    wc.hbrBackground = NULL;
    wc.hCursor = LoadCursor(NULL, IDC_ARROW);
    wc.lpszClassName = L"ExcelCalcCand";
    RegisterClassExW(&wc);

    /* 常驻消息窗：不显示、不进任务栏；负责托盘、定时器与任务栏重建 */
    g_app = CreateWindowExW(WS_EX_TOOLWINDOW, L"ExcelCalcApp", L"Excel \u8ba1\u7b97\u5668",
                            WS_POPUP, 0, 0, 0, 0, NULL, NULL, hInst, NULL);
    if (!g_app) return 1;

    g_panel = CreateWindowExW(WS_EX_TOOLWINDOW | WS_EX_TOPMOST, L"ExcelCalcPanel", L"Excel \u8ba1\u7b97\u5668",
                              WS_POPUP, 0, 0, 10, 10, NULL, NULL, hInst, NULL);

    DragAcceptFiles(g_panel, TRUE);
    recent_load();
    panel_size_load();
    bar_open();
    tray_add();
    diag_check_crash_prompt();
    upd_auto_check();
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
