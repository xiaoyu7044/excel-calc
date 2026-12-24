/*
 * UnitConvEditor — 单位词典编辑器（WebView2 单页宿主）
 * 编辑 ExcelCalc 同目录的 unitconv.json：打开 / 另存为 / 保存（自动备份 .bak）
 * 编译见 build_editor.sh；分发：UnitConvEditor.exe + unitconv-editor.html + WebView2Loader.dll
 */
#define WIN32_LEAN_AND_MEAN
#define UNICODE
#define _UNICODE
#include <windows.h>
#include <commdlg.h>
#include <wchar.h>
#include <stdio.h>
#include <stdlib.h>
#include <string.h>
#include "WebView2.h"

#define MAX_FILE_BYTES (2 * 1024 * 1024)

static HINSTANCE g_hinst;
static HWND g_hwnd, g_webview_hwnd;
static HMODULE g_loader;
static ICoreWebView2Environment *g_env;
static ICoreWebView2Controller *g_controller;
static ICoreWebView2 *g_webview;
static wchar_t g_exe_dir[MAX_PATH * 2];
static wchar_t g_page[MAX_PATH * 2];
static wchar_t g_page_url[MAX_PATH * 6];
static wchar_t g_cur_path[MAX_PATH * 2];
static int g_dpi = 96;

typedef HRESULT (STDAPICALLTYPE *CreateEnvFn)(PCWSTR, PCWSTR, void *, ICoreWebView2CreateCoreWebView2EnvironmentCompletedHandler *);
static CreateEnvFn g_create_env;

/* ---------------- WebView2 COM 回调 ---------------- */
struct EnvHandler { const void **vtbl; long refs; HANDLE done; ICoreWebView2Environment *env; };
struct CtrlHandler { const void **vtbl; long refs; HANDLE done; ICoreWebView2Controller *ctrl; };

static HRESULT STDMETHODCALLTYPE env_qry(struct EnvHandler *s, REFIID iid, void **out);
static ULONG STDMETHODCALLTYPE env_add(struct EnvHandler *s) { return (ULONG)++s->refs; }
static ULONG STDMETHODCALLTYPE env_rel(struct EnvHandler *s) {
    ULONG r = (ULONG)--s->refs;
    if (r == 0) free(s);   /* 运行时用完回调对象 Release 到 0 时释放内存；自己的引用在 init_webview 里丢掉 */
    return r;
}
static HRESULT STDMETHODCALLTYPE env_invoke(struct EnvHandler *s, HRESULT hr, ICoreWebView2Environment *env) {
    if (SUCCEEDED(hr) && env) { s->env = env; env->lpVtbl->AddRef(env); }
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
    if (SUCCEEDED(hr) && ctrl) { s->ctrl = ctrl; ctrl->lpVtbl->AddRef(ctrl); }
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

struct ExecHandler { const void **vtbl; long refs; };
static HRESULT STDMETHODCALLTYPE ex_qry(struct ExecHandler *s, REFIID iid, void **out);
static ULONG STDMETHODCALLTYPE ex_add(struct ExecHandler *s) { return (ULONG)++s->refs; }
static ULONG STDMETHODCALLTYPE ex_rel(struct ExecHandler *s) { return (ULONG)--s->refs; }
static HRESULT STDMETHODCALLTYPE ex_inv(struct ExecHandler *s, HRESULT hr, LPCWSTR json) {
    (void)s; (void)hr; (void)json; return S_OK;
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

static BOOL pump_until(HANDLE ev, DWORD timeout_ms) {
    DWORD t0 = GetTickCount();
    for (;;) {
        DWORD r = MsgWaitForMultipleObjects(1, &ev, FALSE, 50, QS_ALLINPUT);
        if (r == WAIT_OBJECT_0) return TRUE;
        if (GetTickCount() - t0 > timeout_ms) return FALSE;
        MSG msg;
        while (PeekMessageW(&msg, NULL, 0, 0, PM_REMOVE)) {
            if (msg.message == WM_QUIT) { PostQuitMessage((int)msg.wParam); return FALSE; }
            TranslateMessage(&msg);
            DispatchMessageW(&msg);
        }
    }
}

static void webview_exec(const wchar_t *js) {
    if (!g_webview || !js) return;
    g_webview->lpVtbl->ExecuteScript(g_webview, js, (ICoreWebView2ExecuteScriptCompletedHandler *)&g_exech);
}

/* ---------------- base64 / JS 转义 ---------------- */
static wchar_t *bytes_to_b64(const unsigned char *buf, size_t n) {
    static const wchar_t T[] = L"ABCDEFGHIJKLMNOPQRSTUVWXYZabcdefghijklmnopqrstuvwxyz0123456789+/";
    size_t blen = ((n + 2) / 3) * 4;
    wchar_t *b64 = (wchar_t *)malloc((blen + 1) * sizeof(wchar_t));
    if (!b64) return NULL;
    size_t o = 0;
    for (size_t i = 0; i < n; i += 3) {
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
        if (bits >= 8) { bits -= 8; out[o++] = (unsigned char)((acc >> bits) & 0xFF); }
    }
    *outlen = o;
    return out;
}

/* 把任意宽字符串转成 JS 单引号字面量内容（\uXXXX 转义非 ASCII 与特殊字符） */
static wchar_t *js_esc(const wchar_t *s) {
    size_t n = wcslen(s);
    wchar_t *out = (wchar_t *)malloc((n * 6 + 4) * sizeof(wchar_t));
    if (!out) return NULL;
    wchar_t *p = out;
    for (; *s; s++) {
        wchar_t c = *s;
        if (c == L'\'' || c == L'\\' || c == L'"') { *p++ = L'\\'; *p++ = c; }
        else if (c == L'\n') { *p++ = L'\\'; *p++ = L'n'; }
        else if (c == L'\r') { *p++ = L'\\'; *p++ = L'r'; }
        else if (c >= 0x20 && c < 0x7F) { *p++ = c; }
        else if (c == L'\t') { *p++ = L'\\'; *p++ = L't'; }
        else { swprintf(p, 8, L"\\u%04x", (unsigned int)(c & 0xFFFF)); p += 6; }
    }
    *p = 0;
    return out;
}

/* ---------------- 文件读写 ---------------- */
static int read_file_all(const wchar_t *path, unsigned char **outbuf, size_t *outlen) {
    HANDLE f = CreateFileW(path, GENERIC_READ, FILE_SHARE_READ | FILE_SHARE_WRITE, NULL, OPEN_EXISTING, FILE_ATTRIBUTE_NORMAL, NULL);
    if (f == INVALID_HANDLE_VALUE) return -1;
    LARGE_INTEGER sz;
    if (!GetFileSizeEx(f, &sz) || sz.QuadPart < 0 || sz.QuadPart > MAX_FILE_BYTES) { CloseHandle(f); return -2; }
    size_t n = (size_t)sz.QuadPart;
    unsigned char *buf = (unsigned char *)malloc(n + 1);
    if (!buf) { CloseHandle(f); return -3; }
    DWORD got = 0;
    int ok = ReadFile(f, buf, (DWORD)n, &got, NULL) && got == (DWORD)n;
    CloseHandle(f);
    if (!ok) { free(buf); return -4; }
    buf[n] = 0;
    *outbuf = buf; *outlen = n;
    return 0;
}

static void send_file_result(int ok, const wchar_t *path, const wchar_t *err, const unsigned char *buf, size_t n) {
    wchar_t *jp = js_esc(path ? path : L"");
    wchar_t *je = js_esc(err ? err : L"");
    wchar_t *jb = (ok && buf) ? bytes_to_b64(buf, n) : NULL;
    size_t len = (jp ? wcslen(jp) : 0) + (je ? wcslen(je) : 0) + (jb ? wcslen(jb) : 0) + 96;
    wchar_t *js = (wchar_t *)malloc((len + 1) * sizeof(wchar_t));
    if (js) {
        swprintf(js, len, L"window.__edFile && window.__edFile(%d,'%ls','%ls','%ls')",
                 ok ? 1 : 0, jp ? jp : L"", jb ? jb : L"", je ? je : L"");
        webview_exec(js);
        free(js);
    }
    free(jp); free(je); free(jb);
}

static void load_path_and_send(const wchar_t *path) {
    unsigned char *buf = NULL; size_t n = 0;
    int r = read_file_all(path, &buf, &n);
    if (r == 0) {
        wcsncpy(g_cur_path, path, MAX_PATH * 2 - 1); g_cur_path[MAX_PATH * 2 - 1] = 0;
        send_file_result(1, path, L"", buf, n);
        free(buf);
    } else if (r == -1) {
        send_file_result(0, path, L"文件不存在", NULL, 0);
    } else {
        send_file_result(0, path, r == -2 ? L"文件超过 2MB 上限" : L"读取失败", NULL, 0);
    }
}

static int write_file_all(const wchar_t *path, const unsigned char *buf, size_t n, wchar_t *err, size_t errcap) {
    /* 保存前备份同目录旧文件为 .bak */
    wchar_t bak[MAX_PATH * 2 + 8];
    if (wcslen(path) > MAX_PATH * 2 - 8) { wcsncpy(err, L"路径过长", errcap); return 0; }
    swprintf(bak, MAX_PATH * 2 + 8, L"%ls.bak", path);
    if (GetFileAttributesW(path) != INVALID_FILE_ATTRIBUTES) CopyFileW(path, bak, FALSE);

    /* 原子写：先写 .tmp 再替换 */
    wchar_t tmp[MAX_PATH * 2 + 8];
    swprintf(tmp, MAX_PATH * 2 + 8, L"%ls.tmp", path);
    HANDLE f = CreateFileW(tmp, GENERIC_WRITE, 0, NULL, CREATE_ALWAYS, FILE_ATTRIBUTE_NORMAL, NULL);
    if (f == INVALID_HANDLE_VALUE) { wcsncpy(err, L"无法写入文件（可能没有权限）", errcap); return 0; }
    DWORD w = 0;
    int ok = WriteFile(f, buf, (DWORD)n, &w, NULL) && w == (DWORD)n;
    FlushFileBuffers(f);
    CloseHandle(f);
    if (!ok) { DeleteFileW(tmp); wcsncpy(err, L"写入失败（磁盘满或被占用）", errcap); return 0; }
    if (!MoveFileExW(tmp, path, MOVEFILE_REPLACE_EXISTING | MOVEFILE_WRITE_THROUGH)) {
        DeleteFileW(tmp);
        wcsncpy(err, L"替换目标文件失败（可能被占用）", errcap);
        return 0;
    }
    return 1;
}

static void send_saved_result(int ok, const wchar_t *path, const wchar_t *err) {
    wchar_t *jp = js_esc(path ? path : L"");
    wchar_t *je = js_esc(err ? err : L"");
    size_t len = (jp ? wcslen(jp) : 0) + (je ? wcslen(je) : 0) + 64;
    wchar_t *js = (wchar_t *)malloc((len + 1) * sizeof(wchar_t));
    if (js) {
        swprintf(js, len, L"window.__edSaved && window.__edSaved(%d,'%ls','%ls')",
                 ok ? 1 : 0, jp ? jp : L"", je ? je : L"");
        webview_exec(js);
        free(js);
    }
    free(jp); free(je);
}

static void do_open_dialog(void) {
    wchar_t file[MAX_PATH * 2];
    file[0] = 0;
    OPENFILENAMEW ofn;
    memset(&ofn, 0, sizeof(ofn));
    ofn.lStructSize = sizeof(ofn);
    ofn.hwndOwner = g_hwnd;
    ofn.lpstrFilter = L"单位词典 (*.json)\0*.json\0所有文件 (*.*)\0*.*\0";
    ofn.lpstrFile = file;
    ofn.nMaxFile = MAX_PATH * 2;
    ofn.lpstrTitle = L"打开单位词典";
    ofn.lpstrDefExt = L"json";
    ofn.Flags = OFN_FILEMUSTEXIST | OFN_HIDEREADONLY | OFN_EXPLORER;
    if (!GetOpenFileNameW(&ofn)) return;
    load_path_and_send(file);
}

static void do_save_as(const unsigned char *buf, size_t n) {
    wchar_t file[MAX_PATH * 2];
    wcsncpy(file, L"unitconv.json", MAX_PATH * 2 - 1); file[MAX_PATH * 2 - 1] = 0;
    OPENFILENAMEW ofn;
    memset(&ofn, 0, sizeof(ofn));
    ofn.lStructSize = sizeof(ofn);
    ofn.hwndOwner = g_hwnd;
    ofn.lpstrFilter = L"单位词典 (*.json)\0*.json\0所有文件 (*.*)\0*.*\0";
    ofn.lpstrFile = file;
    ofn.nMaxFile = MAX_PATH * 2;
    ofn.lpstrTitle = L"词典另存为";
    ofn.lpstrDefExt = L"json";
    ofn.Flags = OFN_OVERWRITEPROMPT | OFN_HIDEREADONLY | OFN_EXPLORER;
    if (!GetSaveFileNameW(&ofn)) return;
    wchar_t err[256] = L"";
    int ok = write_file_all(file, buf, n, err, 256);
    if (ok) { wcsncpy(g_cur_path, file, MAX_PATH * 2 - 1); g_cur_path[MAX_PATH * 2 - 1] = 0; }
    send_saved_result(ok, file, err);
}

static void handle_web_message(const wchar_t *msg) {
    if (!msg) return;
    if (!wcscmp(msg, L"ed-init")) {
        wchar_t path[MAX_PATH * 2];
        swprintf(path, MAX_PATH * 2, L"%lsunitconv.json", g_exe_dir);
        load_path_and_send(path);
        return;
    }
    if (!wcscmp(msg, L"ed-open")) {
        do_open_dialog();
        return;
    }
    if (!wcsncmp(msg, L"ed-save|", 8)) {
        size_t n = 0;
        unsigned char *buf = b64_decode(msg + 8, &n);
        if (!buf) return;
        wchar_t err[256] = L"";
        int ok = 0;
        if (g_cur_path[0]) {
            ok = write_file_all(g_cur_path, buf, n, err, 256);
            send_saved_result(ok, g_cur_path, err);
        } else {
            do_save_as(buf, n);
        }
        free(buf);
        return;
    }
    if (!wcsncmp(msg, L"ed-saveas|", 10)) {
        size_t n = 0;
        unsigned char *buf = b64_decode(msg + 10, &n);
        if (!buf) return;
        do_save_as(buf, n);
        free(buf);
        return;
    }
}

static void resize_webview(void) {
    if (!g_controller || !g_hwnd) return;
    RECT rc;
    GetClientRect(g_hwnd, &rc);
    RECT bounds = { 0, 0, rc.right, rc.bottom };
    g_controller->lpVtbl->put_Bounds(g_controller, bounds);
}

static int init_webview(void) {
    if (!g_loader) g_loader = LoadLibraryW(L"WebView2Loader.dll");
    if (!g_loader) {
        MessageBoxW(g_hwnd, L"无法加载 WebView2Loader.dll，请确认它与 UnitConvEditor.exe 在同一目录。", L"单位词典编辑器", MB_OK | MB_ICONERROR);
        return 0;
    }
    if (!g_create_env) g_create_env = (CreateEnvFn)(void *)GetProcAddress(g_loader, "CreateCoreWebView2EnvironmentWithOptions");
    if (!g_create_env) {
        MessageBoxW(g_hwnd, L"WebView2Loader.dll 版本不匹配。", L"单位词典编辑器", MB_OK | MB_ICONERROR);
        return 0;
    }
    if (GetFileAttributesW(g_page) == INVALID_FILE_ATTRIBUTES) {
        MessageBoxW(g_hwnd, L"找不到 unitconv-editor.html，请确认它与 UnitConvEditor.exe 在同一目录。", L"单位词典编辑器", MB_OK | MB_ICONERROR);
        return 0;
    }
    if (!g_env) {
        HANDLE done = CreateEventW(NULL, TRUE, FALSE, NULL);
        struct EnvHandler *eh = (struct EnvHandler *)calloc(1, sizeof(*eh));
        if (!done || !eh) { if (done) CloseHandle(done); if (eh) free(eh); return 0; }
        eh->vtbl = (const void **)env_vtbl; eh->refs = 1; eh->done = done;
        wchar_t udir[MAX_PATH * 2] = L"", la[MAX_PATH] = L"";
        if (GetEnvironmentVariableW(L"LOCALAPPDATA", la, MAX_PATH)) {
            wchar_t parent[MAX_PATH * 2];
            swprintf(parent, MAX_PATH * 2, L"%ls\\UnitConvEditor", la);
            CreateDirectoryW(parent, NULL);
            swprintf(udir, MAX_PATH * 2, L"%ls\\UnitConvEditor\\WebView2", la);
            CreateDirectoryW(udir, NULL);
        } else {
            swprintf(udir, MAX_PATH * 2, L"%lsWebView2", g_exe_dir);
        }
        HRESULT hr = g_create_env(NULL, udir, NULL, (ICoreWebView2CreateCoreWebView2EnvironmentCompletedHandler *)eh);
        if (FAILED(hr)) {
            MessageBoxW(g_hwnd, L"WebView2 Runtime 不可用或超时。\n请安装 WebView2 Runtime 后重试：\nhttps://developer.microsoft.com/microsoft-edge/webview2/", L"单位词典编辑器", MB_OK | MB_ICONERROR);
            CloseHandle(done); env_rel(eh);
            return 0;
        }
        BOOL env_ok = pump_until(done, 15000);
        if (env_ok) CloseHandle(done);   /* 超时：事件留给可能迟到的回调，不关 */
        if (!env_ok || !eh->env) {
            MessageBoxW(g_hwnd, L"WebView2 Runtime 不可用或超时。\n请安装 WebView2 Runtime 后重试：\nhttps://developer.microsoft.com/microsoft-edge/webview2/", L"单位词典编辑器", MB_OK | MB_ICONERROR);
            if (env_ok) env_rel(eh);
            return 0;
        }
        g_env = eh->env;
        env_rel(eh);
    }
    {
        HANDLE done = CreateEventW(NULL, TRUE, FALSE, NULL);
        struct CtrlHandler *ch = (struct CtrlHandler *)calloc(1, sizeof(*ch));
        if (!done || !ch) { if (done) CloseHandle(done); if (ch) free(ch); return 0; }
        ch->vtbl = (const void **)ctrl_vtbl; ch->refs = 1; ch->done = done;
        HRESULT hr = g_env->lpVtbl->CreateCoreWebView2Controller(g_env, g_webview_hwnd, (ICoreWebView2CreateCoreWebView2ControllerCompletedHandler *)ch);
        if (FAILED(hr) && hr != E_PENDING) {
            MessageBoxW(g_hwnd, L"WebView2 控制器创建失败。", L"单位词典编辑器", MB_OK | MB_ICONERROR);
            CloseHandle(done); ctrl_rel(ch);
            return 0;
        }
        BOOL ctrl_ok = pump_until(done, 15000);
        if (ctrl_ok) CloseHandle(done);
        if (!ctrl_ok || !ch->ctrl) {
            MessageBoxW(g_hwnd, L"WebView2 控制器创建超时。", L"单位词典编辑器", MB_OK | MB_ICONERROR);
            if (ctrl_ok) ctrl_rel(ch);
            return 0;
        }
        g_controller = ch->ctrl;
        ctrl_rel(ch);
    }
    g_controller->lpVtbl->put_IsVisible(g_controller, TRUE);
    if (FAILED(g_controller->lpVtbl->get_CoreWebView2(g_controller, &g_webview)) || !g_webview) return 0;
    {
        EventRegistrationToken tok;
        memset(&tok, 0, sizeof(tok));
        g_webview->lpVtbl->add_WebMessageReceived(g_webview, (ICoreWebView2WebMessageReceivedEventHandler *)&g_msgh, &tok);
    }
    swprintf(g_page_url, MAX_PATH * 6, L"file:///%ls", g_page);
    g_webview->lpVtbl->Navigate(g_webview, g_page_url);
    resize_webview();
    return 1;
}

static LRESULT CALLBACK wndproc(HWND h, UINT m, WPARAM w, LPARAM l) {
    switch (m) {
    case WM_SIZE:
        resize_webview();
        return 0;
    case WM_GETMINMAXINFO: {
        MINMAXINFO *mm = (MINMAXINFO *)l;
        mm->ptMinTrackSize.x = 820;
        mm->ptMinTrackSize.y = 520;
        return 0;
    }
    case WM_CLOSE:
        DestroyWindow(h);
        return 0;
    case WM_DESTROY:
        if (g_controller) { g_controller->lpVtbl->Close(g_controller); g_controller->lpVtbl->Release(g_controller); g_controller = NULL; }
        if (g_webview) { g_webview->lpVtbl->Release(g_webview); g_webview = NULL; }
        if (g_env) { g_env->lpVtbl->Release(g_env); g_env = NULL; }
        PostQuitMessage(0);
        return 0;
    }
    return DefWindowProcW(h, m, w, l);
}

int WINAPI wWinMain(HINSTANCE hi, HINSTANCE hp, PWSTR cmd, int show) {
    (void)hp; (void)cmd;
    g_hinst = hi;
    SetProcessDPIAware();
    wchar_t exe[MAX_PATH * 2];
    GetModuleFileNameW(NULL, exe, MAX_PATH * 2);
    wcsncpy(g_exe_dir, exe, MAX_PATH * 2 - 1);
    wchar_t *sl = wcsrchr(g_exe_dir, L'\\');
    if (sl) sl[1] = 0;
    swprintf(g_page, MAX_PATH * 2, L"%lsunitconv-editor.html", g_exe_dir);

    WNDCLASSEXW wc;
    memset(&wc, 0, sizeof(wc));
    wc.cbSize = sizeof(wc);
    wc.lpfnWndProc = wndproc;
    wc.hInstance = hi;
    wc.hCursor = LoadCursor(NULL, IDC_ARROW);
    wc.hbrBackground = (HBRUSH)(COLOR_WINDOW + 1);
    wc.lpszClassName = L"UnitConvEditorWnd";
    wc.hIcon = (HICON)LoadImageW(hi, MAKEINTRESOURCEW(1), IMAGE_ICON, 32, 32, LR_DEFAULTSIZE);
    wc.hIconSm = (HICON)LoadImageW(hi, MAKEINTRESOURCEW(1), IMAGE_ICON, 16, 16, LR_DEFAULTSIZE);
    RegisterClassExW(&wc);

    RECT rc = { 0, 0, 940, 640 };
    AdjustWindowRect(&rc, WS_OVERLAPPEDWINDOW, FALSE);
    int W = rc.right - rc.left, H = rc.bottom - rc.top;
    int sx = GetSystemMetrics(SM_CXSCREEN), sy = GetSystemMetrics(SM_CYSCREEN);
    g_hwnd = CreateWindowExW(0, L"UnitConvEditorWnd", L"单位词典编辑器", WS_OVERLAPPEDWINDOW,
                             (sx - W) / 2, (sy - H) / 2, W, H, NULL, NULL, hi, NULL);
    if (!g_hwnd) return 1;
    g_webview_hwnd = CreateWindowExW(0, L"STATIC", L"", WS_CHILD | WS_VISIBLE, 0, 0, 940, 640, g_hwnd, NULL, hi, NULL);
    ShowWindow(g_hwnd, show);
    UpdateWindow(g_hwnd);
    init_webview();
    MSG msg;
    while (GetMessageW(&msg, NULL, 0, 0) > 0) {
        TranslateMessage(&msg);
        DispatchMessageW(&msg);
    }
    return 0;
}
