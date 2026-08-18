/*
 * word_com.c — Word COM 自动化实现（v2：Information 直读行列 + 诊断）
 *
 * 读取路径（最简可靠）：
 *   Application.Selection                          → Selection 对象
 *   Selection.Information(wdWithInTable=12)        → 是否在表格中 (True=-1)
 *   Selection.Information(wdStartOfRangeRowNumber=16)   → 行号 (Long)
 *   Selection.Information(wdStartOfRangeColumnNumber=17) → 列号 (Long)
 *
 * 写回路径：
 *   Selection.Cells(1).Range.Text = "x"   （光标在格内）
 *   或 Selection.Text = "x"
 *
 * 诊断：word_last_error 记录最近一次失败阶段 + HRESULT，UI 显示。
 */
#define WIN32_LEAN_AND_MEAN
#define UNICODE
#define _UNICODE
#include <windows.h>
#include <oleauto.h>
#include <stdio.h>
#include <string.h>
#include "word_com.h"

static IDispatch *g_app = NULL;
static wchar_t g_last_err[256] = L"";

const wchar_t *word_last_error(void) { return g_last_err; }

static void set_err(const wchar_t *stage, HRESULT hr) {
    swprintf(g_last_err, 256, L"%ls (0x%08X)", stage, (unsigned)hr);
}

/* ---------------- IDispatch 封装 ---------------- */
/* 通用 Invoke：返回 VARIANT */
static HRESULT disp_invoke(IDispatch *d, const wchar_t *name, DWORD flags,
                           VARIANT *args, int nargs, VARIANT *out) {
    DISPID id = DISPID_UNKNOWN;
    wchar_t *names[1] = { (wchar_t *)name };
    HRESULT hr = d->lpVtbl->GetIDsOfNames(d, &IID_NULL, names, 1, LOCALE_USER_DEFAULT, &id);
    if (FAILED(hr)) return hr;
    DISPPARAMS dp;
    dp.rgvarg = args;
    dp.cArgs = nargs;
    dp.cNamedArgs = 0;
    dp.rgdispidNamedArgs = NULL;
    return d->lpVtbl->Invoke(d, id, &IID_NULL, LOCALE_USER_DEFAULT,
                             flags, &dp, out, NULL, NULL);
}

/* 无参属性 GET，返回 IDispatch */
static IDispatch *disp_get_prop(IDispatch *d, const wchar_t *name) {
    VARIANT v;
    VariantInit(&v);
    HRESULT hr = disp_invoke(d, name, DISPATCH_PROPERTYGET, NULL, 0, &v);
    if (FAILED(hr)) return NULL;
    IDispatch *out = (v.vt == VT_DISPATCH) ? v.pdispVal : NULL;
    VariantClear(&v);
    return out;
}

/* 带 1 个 long 参数的方法调用，返回 IDispatch（如 Cells(1)） */
/* Word 集合的索引访问（Cells(1)）走默认成员 Item 的方法调用 */
static IDispatch *disp_call_long_prop(IDispatch *d, const wchar_t *name, long arg0) {
    VARIANT arg;
    VariantInit(&arg);
    arg.vt = VT_I4;
    arg.lVal = arg0;
    VARIANT v;
    VariantInit(&v);
    HRESULT hr = disp_invoke(d, name, DISPATCH_METHOD, &arg, 1, &v);
    if (FAILED(hr)) {
        /* 备选：PROPERTYGET */
        VariantClear(&v);
        VariantInit(&v);
        hr = disp_invoke(d, name, DISPATCH_PROPERTYGET, &arg, 1, &v);
        if (FAILED(hr)) return NULL;
    }
    IDispatch *out = (v.vt == VT_DISPATCH) ? v.pdispVal : NULL;
    VariantClear(&v);
    return out;
}

/* 带参方法调用，返回 Long（用于 Information(n)）—— 纯 DISPATCH_METHOD */
static HRESULT disp_call_long(IDispatch *d, const wchar_t *name, long arg0, long *out) {
    *out = 0;
    VARIANT arg;
    VariantInit(&arg);
    arg.vt = VT_I4;
    arg.lVal = arg0;
    VARIANT res;
    VariantInit(&res);
    HRESULT hr = disp_invoke(d, name, DISPATCH_METHOD, &arg, 1, &res);
    if (FAILED(hr)) return hr;
    if (res.vt == VT_I4) *out = res.lVal;
    else if (res.vt == VT_I2) *out = res.iVal;
    else if (res.vt == VT_R8) *out = (long)res.dblVal;
    else if (res.vt == VT_BOOL) *out = res.boolVal ? -1 : 0;
    else if (res.vt == VT_UI4) *out = (long)res.ulVal;
    VariantClear(&res);
    return S_OK;
}

/* 无参属性 GET，返回 Long（用于 Cells(1).RowIndex 等） */
static HRESULT disp_get_long(IDispatch *d, const wchar_t *name, long *out) {
    *out = 0;
    VARIANT res;
    VariantInit(&res);
    HRESULT hr = disp_invoke(d, name, DISPATCH_PROPERTYGET, NULL, 0, &res);
    if (FAILED(hr)) return hr;
    if (res.vt == VT_I4) *out = res.lVal;
    else if (res.vt == VT_I2) *out = res.iVal;
    else if (res.vt == VT_R8) *out = (long)res.dblVal;
    else if (res.vt == VT_UI4) *out = (long)res.ulVal;
    VariantClear(&res);
    return S_OK;
}

/* 设置对象的字符串属性（如 Range.Text = "x"） */
static HRESULT disp_set_str_prop(IDispatch *d, const wchar_t *name, const wchar_t *val) {
    DISPID id = DISPID_UNKNOWN;
    wchar_t *names[1] = { (wchar_t *)name };
    HRESULT hr = d->lpVtbl->GetIDsOfNames(d, &IID_NULL, names, 1, LOCALE_USER_DEFAULT, &id);
    if (FAILED(hr)) return hr;
    VARIANT v;
    VariantInit(&v);
    v.vt = VT_BSTR;
    v.bstrVal = SysAllocString(val);
    DISPID putid = DISPID_PROPERTYPUT;
    DISPPARAMS dp;
    dp.rgvarg = &v;
    dp.cArgs = 1;
    dp.cNamedArgs = 1;
    dp.rgdispidNamedArgs = &putid;
    hr = d->lpVtbl->Invoke(d, id, &IID_NULL, LOCALE_USER_DEFAULT,
                           DISPATCH_PROPERTYPUT, &dp, NULL, NULL, NULL);
    VariantClear(&v);
    return hr;
}

/* 调用无参方法（如 Select()） */
static HRESULT disp_call_void(IDispatch *d, const wchar_t *name) {
    DISPID id = DISPID_UNKNOWN;
    wchar_t *names[1] = { (wchar_t *)name };
    HRESULT hr = d->lpVtbl->GetIDsOfNames(d, &IID_NULL, names, 1, LOCALE_USER_DEFAULT, &id);
    if (FAILED(hr)) return hr;
    DISPPARAMS dp = { 0 };
    return d->lpVtbl->Invoke(d, id, &IID_NULL, LOCALE_USER_DEFAULT,
                             DISPATCH_METHOD, &dp, NULL, NULL, NULL);
}

/* ---------------- 连接 ---------------- */
int word_connect(void) {
    if (g_app) return 1;
    HRESULT hr = CoInitializeEx(NULL, COINIT_APARTMENTTHREADED);
    if (FAILED(hr) && hr != RPC_E_CHANGED_MODE) {
        set_err(L"COM \u521d\u59cb\u5316\u5931\u8d25", hr);
        return 0;
    }
    CLSID clsid;
    hr = CLSIDFromProgID(L"Word.Application", &clsid);
    if (FAILED(hr)) {
        set_err(L"CLSIDFromProgID \u5931\u8d25", hr);
        return 0;
    }
    IUnknown *unk = NULL;
    hr = GetActiveObject(&clsid, NULL, &unk);
    if (FAILED(hr) || !unk) {
        set_err(L"\u8fde\u63a5 Word \u5931\u8d25\uff08\u8bf7\u5148\u6253\u5f00 Word \u6587\u6863\uff09", hr);
        return 0;
    }
    hr = unk->lpVtbl->QueryInterface(unk, &IID_IDispatch, (void **)&g_app);
    unk->lpVtbl->Release(unk);
    if (FAILED(hr) || !g_app) {
        set_err(L"QueryInterface \u5931\u8d25", hr);
        return 0;
    }
    g_last_err[0] = 0;
    return 1;
}

void word_disconnect(void) {
    if (g_app) { g_app->lpVtbl->Release(g_app); g_app = NULL; }
    CoUninitialize();
}

int word_connected(void) { return g_app != NULL; }

/* ---------------- 选区查询（Cells 路径，WPS 兼容） ---------------- */
int word_get_selection(struct WordSel *out) {
    if (!g_app) return 0;
    memset(out, 0, sizeof *out);

    IDispatch *sel = disp_get_prop(g_app, L"Selection");
    if (!sel) {
        set_err(L"\u83b7\u53d6 Selection \u5931\u8d25", E_FAIL);
        return 0;
    }

    /* Selection.Cells(1) — 光标在表格单元格内时返回该格 */
    IDispatch *cells = disp_call_long_prop(sel, L"Cells", 1);
    if (!cells) {
        /* 不在表格内（Cells(1) 失败）—— 正常情况，非错误 */
        sel->lpVtbl->Release(sel);
        return 0;
    }

    long row = 0, col = 0;
    HRESULT hr1 = disp_get_long(cells, L"RowIndex", &row);
    HRESULT hr2 = disp_get_long(cells, L"ColumnIndex", &col);
    cells->lpVtbl->Release(cells);
    sel->lpVtbl->Release(sel);

    if (FAILED(hr1) || FAILED(hr2)) {
        set_err(L"RowIndex/ColumnIndex \u8bfb\u53d6\u5931\u8d25", FAILED(hr1) ? hr1 : hr2);
        return 0;
    }
    if (row <= 0 || col <= 0) return 0;
    out->in_table = 1;
    out->row = row;
    out->col = col;
    g_last_err[0] = 0;
    return 1;
}

/* ---------------- 高亮选中指定单元格（基于行列） ---------------- */
int word_select_current_cell(void) {
    if (!g_app) return 0;
    struct WordSel sel;
    if (!word_get_selection(&sel)) return 0;
    /* Selection.Tables(1).Cell(row, col).Select() */
    IDispatch *s = disp_get_prop(g_app, L"Selection");
    if (!s) return 0;
    IDispatch *tables = disp_call_long_prop(s, L"Tables", 1);
    if (!tables) { s->lpVtbl->Release(s); return 0; }
    VARIANT args[2];
    VariantInit(&args[0]); args[0].vt = VT_I4; args[0].lVal = sel.col;  /* 逆序 */
    VariantInit(&args[1]); args[1].vt = VT_I4; args[1].lVal = sel.row;
    VARIANT v;
    VariantInit(&v);
    HRESULT hr = disp_invoke(tables, L"Cell", DISPATCH_PROPERTYGET, args, 2, &v);
    if (SUCCEEDED(hr) && v.vt == VT_DISPATCH) {
        IDispatch *cell = v.pdispVal;
        VariantClear(&v);
        hr = disp_call_void(cell, L"Select");
        cell->lpVtbl->Release(cell);
    } else {
        VariantClear(&v);
        hr = E_FAIL;
    }
    tables->lpVtbl->Release(tables);
    s->lpVtbl->Release(s);
    return SUCCEEDED(hr);
}

/* ---------------- 写回当前单元格（基于行列） ---------------- */
int word_set_cell_text(const wchar_t *text) {
    if (!g_app) return 0;
    struct WordSel sel;
    if (!word_get_selection(&sel)) return 0;
    /* Selection.Tables(1).Cell(row, col).Range.Text = text */
    IDispatch *s = disp_get_prop(g_app, L"Selection");
    if (!s) return 0;
    IDispatch *tables = disp_call_long_prop(s, L"Tables", 1);
    if (!tables) { s->lpVtbl->Release(s); return 0; }
    VARIANT args[2];
    VariantInit(&args[0]); args[0].vt = VT_I4; args[0].lVal = sel.col;  /* 逆序 */
    VariantInit(&args[1]); args[1].vt = VT_I4; args[1].lVal = sel.row;
    VARIANT v;
    VariantInit(&v);
    HRESULT hr = disp_invoke(tables, L"Cell", DISPATCH_PROPERTYGET, args, 2, &v);
    if (SUCCEEDED(hr) && v.vt == VT_DISPATCH) {
        IDispatch *cell = v.pdispVal;
        VariantClear(&v);
        IDispatch *range = disp_get_prop(cell, L"Range");
        if (range) {
            hr = disp_set_str_prop(range, L"Text", text);
            range->lpVtbl->Release(range);
        } else {
            hr = E_FAIL;
        }
        cell->lpVtbl->Release(cell);
    } else {
        VariantClear(&v);
        hr = E_FAIL;
    }
    tables->lpVtbl->Release(tables);
    s->lpVtbl->Release(s);
    if (FAILED(hr)) {
        set_err(L"\u5199\u56de\u5355\u5143\u683c\u5931\u8d25", hr);
        return 0;
    }
    return 1;
}

/* ---------------- 读单元格值（公式引用） ---------------- */
int word_get_cell_value(int row, int col, wchar_t *out, int outsz) {
    if (!g_app || !out || outsz <= 0) return 0;
    out[0] = 0;
    /* Selection.Tables(1).Cell(row, col).Range.Text */
    IDispatch *sel = disp_get_prop(g_app, L"Selection");
    if (!sel) return 0;
    IDispatch *tables = disp_call_long_prop(sel, L"Tables", 1);
    if (!tables) { sel->lpVtbl->Release(sel); return 0; }

    /* Cell(row, col) — 两参数 */
    VARIANT args[2];
    VariantInit(&args[0]); args[0].vt = VT_I4; args[0].lVal = col;  /* 逆序 */
    VariantInit(&args[1]); args[1].vt = VT_I4; args[1].lVal = row;
    VARIANT v;
    VariantInit(&v);
    HRESULT hr = disp_invoke(tables, L"Cell", DISPATCH_PROPERTYGET, args, 2, &v);
    if (FAILED(hr) || v.vt != VT_DISPATCH) {
        VariantClear(&v);
        tables->lpVtbl->Release(tables);
        sel->lpVtbl->Release(sel);
        return 0;
    }
    IDispatch *cell = v.pdispVal;
    VariantClear(&v);

    IDispatch *range = disp_get_prop(cell, L"Range");
    if (range) {
        DISPID id = DISPID_UNKNOWN;
        wchar_t *names[1] = { L"Text" };
        if (SUCCEEDED(range->lpVtbl->GetIDsOfNames(range, &IID_NULL, names, 1, LOCALE_USER_DEFAULT, &id))) {
            VARIANT tv;
            VariantInit(&tv);
            DISPPARAMS dp = { 0 };
            if (SUCCEEDED(range->lpVtbl->Invoke(range, id, &IID_NULL, LOCALE_USER_DEFAULT,
                                                DISPATCH_PROPERTYGET, &dp, &tv, NULL, NULL))) {
                if (tv.vt == VT_BSTR && tv.bstrVal) {
                    wcsncpy(out, tv.bstrVal, outsz - 1);
                    out[outsz - 1] = 0;
                }
                VariantClear(&tv);
            }
        }
        range->lpVtbl->Release(range);
    }
    cell->lpVtbl->Release(cell);
    tables->lpVtbl->Release(tables);
    sel->lpVtbl->Release(sel);
    return out[0] != 0;
}
