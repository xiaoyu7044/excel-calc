/*
 * grid.c — 网格数据模型实现
 */
#include "grid.h"

#include <ctype.h>
#include <math.h>
#include <stdio.h>
#include <stdlib.h>
#include <string.h>

void grid_init(struct Grid *g, int rows, int cols) {
    memset(g, 0, sizeof *g);
    g->rows = rows > GRID_MAX_ROWS ? GRID_MAX_ROWS : (rows < 1 ? 1 : rows);
    g->cols = cols > GRID_MAX_COLS ? GRID_MAX_COLS : (cols < 1 ? 1 : cols);
    g->fmt = GRID_FMT_AUTO;
}

/* 科学计数法输入识别：strtod 原生支持 1.23E-5，但需验证整个串是数字 */
int sci_parse(const char *s, double *out) {
    if (!s || !*s) return 0;
    char *end;
    double v = strtod(s, &end);
    while (*end == ' ' || *end == '\t') end++;
    if (end == s || *end != 0) return 0;   /* 有非数字残留 */
    if (out) *out = v;
    return 1;
}

/* 数字格式化 */
void fmt_number(double v, enum GridFmt fmt, char *out, size_t outsz) {
    if (isnan(v)) { snprintf(out, outsz, "#NUM!"); return; }
    if (isinf(v)) { snprintf(out, outsz, "#DIV/0!"); return; }
    if (v == 0) { snprintf(out, outsz, "0"); return; }
    double av = fabs(v);
    switch (fmt) {
    case GRID_FMT_NORMAL:
        snprintf(out, outsz, "%.12g", v);
        break;
    case GRID_FMT_SCI:
        snprintf(out, outsz, "%.6E", v);
        break;
    case GRID_FMT_COMMA: {
        /* 千分位：整数部分加逗号，保留最多 6 位小数 */
        char buf[64];
        snprintf(buf, sizeof buf, "%.6f", v);
        char *dot = strchr(buf, '.');
        char intpart[64];
        size_t ilen = dot ? (size_t)(dot - buf) : strlen(buf);
        memcpy(intpart, buf, ilen);
        intpart[ilen] = 0;
        char frac[16] = "";
        if (dot) {
            /* 去尾 0 */
            char *f = dot + 1;
            int fl = (int)strlen(f);
            while (fl > 0 && f[fl - 1] == '0') fl--;
            if (fl > 0) { memcpy(frac, f, fl); frac[fl] = 0; }
        }
        /* 加千分位 */
        char out_i[96];
        int oi = 0;
        int neg = 0;
        const char *ip = intpart;
        if (ip[0] == '-') { neg = 1; ip++; }
        int len = (int)strlen(ip);
        for (int i = 0; i < len; i++) {
            if (i > 0 && (len - i) % 3 == 0) out_i[oi++] = ',';
            out_i[oi++] = ip[i];
        }
        out_i[oi] = 0;
        if (frac[0]) snprintf(out, outsz, "%s%s.%s", neg ? "-" : "", out_i, frac);
        else snprintf(out, outsz, "%s%s", neg ? "-" : "", out_i);
        break;
    }
    default:  /* AUTO */
        if (av >= 1e15 || av < 1e-4) {
            snprintf(out, outsz, "%.6E", v);
        } else {
            snprintf(out, outsz, "%.12g", v);
        }
        break;
    }
}

void grid_get_cell(void *ud, int row, int col, struct CellVal *out) {
    struct Grid *g = (struct Grid *)ud;
    out->is_num = 0;
    out->num = 0;
    out->text[0] = 0;
    if (!g || row < 0 || row >= g->rows || col < 0 || col >= g->cols) return;
    const struct GridCell *c = &g->cells[row][col];
    if (c->is_formula) {
        out->is_num = 1;
        out->num = c->val;
    } else if (c->is_text) {
        snprintf(out->text, sizeof out->text, "%s", c->text);
    } else if (c->has_val) {
        out->is_num = 1;
        out->num = c->val;
    }
}

void grid_set(struct Grid *g, int row, int col, const char *text) {
    if (!g || row < 0 || row >= g->rows || col < 0 || col >= g->cols) return;
    struct GridCell *c = &g->cells[row][col];
    memset(c, 0, sizeof *c);
    snprintf(c->text, sizeof c->text, "%s", text ? text : "");
    const char *t = c->text;
    while (*t == ' ' || *t == '\t') t++;
    if (t[0] == '=' && t[1] != 0) {
        c->is_formula = 1;
        /* 立即求值 */
        struct FormulaCtx ctx;
        memset(&ctx, 0, sizeof ctx);
        ctx.get_cell = grid_get_cell;
        ctx.ud = g;
        c->err = formula_eval(t, &ctx, &c->val);
        c->has_val = (c->err == FORMULA_OK);
        if (c->err != FORMULA_OK) c->val = 0;
    } else {
        double v;
        if (sci_parse(t, &v)) {
            c->has_val = 1;
            c->val = v;
        } else if (t[0] == 0) {
            c->has_val = 0;
            c->val = 0;
        } else {
            c->is_text = 1;
            c->has_val = 1;
            c->val = 0;
        }
    }
}

void grid_recalc(struct Grid *g) {
    if (!g) return;
    /* 重算所有公式单元格（简单全表扫，500×26=13000 个，毫秒级） */
    struct FormulaCtx ctx;
    memset(&ctx, 0, sizeof ctx);
    ctx.get_cell = grid_get_cell;
    ctx.ud = g;
    for (int r = 0; r < g->rows; r++) {
        for (int c = 0; c < g->cols; c++) {
            struct GridCell *cell = &g->cells[r][c];
            if (cell->is_formula) {
                cell->err = formula_eval(cell->text, &ctx, &cell->val);
                cell->has_val = (cell->err == FORMULA_OK);
                if (cell->err != FORMULA_OK) cell->val = 0;
            }
        }
    }
}

void grid_display_text(const struct Grid *g, int row, int col, char *out, size_t outsz) {
    if (!g || row < 0 || row >= g->rows || col < 0 || col >= g->cols) {
        out[0] = 0;
        return;
    }
    const struct GridCell *c = &g->cells[row][col];
    if (c->is_formula) {
        if (c->err != FORMULA_OK) {
            const char *msg = "ERR";
            switch (c->err) {
            case FORMULA_ERR_SYNTAX: msg = "#SYNTAX"; break;
            case FORMULA_ERR_DIV_ZERO: msg = "#DIV/0!"; break;
            case FORMULA_ERR_UNKNOWN_FN: msg = "#NAME?"; break;
            case FORMULA_ERR_TYPE: msg = "#VALUE!"; break;
            case FORMULA_ERR_RANGE: msg = "#REF!"; break;
            default: msg = "#ERR"; break;
            }
            snprintf(out, outsz, "%s", msg);
        } else {
            fmt_number(c->val, g->fmt, out, outsz);
        }
    } else if (c->is_text) {
        snprintf(out, outsz, "%s", c->text);
    } else if (c->has_val) {
        fmt_number(c->val, g->fmt, out, outsz);
    } else {
        out[0] = 0;
    }
}

const char *grid_raw_text(const struct Grid *g, int row, int col) {
    if (!g || row < 0 || row >= g->rows || col < 0 || col >= g->cols) return "";
    return g->cells[row][col].text;
}

double grid_value(const struct Grid *g, int row, int col) {
    if (!g || row < 0 || row >= g->rows || col < 0 || col >= g->cols) return 0;
    return g->cells[row][col].val;
}
