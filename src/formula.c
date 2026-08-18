/*
 * formula.c — Excel 式公式引擎实现
 * 递归下降解析器：表达式 → 项 → 因子 → 原子（数字/引用/范围/函数/括号/字符串）
 */
#include "formula.h"

#include <ctype.h>
#include <math.h>
#include <stdio.h>
#include <stdlib.h>
#include <string.h>

/* ---------------- 内部解析器状态 ---------------- */
#define MAX_DEPTH 64
#define MAX_ARGS 256

struct Parser {
    const char *s;         /* 当前字符串（已跳过 '='） */
    const char *p;         /* 游标 */
    const struct FormulaCtx *ctx;
    double *result;
    int depth;
    enum FormulaErr err;
};

/* 单元格引用解析：返回 1 成功；out_row/out_col 0-based */
static int parse_cell_ref(const char *s, int *out_row, int *out_col) {
    if (!s || !isalpha((unsigned char)s[0])) return 0;
    int col = 0;
    const char *q = s;
    while (isalpha((unsigned char)*q)) {
        col = col * 26 + (toupper((unsigned char)*q) - 'A' + 1);
        q++;
    }
    if (col > 256) return 0;          /* 太宽的列（支持到 IV） */
    int row = 0, digits = 0;
    while (isdigit((unsigned char)*q)) {
        row = row * 10 + (*q - '0');
        q++;
        digits++;
        if (row > 100000) return 0;
    }
    if (digits == 0 || row < 1) return 0;
    *out_col = col - 1;               /* 0-based */
    *out_row = row - 1;
    return 1;
}

int formula_parse_ref(const char *s, int *r1, int *c1, int *r2, int *c2) {
    int r, c;
    if (!parse_cell_ref(s, &r, &c)) return 0;
    *r1 = *r2 = r;
    *c1 = *c2 = c;
    /* 检查 : 范围 */
    const char *colon = s;
    while (*colon && *colon != ':') colon++;
    if (*colon == ':') {
        int r2v, c2v;
        if (!parse_cell_ref(colon + 1, &r2v, &c2v)) return 0;
        *r2 = r2v;
        *c2 = c2v;
    }
    /* 归一化：r1<=r2, c1<=c2 */
    if (*r1 > *r2) { int t = *r1; *r1 = *r2; *r2 = t; }
    if (*c1 > *c2) { int t = *c1; *c1 = *c2; *c2 = t; }
    return 1;
}

/* 从上下文取单元格数值（文本→NaN） */
static double cell_num(struct Parser *ps, int row, int col) {
    struct CellVal v;
    v.is_num = 0;
    v.num = 0;
    v.text[0] = 0;
    if (ps->ctx && ps->ctx->get_cell) {
        ps->ctx->get_cell(ps->ctx->ud, row, col, &v);
    }
    return v.is_num ? v.num : NAN;
}

static double expr(struct Parser *ps);

static void skip_spaces(struct Parser *ps) {
    while (*ps->p == ' ' || *ps->p == '\t') ps->p++;
}

/* 函数参数分隔（逗号/右括号） */
static double call_func(struct Parser *ps, const char *name, size_t namelen) {
    /* 已知函数名表 */
    struct FnEntry { const char *name; int arity_min; int arity_max; };
    static const struct FnEntry fns[] = {
        {"SUM", 1, MAX_ARGS}, {"AVERAGE", 1, MAX_ARGS}, {"MIN", 1, MAX_ARGS},
        {"MAX", 1, MAX_ARGS}, {"COUNT", 1, MAX_ARGS}, {"IF", 3, 3},
        {"AND", 1, MAX_ARGS}, {"OR", 1, MAX_ARGS}, {"NOT", 1, 1},
        {"ROUND", 2, 2}, {"ROUNDUP", 2, 2}, {"ROUNDDOWN", 2, 2},
        {"ABS", 1, 1}, {"SQRT", 1, 1}, {"POWER", 2, 2},
        {"EXP", 1, 1}, {"LN", 1, 1}, {"LOG", 2, 2}, {"LOG10", 1, 1},
        {"MOD", 2, 2}, {"INT", 1, 1}, {"TRUNC", 1, 2}, {"SIGN", 1, 1},
        {"PI", 0, 0}, {"SIN", 1, 1}, {"COS", 1, 1}, {"TAN", 1, 1},
        {"ASIN", 1, 1}, {"ACOS", 1, 1}, {"ATAN", 1, 1},
        {"CONCATENATE", 1, MAX_ARGS}, {"LEFT", 2, 2}, {"RIGHT", 2, 2},
        {"MID", 3, 3}, {"LEN", 1, 1},
        {NULL, 0, 0}
    };
    const struct FnEntry *fe = NULL;
    for (const struct FnEntry *f = fns; f->name; f++) {
        if (strlen(f->name) == namelen && strncmp(f->name, name, namelen) == 0) {
            fe = f;
            break;
        }
    }
    if (!fe) {
        ps->err = FORMULA_ERR_UNKNOWN_FN;
        return NAN;
    }
    /* 收集参数 */
    double args[MAX_ARGS];
    int nargs = 0;
    /* 范围展开（SUM(A1:A10) 或 SUM(A1:A10, B2)） */
    skip_spaces(ps);
    if (*ps->p == ')') {   /* 零参数函数（PI() 等） */
        ps->p++;
        if (nargs < fe->arity_min || nargs > fe->arity_max) {
            ps->err = FORMULA_ERR_SYNTAX;
            return NAN;
        }
        goto exec;
    }
    for (;;) {
        skip_spaces(ps);   /* 逗号后的空格必须跳过（否则 tok 读到空） */
        /* 尝试解析范围引用 */
        int r1, c1, r2, c2;
        const char *save = ps->p;
        /* 读取一个引用 token（字母+数字[:字母+数字]） */
        char tok[32];
        int ti = 0;
        const char *q = ps->p;
        while (ti < 30 && (isalnum((unsigned char)*q) || *q == ':')) {
            tok[ti++] = *q++;
        }
        tok[ti] = 0;
        if (formula_parse_ref(tok, &r1, &c1, &r2, &c2)) {
            ps->p = q;
            /* 范围：逐个单元格压入 */
            int is_range = (r1 != r2 || c1 != c2);
            int is_sum_like = (strncmp(fe->name, "SUM", 3) == 0 ||
                               strncmp(fe->name, "AVERAGE", 7) == 0 ||
                               strncmp(fe->name, "MIN", 3) == 0 ||
                               strncmp(fe->name, "MAX", 3) == 0 ||
                               strncmp(fe->name, "COUNT", 5) == 0);
            if (is_range) {
                if (nargs + (r2 - r1 + 1) * (c2 - c1 + 1) > MAX_ARGS) {
                    ps->err = FORMULA_ERR_SYNTAX;
                    return NAN;
                }
                for (int rr = r1; rr <= r2; rr++) {
                    for (int cc = c1; cc <= c2; cc++) {
                        if (is_sum_like) {
                            args[nargs++] = cell_num(ps, rr, cc);
                        } else {
                            /* 非求和类函数（IF 等）范围展开为数值 */
                            args[nargs++] = cell_num(ps, rr, cc);
                        }
                    }
                }
            } else {
                if (nargs >= MAX_ARGS) { ps->err = FORMULA_ERR_SYNTAX; return NAN; }
                double v = cell_num(ps, r1, c1);
                /* 单格引用后可能跟比较符（IF(A1>5, ...)） */
                const char *cp2 = ps->p;
                int cmp2 = 0;
                if (strncmp(cp2, "<=", 2) == 0) { ps->p += 2; cmp2 = 1; }
                else if (strncmp(cp2, ">=", 2) == 0) { ps->p += 2; cmp2 = 1; }
                else if (strncmp(cp2, "<>", 2) == 0) { ps->p += 2; cmp2 = 1; }
                else if (*cp2 == '=') { ps->p++; cmp2 = 1; }
                else if (*cp2 == '<') { ps->p++; cmp2 = 1; }
                else if (*cp2 == '>') { ps->p++; cmp2 = 1; }
                if (cmp2) {
                    double rhs = expr(ps);
                    if (ps->err != FORMULA_OK) return NAN;
                    if (strncmp(cp2, "<=", 2) == 0) v = v <= rhs;
                    else if (strncmp(cp2, ">=", 2) == 0) v = v >= rhs;
                    else if (strncmp(cp2, "<>", 2) == 0) v = v != rhs;
                    else if (*cp2 == '=') v = v == rhs;
                    else if (*cp2 == '<') v = v < rhs;
                    else if (*cp2 == '>') v = v > rhs;
                }
                args[nargs++] = v;
            }
        } else {
            /* 普通表达式参数（支持比较 =<> 用于 IF 条件） */
            ps->p = save;
            if (nargs >= MAX_ARGS) { ps->err = FORMULA_ERR_SYNTAX; return NAN; }
            /* 解析比较表达式：expr (比较符 expr)? */
            double v = expr(ps);
            if (ps->err != FORMULA_OK) return NAN;
            skip_spaces(ps);
            const char *cp = ps->p;
            int cmp = 0;
            if (strncmp(cp, "<=", 2) == 0) { ps->p += 2; cmp = 1; }
            else if (strncmp(cp, ">=", 2) == 0) { ps->p += 2; cmp = 1; }
            else if (strncmp(cp, "<>", 2) == 0) { ps->p += 2; cmp = 1; }
            else if (*cp == '=') { ps->p++; cmp = 1; }
            else if (*cp == '<') { ps->p++; cmp = 1; }
            else if (*cp == '>') { ps->p++; cmp = 1; }
            if (cmp) {
                double rhs = expr(ps);
                if (ps->err != FORMULA_OK) return NAN;
                const char *op = cp;
                if (strncmp(op, "<=", 2) == 0) v = v <= rhs;
                else if (strncmp(op, ">=", 2) == 0) v = v >= rhs;
                else if (strncmp(op, "<>", 2) == 0) v = v != rhs;
                else if (*op == '=') v = v == rhs;
                else if (*op == '<') v = v < rhs;
                else if (*op == '>') v = v > rhs;
            }
            args[nargs++] = v;
        }
        if (ps->err != FORMULA_OK) return NAN;
        skip_spaces(ps);
        if (*ps->p == ',') { ps->p++; continue; }
        break;
    }
    skip_spaces(ps);
    if (*ps->p != ')') { ps->err = FORMULA_ERR_SYNTAX; return NAN; }
    ps->p++;
    if (nargs < fe->arity_min || nargs > fe->arity_max) {
        ps->err = FORMULA_ERR_SYNTAX;
        return NAN;
    }
exec:
    /* 执行函数 */
    const char *fn = fe->name;
    if (strcmp(fn, "SUM") == 0) { double s = 0; for (int i = 0; i < nargs; i++) s += args[i]; return s; }
    if (strcmp(fn, "AVERAGE") == 0) { double s = 0; int n = 0; for (int i = 0; i < nargs; i++) { if (!isnan(args[i])) { s += args[i]; n++; } } return n ? s / n : NAN; }
    if (strcmp(fn, "MIN") == 0) { double m = INFINITY; for (int i = 0; i < nargs; i++) if (!isnan(args[i]) && args[i] < m) m = args[i]; return isinf(m) ? 0 : m; }
    if (strcmp(fn, "MAX") == 0) { double m = -INFINITY; for (int i = 0; i < nargs; i++) if (!isnan(args[i]) && args[i] > m) m = args[i]; return isinf(m) ? 0 : m; }
    if (strcmp(fn, "COUNT") == 0) { int n = 0; for (int i = 0; i < nargs; i++) if (!isnan(args[i])) n++; return n; }
    if (strcmp(fn, "IF") == 0) return args[0] != 0 ? args[1] : args[2];
    if (strcmp(fn, "AND") == 0) { for (int i = 0; i < nargs; i++) if (!args[i]) return 0; return 1; }
    if (strcmp(fn, "OR") == 0) { for (int i = 0; i < nargs; i++) if (args[i]) return 1; return 0; }
    if (strcmp(fn, "NOT") == 0) return !args[0];
    if (strcmp(fn, "ROUND") == 0) { double m = pow(10, args[1]); return round(args[0] * m) / m; }
    if (strcmp(fn, "ROUNDUP") == 0) { double m = pow(10, args[1]); return ceil(args[0] * m - 1e-12) / m; }
    if (strcmp(fn, "ROUNDDOWN") == 0) { double m = pow(10, args[1]); return floor(args[0] * m + 1e-12) / m; }
    if (strcmp(fn, "ABS") == 0) return fabs(args[0]);
    if (strcmp(fn, "SQRT") == 0) return args[0] < 0 ? NAN : sqrt(args[0]);
    if (strcmp(fn, "POWER") == 0) return pow(args[0], args[1]);
    if (strcmp(fn, "EXP") == 0) return exp(args[0]);
    if (strcmp(fn, "LN") == 0) return args[0] <= 0 ? NAN : log(args[0]);
    if (strcmp(fn, "LOG") == 0) return args[0] <= 0 ? NAN : log(args[0]) / log(args[1] <= 0 ? 1 : args[1]);
    if (strcmp(fn, "LOG10") == 0) return args[0] <= 0 ? NAN : log10(args[0]);
    if (strcmp(fn, "MOD") == 0) { double m = fmod(args[0], args[1]); return m; }
    if (strcmp(fn, "INT") == 0) return floor(args[0]);
    if (strcmp(fn, "TRUNC") == 0) { double m = pow(10, nargs > 1 ? args[1] : 0); return trunc(args[0] * m) / m; }
    if (strcmp(fn, "SIGN") == 0) return args[0] > 0 ? 1 : (args[0] < 0 ? -1 : 0);
    if (strcmp(fn, "PI") == 0) return 3.14159265358979323846;
    if (strcmp(fn, "SIN") == 0) return sin(args[0]);
    if (strcmp(fn, "COS") == 0) return cos(args[0]);
    if (strcmp(fn, "TAN") == 0) return tan(args[0]);
    if (strcmp(fn, "ASIN") == 0) return asin(args[0]);
    if (strcmp(fn, "ACOS") == 0) return acos(args[0]);
    if (strcmp(fn, "ATAN") == 0) return atan(args[0]);
    if (strcmp(fn, "CONCATENATE") == 0) {
        static char buf[512];
        buf[0] = 0;
        size_t used = 0;
        for (int i = 0; i < nargs; i++) {
            char tmp[64];
            if (isnan(args[i])) snprintf(tmp, sizeof tmp, "0");
            else snprintf(tmp, sizeof tmp, "%g", args[i]);
            size_t l = strlen(tmp);
            if (used + l + 1 < sizeof buf) { memcpy(buf + used, tmp, l); used += l; }
        }
        buf[used] = 0;
        /* 数值化：若是纯数字串则转数字 */
        char *end;
        double d = strtod(buf, &end);
        if (end != buf && *end == 0) return d;
        /* 否则返回 NaN 表示文本（简化：文本结果不通过数值通道） */
        ps->err = FORMULA_ERR_TYPE;
        return NAN;
    }
    if (strcmp(fn, "LEFT") == 0 || strcmp(fn, "RIGHT") == 0 || strcmp(fn, "MID") == 0 ||
        strcmp(fn, "LEN") == 0) {
        ps->err = FORMULA_ERR_TYPE;  /* 文本函数简化处理 */
        return NAN;
    }
    ps->err = FORMULA_ERR_UNKNOWN_FN;
    return NAN;
}

/* 原子：数字 / 单元格 / 函数 / 括号 / 一元负号 */
static double atom(struct Parser *ps) {
    if (ps->depth++ > MAX_DEPTH) { ps->err = FORMULA_ERR_DEPTH; return NAN; }
    skip_spaces(ps);
    const char *p = ps->p;
    if (*p == '(') {
        ps->p++;
        double v = expr(ps);
        skip_spaces(ps);
        if (*ps->p != ')') { ps->err = FORMULA_ERR_SYNTAX; return NAN; }
        ps->p++;
        return v;
    }
    if (*p == '-') {
        ps->p++;
        return -atom(ps);
    }
    if (*p == '+') {
        ps->p++;
        return atom(ps);
    }
    /* 数字 */
    if (isdigit((unsigned char)*p) || *p == '.') {
        char *end;
        double v = strtod(p, &end);
        if (end == p) { ps->err = FORMULA_ERR_SYNTAX; return NAN; }
        ps->p = end;
        return v;
    }
    /* 单元格引用或函数名 */
    if (isalpha((unsigned char)*p)) {
        /* 读取标识符（字母+数字+冒号） */
        char ident[64];
        int i = 0;
        while (i < 62 && (isalnum((unsigned char)*p) || *p == ':' || *p == '_')) {
            ident[i++] = *p++;
        }
        ident[i] = 0;
        /* 函数调用？ */
        if (*p == '(') {
            ps->p = p + 1;   /* 同步游标到 '(' 之后（此前用局部 p 读标识符，ps->p 未移动） */
            return call_func(ps, ident, strlen(ident));
        }
        /* 单元格引用 */
        ps->p = p;   /* 同步游标到标识符之后 */
        int r, c;
        if (parse_cell_ref(ident, &r, &c)) {
            return cell_num(ps, r, c);
        }
        /* 命名变量（如 WT、g） */
        if (ps->ctx && ps->ctx->get_var) {
            double vv;
            if (ps->ctx->get_var(ps->ctx->ud, ident, &vv)) {
                return vv;
            }
        }
        ps->err = FORMULA_ERR_SYNTAX;
        return NAN;
    }
    /* 字符串常量（单引号） */
    if (*p == '\'') {
        ps->p++;
        double acc = 0;
        int has = 0;
        while (*ps->p && *ps->p != '\'') {
            if (isdigit((unsigned char)*ps->p) || *ps->p == '.') {
                char *end;
                double v = strtod(ps->p, &end);
                if (end != ps->p) { acc = v; has = 1; ps->p = end; continue; }
            }
            ps->p++;
        }
        if (*ps->p == '\'') ps->p++;
        return has ? acc : NAN;
    }
    ps->err = FORMULA_ERR_SYNTAX;
    return NAN;
}

/* 因子：幂运算（右结合） */
static double factor(struct Parser *ps) {
    double base = atom(ps);
    if (ps->err != FORMULA_OK) return NAN;
    skip_spaces(ps);
    if (*ps->p == '^') {
        ps->p++;
        double exp = factor(ps);
        return pow(base, exp);
    }
    return base;
}

/* 项：乘除取模 */
static double term(struct Parser *ps) {
    double v = factor(ps);
    if (ps->err != FORMULA_OK) return NAN;
    for (;;) {
        skip_spaces(ps);
        char op = *ps->p;
        if (op == '*' || op == '/' || op == '%') {
            ps->p++;
            double rhs = factor(ps);
            if (ps->err != FORMULA_OK) return NAN;
            if (op == '*') v *= rhs;
            else if (op == '/') {
                if (rhs == 0) { ps->err = FORMULA_ERR_DIV_ZERO; return NAN; }
                v /= rhs;
            } else {
                if (rhs == 0) { ps->err = FORMULA_ERR_DIV_ZERO; return NAN; }
                v = fmod(v, rhs);
            }
        } else break;
    }
    return v;
}

/* 表达式：加减 */
static double expr(struct Parser *ps) {
    double v = term(ps);
    if (ps->err != FORMULA_OK) return NAN;
    for (;;) {
        skip_spaces(ps);
        char op = *ps->p;
        if (op == '+' || op == '-') {
            ps->p++;
            double rhs = term(ps);
            if (ps->err != FORMULA_OK) return NAN;
            v = (op == '+') ? v + rhs : v - rhs;
        } else break;
    }
    return v;
}

/* 比较（供 IF 条件等）：返回 0/1 */
static int compare(struct Parser *ps, double *out) {
    skip_spaces(ps);
    double a = expr(ps);
    if (ps->err != FORMULA_OK) return 0;
    skip_spaces(ps);
    const char *p = ps->p;
    if (strncmp(p, "<=", 2) == 0) { ps->p += 2; double b = expr(ps); *out = a <= b; return 1; }
    if (strncmp(p, ">=", 2) == 0) { ps->p += 2; double b = expr(ps); *out = a >= b; return 1; }
    if (strncmp(p, "<>", 2) == 0) { ps->p += 2; double b = expr(ps); *out = a != b; return 1; }
    if (*p == '=') { ps->p++; double b = expr(ps); *out = a == b; return 1; }
    if (*p == '<') { ps->p++; double b = expr(ps); *out = a < b; return 1; }
    if (*p == '>') { ps->p++; double b = expr(ps); *out = a > b; return 1; }
    *out = a;
    return 1;
}

/* ---------------- 公开接口 ---------------- */

enum FormulaErr formula_eval(const char *expr_in, const struct FormulaCtx *ctx, double *result) {
    if (!expr_in || !result) return FORMULA_ERR_EMPTY;
    const char *s = expr_in;
    while (*s == ' ') s++;
    if (*s == '=') s++;
    struct Parser ps;
    memset(&ps, 0, sizeof ps);
    ps.s = s;
    ps.p = s;
    ps.ctx = ctx;
    ps.result = result;
    double v;
    if (compare(&ps, &v) == 0 || ps.err != FORMULA_OK) {
        if (ps.err == FORMULA_OK) ps.err = FORMULA_ERR_SYNTAX;
        return ps.err;
    }
    skip_spaces(&ps);
    if (*ps.p != 0) return FORMULA_ERR_SYNTAX;
    *result = v;
    return FORMULA_OK;
}

enum FormulaErr formula_eval_text(const char *expr, const struct FormulaCtx *ctx,
                                  char *out, size_t outsz) {
    double v;
    enum FormulaErr e = formula_eval(expr, ctx, &v);
    if (e != FORMULA_OK) return e;
    if (isnan(v)) {
        snprintf(out, outsz, "#NUM!");
    } else if (isinf(v)) {
        snprintf(out, outsz, "#DIV/0!");
    } else if (v == 0) {
        snprintf(out, outsz, "0");
    } else {
        /* 自动科学计数法：大数/小数 */
        double av = fabs(v);
        if (av >= 1e15 || av < 1e-4) {
            snprintf(out, outsz, "%.6E", v);
        } else {
            /* 去掉多余 0 */
            snprintf(out, outsz, "%.12g", v);
        }
    }
    return FORMULA_OK;
}

/* ---------------- Linux 单测入口 ---------------- */
#ifdef FORMULA_TEST
#include <stdio.h>

static double grid[10][26];
static void test_get_cell(void *ud, int row, int col, struct CellVal *out) {
    (void)ud;
    if (row < 0 || row >= 10 || col < 0 || col >= 26) { out->is_num = 0; out->text[0] = 0; return; }
    double v = grid[row][col];
    if (v == 12345.678) { /* 哨兵=空 */ }
    if (v == 0 && grid[row][col] == 0 && !isnan(v)) {
        /* 需要区分空和 0：用 NaN 表示空 */
    }
    out->is_num = 1;
    out->num = v;
}

static int failures = 0;
static void check(const char *expr, double expect, int expect_ok) {
    struct FormulaCtx ctx;
    memset(&ctx, 0, sizeof ctx);
    ctx.get_cell = test_get_cell;
    double r;
    enum FormulaErr e = formula_eval(expr, &ctx, &r);
    if (expect_ok) {
        if (e != FORMULA_OK) {
            printf("FAIL: %-24s err=%d (expect %.6g)\n", expr, e, expect);
            failures++;
        } else if (fabs(r - expect) > 1e-9 * (1 + fabs(expect))) {
            printf("FAIL: %-24s got %.12g expect %.12g\n", expr, r, expect);
            failures++;
        } else {
            printf("ok  : %-24s = %.12g\n", expr, r);
        }
    } else {
        if (e == FORMULA_OK) {
            printf("FAIL: %-24s should have failed, got %.12g\n", expr, r);
            failures++;
        } else {
            printf("ok  : %-24s correctly errors (%d)\n", expr, e);
        }
    }
}

int main(void) {
    printf("=== 公式引擎单测 ===\n");
    memset(grid, 0, sizeof grid);
    grid[0][0] = 10;    /* A1 */
    grid[1][0] = 20;    /* A2 */
    grid[2][0] = 30;    /* A3 */
    grid[0][1] = 5;     /* B1 */
    grid[1][1] = 7;     /* B2 */
    grid[2][1] = 3;     /* B3 */

    check("=1+2", 3, 1);
    check("=1+2*3", 7, 1);
    check("=(1+2)*3", 9, 1);
    check("=10/4", 2.5, 1);
    check("=2^10", 1024, 1);
    check("=A1+A2", 30, 1);
    check("=A1*B2", 70, 1);
    check("=SUM(A1:A3)", 60, 1);
    check("=SUM(A1:A3, B1:B3)", 75, 1);
    check("=AVERAGE(A1:A3)", 20, 1);
    check("=MAX(A1:A3)", 30, 1);
    check("=MIN(A1:A3)", 10, 1);
    check("=IF(A1>5, 100, 0)", 100, 1);
    check("=IF(A1>15, 100, 0)", 0, 1);
    check("=ROUND(3.14159, 2)", 3.14, 1);
    check("=ABS(-5)", 5, 1);
    check("=SQRT(16)", 4, 1);
    check("=POWER(2, 8)", 256, 1);
    check("=LOG10(1000)", 3, 1);
    check("=MOD(10, 3)", 1, 1);
    check("=PI()", 3.14159265358979, 1);
    check("=SIN(0)", 0, 1);
    check("=COS(0)", 1, 1);
    check("=TAN(0)", 0, 1);
    check("=1.23E-5", 0.0000123, 1);
    check("=1E3", 1000, 1);
    check("=5%", 0.05, 0);  /* % 后缀暂不支持 → 报错 */
    check("=1/0", 0, 0);
    check("=FOO(1)", 0, 0);
    check("=SUM(", 0, 0);
    check("=A1+", 0, 0);
    check("=2+2*", 0, 0);
    check("=SQRT(-1)", 0, 1);  /* sqrt(-1)=NaN 但语法 OK */

    printf("\n%s (%d failures)\n", failures ? "FAILED" : "ALL PASSED", failures);
    return failures ? 1 : 0;
}
#endif /* FORMULA_TEST */

/* ---------------- 错误码 → 中文描述 ---------------- */
const char *formula_err_str(enum FormulaErr e) {
    switch (e) {
    case FORMULA_OK:          return "OK";
    case FORMULA_ERR_SYNTAX:  return "\u8bed\u6cd5\u9519\u8bef";
    case FORMULA_ERR_DIV_ZERO: return "\u9664\u96f6";
    case FORMULA_ERR_UNKNOWN_FN: return "\u672a\u77e5\u51fd\u6570";
    case FORMULA_ERR_CIRCULAR: return "\u5faa\u73af\u5f15\u7528";
    case FORMULA_ERR_TYPE:    return "\u7c7b\u578b\u9519\u8bef";
    case FORMULA_ERR_EMPTY:   return "\u7a7a\u8868\u8fbe\u5f0f";
    case FORMULA_ERR_RANGE:   return "\u8303\u56f4\u8d8a\u754c";
    case FORMULA_ERR_DEPTH:   return "\u9012\u5f52\u8fc7\u6df1";
    default:                  return "\u672a\u77e5\u9519\u8bef";
    }
}
