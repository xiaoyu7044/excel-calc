/*
 * formula.h — Excel 式公式引擎（纯 C，可 Linux 单测 + Windows 交叉编译）
 *
 * 支持的语法：
 *   - 数字：123、1.23E-5、-4.5
 *   - 单元格引用：A1、B2（行 1-based，列 A-Z）
 *   - 范围：A1:A10、B2:C5
 *   - 运算符：+ - * / ^ %，括号
 *   - 函数：SUM/AVERAGE/MIN/MAX/COUNT/IF/AND/OR/NOT/ROUND/ROUNDUP/ROUNDDOWN/
 *          ABS/SQRT/POWER/EXP/LN/LOG/LOG10/MOD/INT/TRUNC/SIGN/PI/SIN/COS/TAN/
 *          CONCATENATE/LEFT/RIGHT/MID/LEN
 *   - 文本："abc" 单引号字符串
 *   - 比较：= <> < > <= >=  （用于 IF 条件）
 *
 * 用法：
 *   struct FormulaCtx ctx = {0};
 *   ctx.get_cell = my_get_cell;  // 回调：从网格取值
 *   ctx.ud = &my_data;
 *   double result;
 *   enum FormulaErr err = formula_eval("=SUM(A1:A10)", &ctx, &result);
 */
#ifndef FORMULA_H
#define FORMULA_H

#include <stddef.h>

/* 单元格值：数字或文本 */
struct CellVal {
    int is_num;        /* 1=数值, 0=文本 */
    double num;
    char text[128];    /* 文本值（不超过 127 字符） */
};

/* 取值回调：row=0-based, col=0-based（col 0=A） */
typedef void (*formula_get_cell_fn)(void *ud, int row, int col, struct CellVal *out);

/* 变量回调：按名字取值（如 WT、g）。返回 1 表示找到，0 表示未定义。 */
typedef int (*formula_get_var_fn)(void *ud, const char *name, double *out);

struct FormulaCtx {
    formula_get_cell_fn get_cell;
    void *ud;
    formula_get_var_fn get_var;   /* 可选：命名变量 */
};

enum FormulaErr {
    FORMULA_OK = 0,
    FORMULA_ERR_SYNTAX,      /* 语法错误 */
    FORMULA_ERR_DIV_ZERO,    /* 除零 */
    FORMULA_ERR_UNKNOWN_FN,  /* 未知函数 */
    FORMULA_ERR_CIRCULAR,    /* 循环引用（不深度检测，简单计数保护） */
    FORMULA_ERR_TYPE,        /* 类型错误（如对文本求值） */
    FORMULA_ERR_EMPTY,       /* 公式为空 */
    FORMULA_ERR_RANGE,       /* 范围越界 */
    FORMULA_ERR_DEPTH,       /* 递归过深 */
};

/* 解析范围引用（如 A1:B10）。返回 1 成功，0 失败。 */
int formula_parse_ref(const char *s, int *r1, int *c1, int *r2, int *c2);

/* 求值。expr 可带可不带 '=' 前缀。成功返回 FORMULA_OK 并写 result。 */
enum FormulaErr formula_eval(const char *expr, const struct FormulaCtx *ctx, double *result);

/* 求值并返回文本结果（供显示；数值格式化为最短表示，科学计数法自动）。 */
enum FormulaErr formula_eval_text(const char *expr, const struct FormulaCtx *ctx,
                                  char *out, size_t outsz);

/* 判断表达式是否为公式（以 = 开头） */
static inline int formula_is_formula(const char *s) {
    return s && s[0] == '=';
}

/* 错误码 → 中文描述（供 UI 显示） */
const char *formula_err_str(enum FormulaErr e);

#endif /* FORMULA_H */
