/*
 * grid.h — 网格数据模型（与 Win32 UI 解耦，纯 C）
 *
 * - 单元格存储：文本（原始输入）+ 解析后的值/显示
 * - 公式：以 = 开头 → 求值缓存
 * - 科学计数法：输入识别 1.23E-5、显示格式化（普通/科学/千分位）
 */
#ifndef GRID_H
#define GRID_H

#include "formula.h"

#define GRID_MAX_ROWS 500
#define GRID_MAX_COLS 26        /* A-Z */
#define GRID_CELL_TEXT 64

enum GridFmt { GRID_FMT_AUTO = 0, GRID_FMT_NORMAL, GRID_FMT_SCI, GRID_FMT_COMMA };

struct GridCell {
    char text[GRID_CELL_TEXT];   /* 原始输入（用户敲的，可能是公式） */
    double val;                  /* 数值结果（公式求值/数字解析；文本=0） */
    int is_formula;              /* 1 = 公式 */
    int is_text;                 /* 1 = 文本（非数字非公式） */
    int err;                     /* 公式错误码（FORMULA_ERR_*），0=无 */
    int has_val;                 /* 1 = 已有求值结果 */
};

struct Grid {
    struct GridCell cells[GRID_MAX_ROWS][GRID_MAX_COLS];
    int rows;
    int cols;
    enum GridFmt fmt;            /* 显示格式 */
};

/* 初始化网格 */
void grid_init(struct Grid *g, int rows, int cols);

/* 设置单元格内容（自动判定：公式/数字/文本；公式立即求值） */
void grid_set(struct Grid *g, int row, int col, const char *text);

/* 公式求值回调适配（供 formula.h 使用） */
void grid_get_cell(void *ud, int row, int col, struct CellVal *out);

/* 全表重算（任一公式单元格依赖变化时调用） */
void grid_recalc(struct Grid *g);

/* 取显示文本（格式化后，科学计数法/千分位） */
void grid_display_text(const struct Grid *g, int row, int col, char *out, size_t outsz);

/* 取原始文本 */
const char *grid_raw_text(const struct Grid *g, int row, int col);

/* 取数值（无值返回 0） */
double grid_value(const struct Grid *g, int row, int col);

/* 科学计数法输入识别：把 "1.23E-5" 转成数字。返回 1 成功。 */
int sci_parse(const char *s, double *out);

/* 显示格式化：auto/normal/sci/comma。返回写入 out 的字符串。 */
void fmt_number(double v, enum GridFmt fmt, char *out, size_t outsz);

#endif /* GRID_H */
