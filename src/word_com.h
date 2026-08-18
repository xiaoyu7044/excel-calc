/*
 * word_com.h — Word COM 自动化封装（外置工具 ↔ 正在运行的 Word）
 * 零安装：GetActiveObject 连接活动 Word 实例，读选区/写单元格
 */
#ifndef WORD_COM_H
#define WORD_COM_H

#include <windows.h>

struct WordSel {
    int in_table;        /* 1=在表格内 */
    int table_index;     /* 第几张表（1-based） */
    int row;             /* 行号（1-based） */
    int col;             /* 列号（1-based） */
    wchar_t doc_name[256];
};

/* 连接活动 Word（GetActiveObject）。返回 1 成功。 */
int word_connect(void);

/* 最近一次错误描述（宽字符，调试用） */
const wchar_t *word_last_error(void);

/* 断开连接并释放 */
void word_disconnect(void);

/* 是否已连接 */
int word_connected(void);

/* 读取当前选区所在单元格的行列。返回 1 成功。 */
int word_get_selection(struct WordSel *out);

/* 把文本写入当前选中的单元格 */
int word_set_cell_text(const wchar_t *text);

/* 高亮选中当前单元格（Excel 式视觉反馈） */
int word_select_current_cell(void);

/* 读取当前单元格的值（供公式引用） */
int word_get_cell_value(int row, int col, wchar_t *out, int outsz);

#endif
