/* grid_test.c — 网格模型单测 */
#include <stdio.h>
#include <string.h>
#include "grid.h"

static int failures = 0;
static void check(const char *name, int cond, const char *detail) {
    if (cond) printf("ok  : %s\n", name);
    else { printf("FAIL: %s (%s)\n", name, detail); failures++; }
}

int main(void) {
    struct Grid g;
    grid_init(&g, 100, 26);
    char buf[128];

    /* 1. 数字输入 */
    grid_set(&g, 0, 0, "10");
    grid_display_text(&g, 0, 0, buf, sizeof buf);
    check("A1=10", strcmp(buf, "10") == 0, buf);

    /* 2. 科学计数法输入 */
    grid_set(&g, 1, 0, "1.23E-5");
    grid_display_text(&g, 1, 0, buf, sizeof buf);
    check("A2=1.23E-5 显示科学", strstr(buf, "E-0") != NULL, buf);

    /* 3. 公式 */
    grid_set(&g, 2, 0, "3");
    grid_set(&g, 3, 0, "=A1*A3");   /* A3=3, A1=10 → 30 */
    grid_display_text(&g, 3, 0, buf, sizeof buf);
    check("A4==A1*A3=30", strcmp(buf, "30") == 0, buf);

    /* 4. SUM 范围（A1=10, A2=1.23E-5, A3=3 → 13.0000123） */
    grid_set(&g, 4, 0, "=SUM(A1:A3)");
    grid_display_text(&g, 4, 0, buf, sizeof buf);
    check("A5==SUM(A1:A3)=13.0000123", strcmp(buf, "13.0000123") == 0, buf);

    /* 5. 重算联动：改 A3 → SUM 更新 */
    grid_set(&g, 2, 0, "5");
    grid_recalc(&g);
    grid_display_text(&g, 4, 0, buf, sizeof buf);
    check("A5 重算后=15.0000123", strcmp(buf, "15.0000123") == 0, buf);
    grid_display_text(&g, 3, 0, buf, sizeof buf);
    check("A4 重算后=50", strcmp(buf, "50") == 0, buf);

    /* 6. 错误：除零 */
    grid_set(&g, 5, 0, "=1/0");
    grid_display_text(&g, 5, 0, buf, sizeof buf);
    check("A6=1/0 → #DIV/0!", strstr(buf, "DIV") != NULL, buf);

    /* 7. 错误：语法 */
    grid_set(&g, 6, 0, "=A1+");
    grid_display_text(&g, 6, 0, buf, sizeof buf);
    check("A7 语法错误 → #SYNTAX", strstr(buf, "SYNTAX") != NULL, buf);

    /* 8. 文本 */
    grid_set(&g, 7, 0, "hello");
    grid_display_text(&g, 7, 0, buf, sizeof buf);
    check("A8=hello 文本", strcmp(buf, "hello") == 0, buf);

    /* 9. 科学计数法显示切换 */
    grid_set(&g, 1, 0, "1234567890123456");   /* 1.6e15 → auto 转科学 */
    g.fmt = GRID_FMT_AUTO;
    grid_display_text(&g, 1, 0, buf, sizeof buf);
    check("A2 大数 auto → 科学", strchr(buf, 'E') != NULL, buf);
    g.fmt = GRID_FMT_NORMAL;
    grid_display_text(&g, 1, 0, buf, sizeof buf);
    check("A2 大数 normal → 普通", strchr(buf, 'E') == NULL, buf);
    g.fmt = GRID_FMT_SCI;
    grid_display_text(&g, 1, 0, buf, sizeof buf);
    check("A2 sci → 科学", strchr(buf, 'E') != NULL, buf);

    /* 10. 千分位 */
    g.fmt = GRID_FMT_COMMA;
    grid_set(&g, 8, 0, "1234567.5");
    grid_display_text(&g, 8, 0, buf, sizeof buf);
    check("A9 千分位 1,234,567.5", strcmp(buf, "1,234,567.5") == 0, buf);

    /* 11. IF 公式 */
    grid_set(&g, 0, 1, "5");   /* B1=5 */
    grid_set(&g, 9, 0, "=IF(B1>3, 100, 0)");
    grid_display_text(&g, 9, 0, buf, sizeof buf);
    check("A10=IF(B1>3,100,0)=100", strcmp(buf, "100") == 0, buf);

    /* 12. 空单元格 */
    grid_display_text(&g, 20, 5, buf, sizeof buf);
    check("空单元格显示空", buf[0] == 0, buf);

    printf("\n%s (%d failures)\n", failures ? "FAILED" : "ALL PASSED", failures);
    return failures ? 1 : 0;
}
