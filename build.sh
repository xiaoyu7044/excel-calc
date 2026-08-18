#!/bin/bash
# ExcelCalc 编译脚本（Linux 交叉编译 Windows exe）
# 依赖：x86_64-w64-mingw32-gcc（Debian/Ubuntu: apt install gcc-mingw-w64-x86-64）
set -e
cd "$(dirname "$0")/src"

echo "== 编译 ExcelCalc.exe =="
x86_64-w64-mingw32-gcc -O2 -mwindows \
  -fexec-charset=GBK -finput-charset=UTF-8 \
  -o ../dist/ExcelCalc.exe \
  main.c grid.c formula.c \
  -lgdi32 -luser32 -lcomctl32 -lm -static

echo "== 完成 =="
ls -la ../dist/ExcelCalc.exe

echo ""
echo "== 运行 Linux 单测（公式引擎 + 网格模型） =="
gcc -O2 -o /tmp/excelcalc_ftest formula.c -lm -DFORMULA_TEST
/tmp/excelcalc_ftest | tail -1
gcc -O2 -o /tmp/excelcalc_gtest grid_test.c grid.c formula.c -lm
/tmp/excelcalc_gtest | tail -1
