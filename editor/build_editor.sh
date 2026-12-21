#!/bin/bash
# UnitConvEditor — 单位词典编辑器 构建脚本
set -e
cd "$(dirname "$0")"
INC="../wv2/sdk/build/native/include"
OUT="../dist/v4/UnitConvEditor.exe"
echo "== 1. 图标 =="
[ -f UnitConvEditor.ico ] || python3 make_icon.py
x86_64-w64-mingw32-windres icon.rc -O coff -o icon_res.o
echo "== 2. 编译宿主 =="
x86_64-w64-mingw32-gcc -O2 -municode -mwindows -D_WIN32_WINNT=0x0A00 \
  -I "$INC" \
  -o "$OUT" host.c icon_res.o \
  -lgdi32 -luser32 -lole32 -loleaut32 -luuid -lshell32 -lcomdlg32 -lm -static
rm -f icon_res.o
echo "== 3. 同步页面 =="
cp index.html ../dist/v4/unitconv-editor.html
echo "== 4. 完成 =="
ls -la "$OUT"
