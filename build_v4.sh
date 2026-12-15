#!/bin/bash
# ExcelCalc v4 (Luckysheet + WebView2) 构建脚本
# 依赖: gcc-mingw-w64-x86-64, 下载的 SDK 在 wv2/
set -e
cd "$(dirname "$0")/wv2"

INC="sdk/build/native/include"
OUT="../dist/v4/ExcelCalc.exe"

echo "== 1. 编译宿主 =="
x86_64-w64-mingw32-gcc -O2 -mwindows -D_WIN32_WINNT=0x0A00 \
  -I "$INC" \
  -o "$OUT" host.c \
  -lgdi32 -luser32 -lole32 -loleaut32 -luuid -lshell32 -lm -static

echo "== 2. 同步 Loader =="
cp sdk/runtimes/win-x64/native/WebView2Loader.dll ../dist/v4/

echo "== 3. 同步 app 资源 =="
rsync -a --delete app/ ../dist/v4/app/

echo "== 4. 完成 =="
du -sh ../dist/v4/
ls -la ../dist/v4/ExcelCalc.exe
