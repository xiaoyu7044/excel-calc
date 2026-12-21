#!/bin/bash
# ExcelCalc v4 (Luckysheet + WebView2) 构建脚本
# 依赖: gcc-mingw-w64-x86-64, windres, 下载的 SDK 在 wv2/
set -e
cd "$(dirname "$0")/wv2"

INC="sdk/build/native/include"
OUT="../dist/v4/ExcelCalc.exe"

echo "== 1. 编译图标资源 =="
x86_64-w64-mingw32-windres icon.rc -O coff -o icon_res.o

echo "== 2. 编译宿主 =="
x86_64-w64-mingw32-gcc -O2 -mwindows -D_WIN32_WINNT=0x0A00 \
  -I "$INC" \
  -o "$OUT" host.c icon_res.o \
  -lgdi32 -lmsimg32 -luser32 -lole32 -loleaut32 -luuid -lshell32 -lshlwapi -lcomdlg32 -lwinhttp -lbcrypt -lm -static
rm -f icon_res.o

echo "== 3. 同步 Loader =="
cp sdk/runtimes/win-x64/native/WebView2Loader.dll ../dist/v4/

echo "== 4. 同步 app 资源 =="
rsync -a --delete app/ ../dist/v4/app/

echo "== 5. 完成 =="
du -sh ../dist/v4/
ls -la ../dist/v4/ExcelCalc.exe
