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
# 自动更新源地址为私有构建配置：放在 wv2/update_url.local（已被 .gitignore 忽略），
# 开源源码与发布的源码包不含任何站点地址；没有该文件时编译出的程序不启用在线更新。
UPD_FLAGS=()
if [ -f update_url.local ]; then
  UPD_URL=$(tr -d '\r\n' < update_url.local)
  if [ -n "$UPD_URL" ]; then
    UPD_FLAGS=("-DAPP_UPDATE_URL=L\"$UPD_URL\"")
    echo "  (更新源: 已从 update_url.local 注入)"
  fi
fi
x86_64-w64-mingw32-gcc -O2 -mwindows -D_WIN32_WINNT=0x0A00 \
  "${UPD_FLAGS[@]}" \
  -I "$INC" \
  -o "$OUT" host.c icon_res.o \
  -lgdi32 -lmsimg32 -luser32 -lole32 -loleaut32 -luuid -lshell32 -lshlwapi -lcomdlg32 -lwinhttp -lbcrypt -ldbghelp -lm -static
rm -f icon_res.o

echo "== 3. 同步 Loader =="
cp sdk/runtimes/win-x64/native/WebView2Loader.dll ../dist/v4/

echo "== 4. 同步 app 资源 =="
rsync -a --delete app/ ../dist/v4/app/

echo "== 5. 完成 =="
du -sh ../dist/v4/
ls -la ../dist/v4/ExcelCalc.exe
