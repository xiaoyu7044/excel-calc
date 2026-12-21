#!/usr/bin/env python3
"""打包 ExcelCalc 发布 zip（Python zipfile，非 ASCII 文件名带 UTF-8 标志，避免 Windows 解压乱码）。
用法: python3 pack_dist.py v5.0   → dist/ExcelCalc-v5.0.zip 并同步固定别名 dist/ExcelCalc-v4.zip
"""
import os
import shutil
import sys
import zipfile

ROOT = os.path.dirname(os.path.abspath(__file__))
SRC = os.path.join(ROOT, "dist", "v4")
FILES = ["ExcelCalc.exe", "UnitConvEditor.exe", "WebView2Loader.dll",
         "unitconv.json", "unitconv-editor.html", "单位词典规范.md"]
DIRS = ["app"]


def main():
    ver = sys.argv[1] if len(sys.argv) > 1 else "5.0"
    ver_norm = ver.replace("v", "", 1)
    out = os.path.join(ROOT, "dist", "ExcelCalc-v%s.zip" % ver_norm)
    with zipfile.ZipFile(out, "w", zipfile.ZIP_DEFLATED, compresslevel=9) as z:
        for name in FILES:
            p = os.path.join(SRC, name)
            if os.path.isfile(p):
                z.write(p, name)
            else:
                print("skip missing:", name)
        for d in DIRS:
            base = os.path.join(SRC, d)
            for dp, _, fns in os.walk(base):
                for fn in sorted(fns):
                    fp = os.path.join(dp, fn)
                    z.write(fp, os.path.relpath(fp, SRC))
    shutil.copyfile(out, os.path.join(ROOT, "dist", "ExcelCalc-v4.zip"))
    print("OK", out, os.path.getsize(out), "bytes")


if __name__ == "__main__":
    main()
