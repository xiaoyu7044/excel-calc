#!/usr/bin/env python3
"""打包 ExcelCalc 发布 zip（Python zipfile，非 ASCII 文件名带 UTF-8 标志，避免 Windows 解压乱码）。
用法: python3 pack_dist.py 5.1   → dist/ExcelCalc-v5.1.zip（不再复制 v4.zip 兼容别名）
"""
import os
import sys
import zipfile

ROOT = os.path.dirname(os.path.abspath(__file__))
SRC = os.path.join(ROOT, "dist", "v4")
FILES = ["ExcelCalc.exe", "UnitConvEditor.exe", "WebView2Loader.dll",
         "unitconv.json", "unitconv-editor.html", "单位词典规范.md"]
# dist/v4 里没放 unitconv.json 时的备选来源：用出厂词典顶上（程序里它和运行时词典格式相同）
FALLBACK = {"unitconv.json": os.path.join(ROOT, "wv2", "unitconv.factory.json")}
DIRS = ["app"]


def main():
    ver = sys.argv[1] if len(sys.argv) > 1 else "5.0"
    ver_norm = ver.replace("v", "", 1)
    out = os.path.join(ROOT, "dist", "ExcelCalc-v%s.zip" % ver_norm)
    with zipfile.ZipFile(out, "w", zipfile.ZIP_DEFLATED, compresslevel=9) as z:
        for name in FILES:
            p = os.path.join(SRC, name)
            if not os.path.isfile(p) and name in FALLBACK and os.path.isfile(FALLBACK[name]):
                p = FALLBACK[name]
                print("fallback:", name, "<-", os.path.relpath(p, ROOT))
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
    print("OK", out, os.path.getsize(out), "bytes")


if __name__ == "__main__":
    main()
