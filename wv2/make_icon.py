#!/usr/bin/env python3
"""生成 ExcelCalc 图标：深藏青→蓝渐变圆角方块 + 白色「=」+ 金色「×」"""
from PIL import Image, ImageDraw

S = 1024  # 超采样画布


def lerp(a, b, t):
    return tuple(int(a[i] + (b[i] - a[i]) * t) for i in range(3))


def make_gradient(size, c1=(13, 43, 69), c2=(29, 107, 184)):
    img = Image.new("RGB", (size, size), c1)
    px = img.load()
    for y in range(size):
        for x in range(size):
            t = (x * 0.45 + y * 0.55) / size
            px[x, y] = lerp(c1, c2, min(1.0, t))
    return img


grad = make_gradient(S)
# 圆角蒙版
mask = Image.new("L", (S, S), 0)
md = ImageDraw.Draw(mask)
md.rounded_rectangle([0, 0, S - 1, S - 1], radius=int(S * 0.20), fill=255)
icon = Image.new("RGBA", (S, S), (0, 0, 0, 0))
icon.paste(grad, (0, 0), mask)

d = ImageDraw.Draw(icon)
# 外描边（亮一点的蓝）
d.rounded_rectangle([10, 10, S - 11, S - 11], radius=int(S * 0.195),
                    outline=(96, 160, 230, 140), width=14)

# 白色「=」：两条圆角横条，居中偏下
bar_w, bar_h = int(S * 0.44), int(S * 0.085)
cx = S // 2
y1 = int(S * 0.545)
y2 = int(S * 0.715)
for y in (y1, y2):
    d.rounded_rectangle([cx - bar_w // 2, y - bar_h // 2, cx + bar_w // 2, y + bar_h // 2],
                        radius=bar_h // 2, fill=(255, 255, 255, 255))

# 金色「×」：右上角，两条交叉圆角线
gx, gy = int(S * 0.685), int(S * 0.315)
arm = int(S * 0.115)
th = int(S * 0.052)
gold = (255, 181, 71, 255)
for dx in (1, -1):
    pts = [(gx - arm, gy - dx * arm), (gx + arm, gy + dx * arm)]
    d.line(pts, fill=gold, width=th)
# 用圆点把线两端补圆
for (px, py) in [(gx - arm, gy - arm), (gx + arm, gy + arm),
                 (gx - arm, gy + arm), (gx + arm, gy - arm)]:
    r = th // 2
    d.ellipse([px - r, py - r, px + r, py + r], fill=gold)

# 输出多尺寸 ico
sizes = [16, 20, 24, 32, 40, 48, 64, 128, 256]
base = icon.resize((256, 256), Image.LANCZOS)
base.save("/home/li/excel-calc/wv2/ExcelCalc.ico", format="ICO",
          sizes=[(s, s) for s in sizes])
base.save("/home/li/excel-calc/wv2/ExcelCalc_256.png")
# 16px 预览放大，便于检查小尺寸可读性
p16 = icon.resize((16, 16), Image.LANCZOS).resize((128, 128), Image.NEAREST)
p16.save("/home/li/excel-calc/wv2/icon16_preview.png")
print("ok")
