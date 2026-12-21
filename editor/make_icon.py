#!/usr/bin/env python3
"""单位词典编辑器图标：深藏青→蓝渐变圆角方块 + 白色双向换算箭头 + 金色圆点"""
from PIL import Image, ImageDraw

S = 1024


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
mask = Image.new("L", (S, S), 0)
md = ImageDraw.Draw(mask)
md.rounded_rectangle([0, 0, S - 1, S - 1], radius=int(S * 0.20), fill=255)
icon = Image.new("RGBA", (S, S), (0, 0, 0, 0))
icon.paste(grad, (0, 0), mask)
d = ImageDraw.Draw(icon)
d.rounded_rectangle([10, 10, S - 11, S - 11], radius=int(S * 0.195),
                    outline=(96, 160, 230, 140), width=14)

W = (255, 255, 255, 255)
gold = (255, 181, 71, 255)
# 双向箭头：上箭头向右、下箭头向左
th = int(S * 0.075)
x0, x1 = int(S * 0.20), int(S * 0.80)
y_top, y_bot = int(S * 0.36), int(S * 0.62)
r = th // 2
# 上：横线 + 箭头头
d.rounded_rectangle([x0, y_top - r, x1 - int(S * 0.10), y_top + r], radius=r, fill=W)
ah, aw = int(S * 0.16), int(S * 0.13)
ax, ay = x1 - int(S * 0.04), y_top
d.polygon([(ax, ay), (ax - aw, ay - ah // 2 - int(S * 0.03)), (ax - aw, ay + ah // 2 + int(S * 0.03))], fill=W)
# 下：横线 + 箭头头（向左）
d.rounded_rectangle([x0 + int(S * 0.10), y_bot - r, x1, y_bot + r], radius=r, fill=W)
bx, by = x0 + int(S * 0.04), y_bot
d.polygon([(bx, by), (bx + aw, by - ah // 2 - int(S * 0.03)), (bx + aw, by + ah // 2 + int(S * 0.03))], fill=W)
# 金色圆点（换算系数点缀）
gr = int(S * 0.055)
d.ellipse([int(S * 0.72) - gr, int(S * 0.72) - gr, int(S * 0.72) + gr, int(S * 0.72) + gr], fill=gold)

sizes = [16, 20, 24, 32, 40, 48, 64, 128, 256]
base = icon.resize((256, 256), Image.LANCZOS)
base.save("UnitConvEditor.ico", format="ICO", sizes=[(s, s) for s in sizes])
print("UnitConvEditor.ico written")
