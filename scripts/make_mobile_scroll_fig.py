#!/usr/bin/env python3
"""スマホ商品ページで価格・カートボタンがどこにあるかを示す図を作る。

使い方: python3 make_mobile_scroll_fig.py <スマホ全体スクショ(3倍)> <価格のY座標(CSS px)> <画面の高さ(CSS px)> <出力png>
"""
import sys
from PIL import Image, ImageDraw, ImageFont

src, price_y, vh, out = sys.argv[1], float(sys.argv[2]), float(sys.argv[3]), sys.argv[4]
SCALE = 3  # iPhone 13 の deviceScaleFactor
B = "/usr/share/fonts/opentype/noto/NotoSansCJK-Bold.ttc"
R = "/usr/share/fonts/opentype/noto/NotoSansCJK-Regular.ttc"

full = Image.open(src).convert("RGB")
cut_css = price_y + vh * 1.2  # 価格の少し下まで
full = full.crop((0, 0, full.width, int(cut_css * SCALE)))
TH_W = 150
k = TH_W / full.width
thumb = full.resize((TH_W, int(full.height * k)))

W, H = 760, thumb.height + 140
canvas = Image.new("RGB", (W, H), "white")
d = ImageDraw.Draw(canvas)
fb, fr, fs = ImageFont.truetype(B, 30), ImageFont.truetype(R, 22), ImageFont.truetype(B, 22)
d.text((30, 20), "スマホの商品ページ（活ロブスター530g L×2匹）", font=fb, fill="#222")
d.text((30, 62), "iPhone 13 の画面で、上から何画面ぶん下にあるか", font=fr, fill="#666")

x0, y0 = 220, 110
canvas.paste(thumb, (x0, y0))
d.rectangle([x0 - 1, y0 - 1, x0 + TH_W, y0 + thumb.height], outline="#999")
px_per_css = TH_W / (full.width / SCALE)
n = 1
y = 0.0
while y < cut_css:
    top = y0 + y * px_per_css
    d.line([(x0 - 40, top), (x0 - 8, top)], fill="#999", width=2)
    d.text((x0 - 120, top - 2), f"{n}画面目", font=fr, fill="#777")
    y += vh
    n += 1

py = y0 + price_y * px_per_css
d.line([(x0 - 10, py), (x0 + TH_W + 20, py)], fill="#c62828", width=4)
d.text((x0 + TH_W + 30, py - 40), "ここで初めて", font=fs, fill="#c62828")
d.text((x0 + TH_W + 30, py - 10), "価格とカートボタン", font=fs, fill="#c62828")
d.text((x0 + TH_W + 30, py + 22), f"（約{price_y / vh:.0f}画面ぶん下）", font=fr, fill="#c62828")
d.text((x0 + TH_W + 30, y0 + 20), "写真8枚が", font=fs, fill="#333")
d.text((x0 + TH_W + 30, y0 + 50), "縦に並んでいる", font=fs, fill="#333")
d.text((x0 + TH_W + 30, y0 + 90), "（説明文はなし）", font=fr, fill="#666")
canvas.save(out)
print(out, canvas.size)
