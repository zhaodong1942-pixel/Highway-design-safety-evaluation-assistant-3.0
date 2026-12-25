# -*- coding: utf-8 -*-
"""为链接生成带中文说明的二维码图片（PNG）。

用法：
    python tools/make_link_qrcode.py --url https://example.com/ --title "标题" \
        --lines "副标题一" "副标题二" --out 二维码.png

依赖：qrcode + pillow（pip install qrcode pillow）。
中文字体默认取 pwa/py/fonts/SimHei.ttf（项目内置，保证不出方块）。
"""
import argparse
import os
import sys

import qrcode
from PIL import Image, ImageDraw, ImageFont

HERE = os.path.dirname(os.path.abspath(__file__))
PROJ = os.path.dirname(HERE)
FONT = os.path.join(PROJ, "pwa", "py", "fonts", "SimHei.ttf")

INK = (27, 36, 50)
SUB = (110, 122, 140)
BRAND = (31, 95, 208)


def fit_font(draw, text, size, max_w, min_size=11):
    """按可用宽度自动缩字号，避免长 URL 撑破画面。"""
    while size > min_size:
        f = ImageFont.truetype(FONT, size)
        if draw.textlength(text, font=f) <= max_w:
            return f
        size -= 1
    return ImageFont.truetype(FONT, min_size)


def build(url, title, lines, out, box=14, border=3):
    qr = qrcode.QRCode(
        version=None,
        error_correction=qrcode.constants.ERROR_CORRECT_M,
        box_size=box,
        border=border,
    )
    qr.add_data(url)
    qr.make(fit=True)
    img = qr.make_image(fill_color=INK, back_color="white").convert("RGB")

    pad = 52
    title_h = 78 if title else 0
    line_h = 44
    sub_h = line_h * len(lines) + 20
    W = img.width + pad * 2
    H = pad + title_h + img.height + 22 + sub_h + pad - 12

    canvas = Image.new("RGB", (W, H), "white")
    d = ImageDraw.Draw(canvas)
    max_w = W - pad * 2

    y = pad
    if title:
        f_title = fit_font(d, title, 38, max_w)
        d.text(((W - d.textlength(title, font=f_title)) / 2, y),
               title, font=f_title, fill=INK)
        y += title_h - 10
    canvas.paste(img, (pad, y))
    y += img.height + 22

    for i, line in enumerate(lines):
        size = 24 if i == 0 else 20
        f = fit_font(d, line, size, max_w)
        color = BRAND if i == 0 else SUB
        d.text(((W - d.textlength(line, font=f)) / 2, y), line, font=f, fill=color)
        y += line_h

    canvas.save(out, "PNG")
    return out, canvas.size


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--url", required=True)
    ap.add_argument("--title", default="")
    ap.add_argument("--lines", nargs="*", default=[])
    ap.add_argument("--out", required=True)
    ap.add_argument("--box", type=int, default=14)
    args = ap.parse_args()

    if not os.path.isfile(FONT):
        raise SystemExit("中文字体不存在: %s" % FONT)

    out, size = build(args.url, args.title, args.lines, args.out, box=args.box)
    print("已生成: %s  (%dx%d)" % (out, size[0], size[1]))
    print("指向  : %s" % args.url)
    return 0


if __name__ == "__main__":
    sys.exit(main())
