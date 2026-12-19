# -*- coding: utf-8 -*-
"""生成 Excel核价助手 的图标资源（蓝白主题）。"""
from pathlib import Path

from PIL import Image, ImageChops, ImageDraw, ImageFilter, ImageFont

ROOT = Path(__file__).resolve().parents[1]
ASSETS = ROOT / "assets"
ASSETS.mkdir(parents=True, exist_ok=True)

MASTER = 1024
BLUE_TOP = (37, 99, 235)
BLUE_BOTTOM = (14, 165, 233)
WHITE = (255, 255, 255, 255)


def _font(path: str, size: int) -> ImageFont.FreeTypeFont:
    return ImageFont.truetype(path, size)


def _rounded_mask(size: int, radius: int) -> Image.Image:
    mask = Image.new("L", (size, size), 0)
    draw = ImageDraw.Draw(mask)
    draw.rounded_rectangle((32, 32, size - 32, size - 32), radius=radius, fill=255)
    return mask


def _gradient() -> Image.Image:
    image = Image.new("RGBA", (MASTER, MASTER), (0, 0, 0, 0))
    pixels = image.load()
    span = MASTER - 1
    for y in range(MASTER):
        t = y / span
        r = round(BLUE_TOP[0] * (1 - t) + BLUE_BOTTOM[0] * t)
        g = round(BLUE_TOP[1] * (1 - t) + BLUE_BOTTOM[1] * t)
        b = round(BLUE_TOP[2] * (1 - t) + BLUE_BOTTOM[2] * t)
        for x in range(MASTER):
            pixels[x, y] = (r, g, b, 255)
    image.putalpha(_rounded_mask(MASTER, 230))
    return image


def _draw_grid(draw: ImageDraw.ImageDraw) -> None:
    # 半透明白色表格，作为“Excel”语义的底纹，不填底色，避免盖住主字母。
    left, top, right, bottom = 148, 176, 764, 840
    draw.rounded_rectangle(
        (left, top, right, bottom), radius=60, outline=(255, 255, 255, 92), width=5
    )
    grid = (255, 255, 255, 50)
    for x in (left + 154, left + 308, left + 462):
        draw.line((x, top + 24, x, bottom - 24), fill=grid, width=5)
    for y in (top + 166, top + 332, top + 498):
        draw.line((left + 24, y, right - 24, y), fill=grid, width=5)


def _draw_badge(draw: ImageDraw.ImageDraw) -> None:
    cx, cy, radius = 790, 792, 136
    draw.ellipse(
        (cx - radius - 13, cy - radius - 13, cx + radius + 13, cy + radius + 13),
        fill=(255, 255, 255, 230),
    )
    draw.ellipse((cx - radius, cy - radius, cx + radius, cy + radius), fill=WHITE)
    font = _font(r"C:\Windows\Fonts\seguibl.ttf", 176)
    draw.text((cx, cy + 4), "¥", font=font, fill=BLUE_TOP, anchor="mm")


def build(master: Image.Image) -> None:
    mask = _rounded_mask(MASTER, 230)
    # 斜向柔光限制在圆角范围内。
    glow = Image.new("RGBA", (MASTER, MASTER), (0, 0, 0, 0))
    gdraw = ImageDraw.Draw(glow)
    gdraw.ellipse((-320, -430, 700, 540), fill=(255, 255, 255, 42))
    glow = glow.filter(ImageFilter.GaussianBlur(100))
    master.alpha_composite(glow)
    master.putalpha(ImageChops.multiply(master.getchannel("A"), mask))

    draw = ImageDraw.Draw(master)
    _draw_grid(draw)
    font = _font(r"C:\Windows\Fonts\seguibl.ttf", 430)
    draw.text((438, 486), "XL", font=font, fill=WHITE, anchor="mm")
    _draw_badge(draw)
    draw.rounded_rectangle(
        (32, 32, MASTER - 32, MASTER - 32),
        radius=230,
        outline=(255, 255, 255, 95),
        width=5,
    )


def main() -> None:
    icon = _gradient()
    build(icon)
    icon.save(ASSETS / "app.png")
    icon.resize((256, 256), Image.LANCZOS).save(ASSETS / "app_256.png")
    sizes = [(16, 16), (20, 20), (24, 24), (32, 32), (40, 40), (48, 48),
             (64, 64), (128, 128), (256, 256)]
    icon.save(ASSETS / "app.ico", sizes=sizes)
    print(ASSETS / "app.ico")


if __name__ == "__main__":
    main()
