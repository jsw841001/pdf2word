"""Build the application icon (ICO + PNG) without external assets."""
from __future__ import annotations

import os
from pathlib import Path

from PIL import Image, ImageDraw, ImageFilter, ImageFont

ROOT = Path(__file__).resolve().parents[1]
OUT = ROOT / "app" / "assets"
OUT.mkdir(parents=True, exist_ok=True)

S = 1024  # supersampled working canvas


def font(size: int) -> ImageFont.FreeTypeFont:
    for candidate in (
        r"C:\Windows\Fonts\arialbd.ttf",
        r"C:\Windows\Fonts\segoeuib.ttf",
        r"C:\Windows\Fonts\arial.ttf",
    ):
        if os.path.exists(candidate):
            return ImageFont.truetype(candidate, size)
    return ImageFont.load_default()


img = Image.new("RGBA", (S, S), (0, 0, 0, 0))

# Rounded-square blue gradient background
mask = Image.new("L", (S, S), 0)
ImageDraw.Draw(mask).rounded_rectangle((48, 48, S - 48, S - 48), radius=230, fill=255)
grad = Image.new("RGBA", (S, S))
gp = grad.load()
top = (59, 130, 246)
bottom = (29, 78, 216)
for y in range(S):
    t = min(1.0, max(0.0, (y - 48) / (S - 96)))
    color = tuple(int(top[i] * (1 - t) + bottom[i] * t) for i in range(3)) + (255,)
    for x in range(S):
        gp[x, y] = color
img.paste(grad, (0, 0), mask)

draw = ImageDraw.Draw(img)

# Soft highlight at the top
highlight = Image.new("RGBA", (S, S), (0, 0, 0, 0))
hd = ImageDraw.Draw(highlight)
hd.ellipse((120, -400, S - 120, 430), fill=(255, 255, 255, 38))
highlight = highlight.filter(ImageFilter.GaussianBlur(90))
img = Image.alpha_composite(img, Image.composite(highlight, Image.new("RGBA", (S, S), (0, 0, 0, 0)), mask))
draw = ImageDraw.Draw(img)

# Document shadow
shadow = Image.new("RGBA", (S, S), (0, 0, 0, 0))
sd = ImageDraw.Draw(shadow)
sd.rounded_rectangle((255, 205, 760, 880), radius=64, fill=(8, 25, 78, 120))
shadow = shadow.filter(ImageFilter.GaussianBlur(34))
img = Image.alpha_composite(img, shadow)
draw = ImageDraw.Draw(img)

# Document body
page_box = (246, 166, 706, 812)
draw.rounded_rectangle(page_box, radius=58, fill=(255, 255, 255, 255))

# Folded corner (top-right)
fold = [(574, 166), (706, 166), (706, 298)]
draw.polygon(fold, fill=(219, 234, 254, 255))
draw.line([(574, 166), (706, 298)], fill=(191, 219, 254, 255), width=5)

# Red PDF banner
draw.rounded_rectangle((288, 316, 664, 474), radius=40, fill=(239, 68, 68, 255))
pdf_font = font(114)
bbox = draw.textbbox((0, 0), "PDF", font=pdf_font)
tw, th = bbox[2] - bbox[0], bbox[3] - bbox[1]
draw.text(((288 + 664 - tw) / 2 - bbox[0], (316 + 474 - th) / 2 - bbox[1]), "PDF", font=pdf_font, fill="white")

# Text lines on the page
for i, width in enumerate((250, 310, 186)):
    y = 548 + i * 64
    draw.rounded_rectangle((310, y, 310 + width, y + 24), radius=12, fill=(203, 213, 225, 255))

# Conversion badge with a bold W
cx, cy, r = 714, 760, 196
draw.ellipse((cx - r - 12, cy - r - 12, cx + r + 12, cy + r + 12), fill=(255, 255, 255, 255))
draw.ellipse((cx - r, cy - r, cx + r, cy + r), fill=(29, 78, 216, 255))
draw.ellipse((cx - r + 26, cy - r + 26, cx + r - 26, cy + r - 26), outline=(96, 165, 250, 255), width=9)

w_font = font(240)
bbox = draw.textbbox((0, 0), "W", font=w_font)
tw, th = bbox[2] - bbox[0], bbox[3] - bbox[1]
draw.text((cx - tw / 2 - bbox[0], cy - th / 2 - bbox[1] - 4), "W", font=w_font, fill="white")

# Downsample for crisp edges
master = img.resize((256, 256), Image.LANCZOS)
master.save(OUT / "icon.png")
img.resize((64, 64), Image.LANCZOS).save(OUT / "icon_64.png")

sizes = [(256, 256), (128, 128), (64, 64), (48, 48), (32, 32), (24, 24), (16, 16)]
master.save(OUT / "icon.ico", format="ICO", sizes=sizes)
print(f"Icon written to {OUT}")
for p in sorted(OUT.iterdir()):
    print(p.name, p.stat().st_size)
