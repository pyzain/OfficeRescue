#!/usr/bin/env python3
"""Draws the installer pictures from the OfficeRescue icon.

    python tools/make_installer_art.py          (writes into ./assets)

Outputs
  wizard.png        left panel of the installer's first and last page (328 x 628, drawn for 200% scaling)
  wizard-small.png  small badge in the corner of the other installer pages (110 x 110)
  splash.png        picture behind the loading screen of OfficeRescue.exe (1040 x 600, shown at 520 x 300)

Everything is computed: a vertical colour gradient, a sunflower (phyllotaxis) dot field like the one in the
icon (dot i sits at radius c * sqrt(i) and angle i * 137.508 degrees) and a few lines of text.
Needs Python 3.9+, Pillow and a bold and a regular sans font (DejaVu Sans is looked for first).
"""
import math
import os
import sys

from PIL import Image, ImageDraw, ImageFilter, ImageFont

HERE = os.path.dirname(os.path.abspath(__file__))
ASSETS = os.path.join(os.path.dirname(HERE), 'assets')

NIGHT = (8, 18, 31)
DEEP_TEAL = (11, 59, 75)
MINT = (61, 245, 210)
SNOW = (246, 249, 252)
SOFT = (176, 205, 216)
GOLDEN_ANGLE = math.radians(137.50776405003785)

FONT_DIRS = [
    '/usr/share/fonts/truetype/dejavu',
    '/usr/share/fonts/dejavu',
    '/Library/Fonts',
    'C:/Windows/Fonts',
]


def find_font(names):
    for folder in FONT_DIRS:
        for name in names:
            path = os.path.join(folder, name)
            if os.path.exists(path):
                return path
    raise SystemExit('No usable font found. Install DejaVu Sans, or add its folder to FONT_DIRS.')


BOLD = find_font(['DejaVuSans-Bold.ttf', 'segoeuib.ttf', 'arialbd.ttf'])
REGULAR = find_font(['DejaVuSans.ttf', 'segoeui.ttf', 'arial.ttf'])


def gradient(width, height, top, bottom, diagonal=False):
    """A two-colour gradient, drawn with one line per row (or per anti-diagonal)."""
    img = Image.new('RGB', (width, height))
    draw = ImageDraw.Draw(img)
    if not diagonal:
        for y in range(height):
            t = y / max(1, height - 1)
            draw.line([(0, y), (width, y)], fill=tuple(int(top[i] + (bottom[i] - top[i]) * t) for i in range(3)))
        return img
    span = width + height
    for k in range(span):
        t = k / max(1, span - 1)
        colour = tuple(int(top[i] + (bottom[i] - top[i]) * t) for i in range(3))
        draw.line([(k, 0), (k - height, height)], fill=colour, width=2)
    return img


def dot_field(size, cx, cy, count, spacing, dot, strongest, weakest):
    """Sunflower dots that fade with distance from (cx, cy). Returns an RGBA layer."""
    layer = Image.new('RGBA', size, (0, 0, 0, 0))
    draw = ImageDraw.Draw(layer)
    reach = spacing * math.sqrt(count)
    for i in range(1, count + 1):
        radius = spacing * math.sqrt(i)
        angle = i * GOLDEN_ANGLE
        x = cx + radius * math.cos(angle)
        y = cy + radius * math.sin(angle)
        fade = 1.0 - radius / reach
        alpha = int(weakest + (strongest - weakest) * fade)
        draw.ellipse([x - dot, y - dot, x + dot, y + dot], fill=(255, 255, 255, alpha))
    return layer


def shadow_under(icon, offset, blur, alpha):
    """A soft dark shadow shaped like the icon's outline."""
    pad = blur * 3
    mask = Image.new('L', (icon.width + pad * 2, icon.height + pad * 2), 0)
    mask.paste(icon.split()[3], (pad, pad))
    mask = mask.filter(ImageFilter.GaussianBlur(blur))
    shade = Image.new('RGBA', mask.size, (0, 0, 0, 0))
    shade.putalpha(mask.point(lambda v: int(v * alpha / 255.0)))
    return shade, pad


def paste_icon(canvas, icon, left, top, shadow_blur, shadow_alpha, shadow_dy):
    shade, pad = shadow_under(icon, 0, shadow_blur, shadow_alpha)
    canvas.alpha_composite(shade, (left - pad, top - pad + shadow_dy))
    canvas.alpha_composite(icon, (left, top))


def text_width(font, text):
    box = font.getbbox(text)
    return box[2] - box[0]


def centered(draw, width, y, text, font, fill):
    draw.text(((width - text_width(font, text)) / 2.0 - font.getbbox(text)[0], y), text, font=font, fill=fill)


def load_icon(size):
    src = Image.open(os.path.join(ASSETS, 'officerescue-512.png')).convert('RGBA')
    return src.resize((size, size), Image.LANCZOS)


def make_wizard():
    """Left panel for the welcome and finish pages (164 x 314 at 100%, drawn at 200%)."""
    width, height, s = 328, 628, 3
    big = gradient(width * s, height * s, NIGHT, DEEP_TEAL).convert('RGBA')
    big.alpha_composite(dot_field(big.size, width * s / 2.0, 205 * s, 460, 12.5 * s, 2.1 * s, 80, 6))

    icon = load_icon(190 * s)
    paste_icon(big, icon, (width * s - icon.width) // 2, 62 * s, 14 * s, 150, 6 * s)

    draw = ImageDraw.Draw(big)
    centered(draw, width * s, 282 * s, 'OfficeRescue', ImageFont.truetype(BOLD, 37 * s), SNOW)
    tag = ImageFont.truetype(REGULAR, 27 * s)
    for i, line in enumerate(['Fix a stuck', 'Microsoft Office', 'install.']):
        centered(draw, width * s, (346 + i * 37) * s, line, tag, MINT)
    draw.rounded_rectangle([(width - 56) * s / 2.0, 478 * s, (width + 56) * s / 2.0, 481 * s], radius=2 * s, fill=MINT + (170,))
    small = ImageFont.truetype(REGULAR, 20 * s)
    for i, line in enumerate(['Diagnose. Clean. Install.', 'Always know it is', 'still going.']):
        centered(draw, width * s, (506 + i * 28) * s, line, small, SOFT)
    big.convert('RGB').resize((width, height), Image.LANCZOS).save(os.path.join(ASSETS, 'wizard.png'))


def make_wizard_small():
    load_icon(110).save(os.path.join(ASSETS, 'wizard-small.png'))


def make_splash():
    """Loading screen: 520 x 300 at 100%, drawn at 200%. The bottom strip stays empty: the program draws the
    status line and the moving bar there."""
    width, height, s = 1040, 600, 2
    big = gradient(width * s, height * s, NIGHT, DEEP_TEAL, diagonal=True).convert('RGBA')
    big.alpha_composite(dot_field(big.size, 215 * s, 270 * s, 1700, 15 * s, 2.6 * s, 70, 4))

    icon = load_icon(280 * s)
    paste_icon(big, icon, 70 * s, 110 * s, 16 * s, 150, 8 * s)

    draw = ImageDraw.Draw(big)
    left = 420 * s
    title = ImageFont.truetype(BOLD, 68 * s)
    draw.text((left - title.getbbox('O')[0], 150 * s), 'OfficeRescue', font=title, fill=SNOW)
    tag = ImageFont.truetype(REGULAR, 34 * s)
    for i, line in enumerate(['Fix a stuck Microsoft', 'Office install.']):
        draw.text((left - tag.getbbox(line)[0], (250 + i * 46) * s), line, font=tag, fill=MINT)
    sub = ImageFont.truetype(REGULAR, 25 * s)
    draw.text((left, 372 * s), 'Diagnose. Clean. Install.', font=sub, fill=SOFT)
    big.convert('RGB').resize((width, height), Image.LANCZOS).save(os.path.join(ASSETS, 'splash.png'))


if __name__ == '__main__':
    if len(sys.argv) > 1:
        ASSETS = os.path.abspath(sys.argv[1])
    make_wizard()
    make_wizard_small()
    make_splash()
    print('Wrote wizard.png, wizard-small.png and splash.png into', ASSETS)
