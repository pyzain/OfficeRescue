#!/usr/bin/env python3
"""Generates every OfficeRescue brand asset from a few numbers.

    python tools/make_icon.py            (writes into ./assets)

The picture is computed, not drawn by hand:
  * a lifebuoy ring cut into equal sectors with a fixed gap,
  * a sunflower (phyllotaxis) dot field: dot i sits at radius c*sqrt(i) and angle i*137.508 deg,
  * a synthetic ECG trace: a sum of five Gaussian waves (P, Q, R, S, T) sampled along x.
Outputs: SVG (full and small-size variants), PNGs, a multi-size ICO and a GitHub social preview.
Needs: Python 3.9+, Pillow, and the rsvg-convert tool from librsvg (apt install librsvg2-bin).
"""
import io
import math
import os
import subprocess
import sys

from PIL import Image

SIZE = 1024
CX = CY = SIZE / 2.0
GOLDEN_ANGLE = math.radians(137.50776405003785)

# palette
NAVY_DEEP = '#0A1A30'
NAVY = '#102542'
TEAL = '#0E5A6E'
CORAL = '#FF5B4A'
SNOW = '#F6F9FC'
MINT = '#3DF5D2'


def polar(radius, degrees):
    """Degrees clockwise from 12 o'clock."""
    a = math.radians(degrees - 90.0)
    return CX + radius * math.cos(a), CY + radius * math.sin(a)


def sector(r_out, r_in, a0, a1):
    x0, y0 = polar(r_out, a0)
    x1, y1 = polar(r_out, a1)
    x2, y2 = polar(r_in, a1)
    x3, y3 = polar(r_in, a0)
    large = 1 if (a1 - a0) > 180 else 0
    return ('M{:.2f},{:.2f} A{:.2f},{:.2f} 0 {},1 {:.2f},{:.2f} L{:.2f},{:.2f} '
            'A{:.2f},{:.2f} 0 {},0 {:.2f},{:.2f} Z').format(
        x0, y0, r_out, r_out, large, x1, y1, x2, y2, r_in, r_in, large, x3, y3)


def ring(r_out, r_in, parts, gap):
    out = []
    step = 360.0 / parts
    for i in range(parts):
        a0 = i * step + gap / 2.0
        a1 = (i + 1) * step - gap / 2.0
        colour = CORAL if i % 2 == 0 else SNOW
        out.append('<path d="{}" fill="{}"/>'.format(sector(r_out, r_in, a0, a1), colour))
    return '\n    '.join(out)


def phyllotaxis(count, reach, cx=CX, cy=CY, r_min=2.2, r_span=6.0, o_min=0.05, o_span=0.30):
    c = reach / math.sqrt(count)
    dots = []
    for i in range(1, count + 1):
        r = c * math.sqrt(i)
        a = i * GOLDEN_ANGLE
        x = cx + r * math.cos(a)
        y = cy + r * math.sin(a)
        t = r / reach
        radius = r_min + r_span * t
        opacity = o_min + o_span * t * (1.0 - 0.35 * t)
        dots.append('<circle cx="{:.1f}" cy="{:.1f}" r="{:.1f}" fill="#FFFFFF" fill-opacity="{:.3f}"/>'.format(x, y, radius, opacity))
    return '\n    '.join(dots)


# (centre as a fraction of the width, width, height in px; negative = downwards)
WAVES = [(0.215, 0.030, 34.0), (0.395, 0.008, -34.0), (0.440, 0.0125, 262.0), (0.487, 0.0125, -222.0), (0.655, 0.045, 74.0)]


def ecg(x_left, x_right, baseline, scale=1.0, samples=360):
    pts = []
    for k in range(samples + 1):
        f = k / float(samples)
        y = baseline
        for centre, sigma, height in WAVES:
            y -= scale * height * math.exp(-((f - centre) / sigma) ** 2)
        pts.append('{:.1f},{:.1f}'.format(x_left + f * (x_right - x_left), y))
    return 'M' + ' L'.join(pts)


def spike_tip(x_left, x_right, baseline, scale=1.0):
    centre, _, height = WAVES[2]
    return x_left + centre * (x_right - x_left), baseline - scale * height


def full_svg():
    path = ecg(64, SIZE - 64, CY)
    tx, ty = spike_tip(64, SIZE - 64, CY)
    return '''<svg xmlns="http://www.w3.org/2000/svg" width="{s}" height="{s}" viewBox="0 0 {s} {s}">
  <title>OfficeRescue</title>
  <defs>
    <linearGradient id="bg" x1="0" y1="0" x2="1" y2="1">
      <stop offset="0" stop-color="{navy}"/>
      <stop offset="1" stop-color="{teal}"/>
    </linearGradient>
    <radialGradient id="vignette" cx="0.5" cy="0.5" r="0.75">
      <stop offset="0.55" stop-color="#000" stop-opacity="0"/>
      <stop offset="1" stop-color="#000" stop-opacity="0.35"/>
    </radialGradient>
    <filter id="shadow" x="-20%" y="-20%" width="140%" height="150%">
      <feGaussianBlur in="SourceAlpha" stdDeviation="16"/>
      <feOffset dy="18" result="b"/>
      <feFlood flood-color="#000" flood-opacity="0.40"/>
      <feComposite in2="b" operator="in"/>
      <feMerge><feMergeNode/><feMergeNode in="SourceGraphic"/></feMerge>
    </filter>
    <filter id="glow" x="-10%" y="-30%" width="120%" height="160%">
      <feGaussianBlur stdDeviation="14"/>
    </filter>
    <clipPath id="tile"><rect width="{s}" height="{s}" rx="224"/></clipPath>
  </defs>
  <g clip-path="url(#tile)">
    <rect width="{s}" height="{s}" fill="url(#bg)"/>
    {dots}
    <rect width="{s}" height="{s}" fill="url(#vignette)"/>
    <g filter="url(#shadow)">
    {ring}
    </g>
    <circle cx="{cx}" cy="{cy}" r="299" fill="none" stroke="{deep}" stroke-opacity="0.35" stroke-width="5"/>
    <circle cx="{cx}" cy="{cy}" r="166" fill="none" stroke="{deep}" stroke-opacity="0.35" stroke-width="5"/>
    <path d="{ecg}" fill="none" stroke="{mint}" stroke-opacity="0.65" stroke-width="46" stroke-linecap="round" stroke-linejoin="round" filter="url(#glow)"/>
    <path d="{ecg}" fill="none" stroke="{deep}" stroke-width="58" stroke-linecap="round" stroke-linejoin="round"/>
    <path d="{ecg}" fill="none" stroke="{mint}" stroke-width="30" stroke-linecap="round" stroke-linejoin="round"/>
    <circle cx="{tx:.1f}" cy="{ty:.1f}" r="34" fill="{deep}"/>
    <circle cx="{tx:.1f}" cy="{ty:.1f}" r="21" fill="#FFFFFF"/>
  </g>
</svg>
'''.format(s=SIZE, cx=CX, cy=CY, navy=NAVY, teal=TEAL, deep=NAVY_DEEP, mint=MINT,
           dots=phyllotaxis(430, 560), ring=ring(300, 168, 8, 3.0),
           ecg=path, tx=tx, ty=ty)


def small_svg():
    """For 16-48 px: fewer, bigger shapes, no texture."""
    path = ecg(90, SIZE - 90, CY, scale=0.95, samples=120)
    tx, ty = spike_tip(90, SIZE - 90, CY, scale=0.95)
    return '''<svg xmlns="http://www.w3.org/2000/svg" width="{s}" height="{s}" viewBox="0 0 {s} {s}">
  <defs>
    <linearGradient id="bg" x1="0" y1="0" x2="1" y2="1">
      <stop offset="0" stop-color="{navy}"/>
      <stop offset="1" stop-color="{teal}"/>
    </linearGradient>
    <clipPath id="tile"><rect width="{s}" height="{s}" rx="200"/></clipPath>
  </defs>
  <g clip-path="url(#tile)">
    <rect width="{s}" height="{s}" fill="url(#bg)"/>
    {ring}
    <path d="{ecg}" fill="none" stroke="{deep}" stroke-width="110" stroke-linecap="round" stroke-linejoin="round"/>
    <path d="{ecg}" fill="none" stroke="{mint}" stroke-width="62" stroke-linecap="round" stroke-linejoin="round"/>
    <circle cx="{tx:.1f}" cy="{ty:.1f}" r="52" fill="#FFFFFF" stroke="{deep}" stroke-width="22"/>
  </g>
</svg>
'''.format(s=SIZE, navy=NAVY, teal=TEAL, deep=NAVY_DEEP, mint=MINT,
           ring=ring(372, 200, 4, 5.0), ecg=path, tx=tx, ty=ty)


def rsvg(svg_text, px_w, px_h=None):
    if px_h is None:
        px_h = px_w
    proc = subprocess.run(['rsvg-convert', '-w', str(px_w), '-h', str(px_h), '-f', 'png'],
                          input=svg_text.encode('utf-8'), stdout=subprocess.PIPE, stderr=subprocess.PIPE, check=True)
    return Image.open(io.BytesIO(proc.stdout)).convert('RGBA')


def social_svg(logo_png_b64):
    dots = phyllotaxis(700, 900, cx=980, cy=240, r_min=1.2, r_span=2.6, o_min=0.04, o_span=0.20)
    return '''<svg xmlns="http://www.w3.org/2000/svg" width="1280" height="640" viewBox="0 0 1280 640">
  <defs>
    <linearGradient id="bg" x1="0" y1="0" x2="1" y2="1">
      <stop offset="0" stop-color="#08121F"/><stop offset="1" stop-color="#0B3B4B"/>
    </linearGradient>
  </defs>
  <rect width="1280" height="640" fill="url(#bg)"/>
  {dots}
  <image x="90" y="128" width="384" height="384" href="data:image/png;base64,{logo}"/>
  <g font-family="DejaVu Sans, Segoe UI, Arial, sans-serif" fill="#FFFFFF">
    <text x="540" y="286" font-size="88" font-weight="700">OfficeRescue</text>
    <text x="544" y="346" font-size="34" fill="{mint}">Fix a stuck Microsoft Office install.</text>
    <text x="544" y="402" font-size="27" fill="#D6E4F0">Diagnose. Clean. Install. Always know it is still going.</text>
    <text x="544" y="462" font-size="22" fill="#9FB6CC">PowerShell 5.1  |  object-oriented  |  window + CLI  |  MIT</text>
  </g>
</svg>
'''.format(mint=MINT, logo=logo_png_b64, dots=dots)


def main():
    here = os.path.dirname(os.path.abspath(__file__))
    out = os.path.join(os.path.dirname(here), 'assets')
    if len(sys.argv) > 1:
        out = sys.argv[1]
    os.makedirs(out, exist_ok=True)

    full = full_svg()
    small = small_svg()
    with open(os.path.join(out, 'officerescue.svg'), 'w', encoding='utf-8', newline='\n') as f:
        f.write(full)
    with open(os.path.join(out, 'officerescue-small.svg'), 'w', encoding='utf-8', newline='\n') as f:
        f.write(small)

    sizes = [16, 24, 32, 48, 64, 128, 256]
    frames = {}
    for s in sizes:
        frames[s] = rsvg(small if s <= 48 else full, s)
    rsvg(full, 512).save(os.path.join(out, 'officerescue-512.png'), format='PNG')
    p256 = frames[256]
    p256.save(os.path.join(out, 'officerescue-256.png'), format='PNG')
    # ICO written by hand: every entry holds a PNG (Vista and newer read this), so each size keeps its own artwork.
    blobs = []
    for s in sizes:
        buf = io.BytesIO()
        frames[s].save(buf, format='PNG', optimize=True)
        blobs.append((s, buf.getvalue()))
    header = bytes([0, 0, 1, 0]) + len(blobs).to_bytes(2, 'little')
    offset = 6 + 16 * len(blobs)
    entries = b''
    body = b''
    for s, data in blobs:
        dim = 0 if s >= 256 else s
        entries += bytes([dim, dim, 0, 0]) + (1).to_bytes(2, 'little') + (32).to_bytes(2, 'little')
        entries += len(data).to_bytes(4, 'little') + offset.to_bytes(4, 'little')
        offset += len(data)
        body += data
    with open(os.path.join(out, 'officerescue.ico'), 'wb') as f:
        f.write(header + entries + body)

    # small embedded PNG for the script: 192 px keeps the single-file script light and still sharp at 200 percent scaling
    emb = rsvg(full, 192)
    buf = io.BytesIO()
    emb.quantize(colors=160, method=Image.Quantize.FASTOCTREE, dither=Image.Dither.NONE).save(buf, format='PNG', optimize=True)
    with open(os.path.join(out, 'officerescue-embed.png'), 'wb') as f:
        f.write(buf.getvalue())

    import base64
    logo64 = base64.b64encode(open(os.path.join(out, 'officerescue-512.png'), 'rb').read()).decode('ascii')
    banner = rsvg(social_svg(logo64), 1280, 640)
    banner.convert('RGB').save(os.path.join(out, 'social-preview.png'), format='PNG', optimize=True)
    print('wrote assets to', out)
    for name in sorted(os.listdir(out)):
        print('  {:28s} {:>8d} bytes'.format(name, os.path.getsize(os.path.join(out, name))))


if __name__ == '__main__':
    main()
