"""Genera logo, favicon, avatar e social preview di BrickPrice (Pillow, nessun file esterno)."""
import os
import sys
from PIL import Image, ImageDraw, ImageFilter, ImageFont

ROOT = sys.argv[1]
SITE = os.path.join(ROOT, "site")
BRAND = os.path.join(ROOT, "brand")
os.makedirs(SITE, exist_ok=True)
os.makedirs(BRAND, exist_ok=True)

NAVY, NAVY2, BLUE, YELLOW, WHITE = (11, 27, 58), (18, 40, 90), (47, 107, 255), (255, 201, 40), (255, 255, 255)
MUTED = (183, 195, 224)
SS = 4  # supersampling


def font(size, bold=True):
    for p in ("/usr/share/fonts/truetype/liberation2/LiberationSans-Bold.ttf",
              "/usr/share/fonts/truetype/liberation/LiberationSans-Bold.ttf",
              "/usr/share/fonts/truetype/dejavu/DejaVuSans-Bold.ttf") if bold else (
              "/usr/share/fonts/truetype/liberation2/LiberationSans-Regular.ttf",
              "/usr/share/fonts/truetype/dejavu/DejaVuSans.ttf"):
        if os.path.exists(p):
            return ImageFont.truetype(p, size)
    return ImageFont.load_default()


def gradient(w, h, a=NAVY, b=NAVY2):
    img = Image.new("RGB", (w, h), a)
    px = img.load()
    for y in range(h):
        for x in range(w):
            t = (x / w * 0.4 + y / h * 0.6)
            px[x, y] = tuple(int(a[i] + (b[i] - a[i]) * t) for i in range(3))
    return img


def shade(c, f):
    return tuple(max(0, int(v * f)) for v in c)


def brick(d, x, y, w, h, color, r):
    """Mattoncino con due bottoncini; (x, y) = angolo in basso a sinistra del corpo."""
    stud_w, stud_h = w * 0.27, h * 0 + w * 0.17
    top = y - h
    for sx in (x + w * 0.16, x + w - w * 0.16 - stud_w):
        d.rounded_rectangle([sx, top - stud_h, sx + stud_w, top + r], radius=r * 0.6, fill=color)
    d.rounded_rectangle([x, top, x + w, y], radius=r, fill=color)
    sh = w * 0.17  # fascia scura alla base, sempre piu' alta del raggio
    d.rounded_rectangle([x, y - sh, x + w, y], radius=r, fill=shade(color, 0.85))
    d.rectangle([x, y - sh, x + w, y - sh + r], fill=shade(color, 0.85))


def mark(d, cx, base_y, unit):
    """I tre mattoncini (giallo, blu, bianco) a scalini, centrati su cx."""
    w, gap, r = unit, unit * 0.14, unit * 0.14
    heights = (unit * 0.68, unit * 0.95, unit * 1.23)
    colors = (YELLOW, BLUE, WHITE)
    total = 3 * w + 2 * gap
    x = cx - total / 2
    for h, c in zip(heights, colors):
        brick(d, x, base_y, w, h, c, r)
        x += w + gap


def square_icon(size, rounded=True, bg=True, scale=0.22):
    S = size * SS
    img = Image.new("RGBA", (S, S), (0, 0, 0, 0))
    if bg:
        g = gradient(S // 8, S // 8).resize((S, S)).convert("RGBA")
        maskimg = Image.new("L", (S, S), 0)
        ImageDraw.Draw(maskimg).rounded_rectangle([0, 0, S - 1, S - 1], radius=S * 0.22 if rounded else 0, fill=255)
        img.paste(g, (0, 0), maskimg)
    d = ImageDraw.Draw(img)
    unit = S * scale
    mark(d, S / 2, S * 0.5 + unit * 0.62, unit)
    return img.resize((size, size), Image.LANCZOS)


# Avatar dell'organizzazione: quadrato pieno (GitHub lo arrotonda da solo)
square_icon(1000, rounded=False, scale=0.17).save(os.path.join(BRAND, "avatar-org-1000.png"))
# Favicon e icone del sito
square_icon(512).save(os.path.join(SITE, "icon-512.png"))
square_icon(180, rounded=False).convert("RGB").save(os.path.join(SITE, "apple-touch-icon.png"))
square_icon(256, scale=0.25).save(os.path.join(SITE, "favicon.ico"), sizes=[(16, 16), (32, 32), (48, 48), (64, 64)])

# Social preview del repository (1280x640, consigliata da GitHub)
W, H = 1280 * 2, 640 * 2
img = gradient(W // 8, H // 8).resize((W, H)).convert("RGBA")
glow = Image.new("RGBA", (W, H), (0, 0, 0, 0))
ImageDraw.Draw(glow).ellipse([W * 0.55, -H * 0.6, W * 1.3, H * 0.7], fill=(47, 107, 255, 60))
img = Image.alpha_composite(img, glow.filter(ImageFilter.GaussianBlur(H * 0.12)))
d = ImageDraw.Draw(img)
mark(d, W * 0.2, H * 0.62, H * 0.16)
f_title, f_tag, f_small = font(int(H * 0.17)), font(int(H * 0.055), bold=False), font(int(H * 0.032), bold=False)
tx, ty = W * 0.37, H * 0.3
d.text((tx, ty), "Brick", font=f_title, fill=WHITE)
d.text((tx + d.textlength("Brick", font=f_title), ty), "Price", font=f_title, fill=YELLOW)
d.text((tx + 6, ty + H * 0.22), "Catalogo, prezzi e valore delle minifigure", font=f_tag, fill=MUTED)
d.text((tx + 6, ty + H * 0.30), "Gratis, senza registrazione", font=f_tag, fill=MUTED)
d.text((W * 0.06, H * 0.9), "LEGO® è un marchio del LEGO Group, che non sponsorizza né approva questo progetto.",
       font=f_small, fill=(140, 155, 190))
img.convert("RGB").resize((1280, 640), Image.LANCZOS).save(os.path.join(BRAND, "social-preview-1280x640.png"))

# Favicon SVG (nitido a ogni dimensione, usato dai browser moderni)
svg = """<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 64 64">
  <defs><linearGradient id="g" x1="0" y1="0" x2="1" y2="1">
    <stop offset="0" stop-color="#0b1b3a"/><stop offset="1" stop-color="#12285a"/></linearGradient></defs>
  <rect width="64" height="64" rx="14" fill="url(#g)"/>
  <g transform="translate(-1.3 5.6)">
    <rect x="12.5" y="23.8" width="3.8" height="4" rx="1" fill="#ffc928"/>
    <rect x="18.2" y="23.8" width="3.8" height="4" rx="1" fill="#ffc928"/>
    <rect x="10.3" y="26.2" width="14" height="13.9" rx="2" fill="#ffc928"/>
    <rect x="10.3" y="38" width="14" height="2.1" rx="1" fill="#d9ab22"/>

    <rect x="28.5" y="18.3" width="3.8" height="4" rx="1" fill="#2f6bff"/>
    <rect x="34.2" y="18.3" width="3.8" height="4" rx="1" fill="#2f6bff"/>
    <rect x="26.3" y="20.6" width="14" height="19.5" rx="2" fill="#2f6bff"/>
    <rect x="26.3" y="38" width="14" height="2.1" rx="1" fill="#285bd9"/>

    <rect x="44.5" y="12.6" width="3.8" height="4" rx="1" fill="#ffffff"/>
    <rect x="50.2" y="12.6" width="3.8" height="4" rx="1" fill="#ffffff"/>
    <rect x="42.3" y="14.9" width="14" height="25.2" rx="2" fill="#ffffff"/>
    <rect x="42.3" y="38" width="14" height="2.1" rx="1" fill="#d9d9d9"/>
  </g>
</svg>
"""
with open(os.path.join(SITE, "favicon.svg"), "w", encoding="utf-8") as fh:
    fh.write(svg)
print("ok")
