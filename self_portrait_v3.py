"""Self-portrait, take three: rim-lit profile, correct proportions.

Chaikin subdivision smooths the outline without the overshoot a Catmull-Rom
spline produced. Front edge and back of the skull are authored separately and
then joined, so the head can be reasoned about like a real skull.
"""
from __future__ import annotations

import os

import math

import numpy as np
from PIL import Image, ImageDraw, ImageFilter, ImageFont

W, H = 1600, 2000
SS = 2
CW, CH = W * SS, H * SS

RIM = (255, 224, 190)
DARK = (3, 4, 7)
FILL = (17, 21, 28)


def s(v):
    return v * SS


def chaikin(pts, iterations=3, closed=False):
    """Corner-cutting subdivision: smooth, and it never overshoots."""
    P = [np.array(p, dtype=np.float64) for p in pts]
    for _ in range(iterations):
        new = []
        n = len(P)
        last = n if closed else n - 1
        for i in range(last):
            p, q = P[i], P[(i + 1) % n]
            new.append(0.75 * p + 0.25 * q)
            new.append(0.25 * p + 0.75 * q)
        if not closed:
            new.insert(0, P[0])
            new.append(P[-1])
        P = new
    return P


def scaled(pts):
    return [(s(p[0]), s(p[1])) for p in pts]


# ---------------------------------------------------------------- geometry
# head: crown y=250, chin y=900, front x~455, back of skull x~1070
front = [
    (700, 242),    # crown
    (566, 300),
    (516, 392),    # forehead
    (500, 470),    # brow ridge
    (516, 506),    # brow notch
    (492, 540),    # bridge of the nose
    (455, 592),
    (418, 636),    # nose tip
    (446, 660),    # underside of the tip
    (486, 672),    # nostril base
    (492, 700),    # philtrum
    (476, 722),    # upper lip
    (496, 740),    # mouth
    (478, 762),    # lower lip
    (490, 788),
    (480, 812),    # chin
    (498, 850),
    (548, 900),    # jaw
    (606, 952),
    (650, 1006),   # jaw angle
    (664, 1064),   # throat
    (660, 1140),
    (644, 1210),
    (560, 1300),
    (440, 1400),
    (380, 1520),
    (360, 1700),
]

back = [
    (1290, 1700),
    (1276, 1520),
    (1216, 1400),
    (1090, 1300),
    (1000, 1180),
    (966, 1060),   # nape
    (1000, 940),
    (1042, 820),
    (1056, 700),
    (1050, 590),
    (1024, 470),
    (966, 360),
    (880, 282),
    (800, 248),
]

silhouette = scaled(chaikin(front + back, 3, closed=True))

# ---------------------------------------------------------------- ground
yy, xx = np.mgrid[0:CH, 0:CW].astype(np.float32)
t = (yy / CH)[:, :, None]
base = np.array([9, 11, 16], dtype=np.float32) * (1 - t) + np.array(DARK, dtype=np.float32) * t
base = np.broadcast_to(base, (CH, CW, 3)).astype(np.float32)

d = np.sqrt(((xx - CW * 0.26) / (CW * 0.68)) ** 2 + ((yy - CH * 0.34) / (CH * 0.56)) ** 2)
pool = np.clip(1 - d, 0, 1) ** 2.2
for i in range(3):
    base[:, :, i] += np.array(RIM)[i] * pool * 0.05

img = Image.fromarray(np.clip(base, 0, 255).astype(np.uint8), "RGB").convert("RGBA")

sil = Image.new("RGBA", (CW, CH), (0, 0, 0, 0))
ImageDraw.Draw(sil).polygon(silhouette, fill=FILL + (255,))
img = Image.alpha_composite(img, sil)

# ---------------------------------------------------------------- light
# The rim is stroke on the *actual* outline, not a re-smoothed subset, so it
# can never drift off the silhouette. Brightness follows how far each edge
# faces the light, which enters from the left.
outline = chaikin(front + back, 3, closed=True)
outline = [np.array(p) for p in outline]

area = 0.0
for i in range(len(outline)):
    p, q = outline[i], outline[(i + 1) % len(outline)]
    area += p[0] * q[1] - q[0] * p[1]
sign = 1.0 if area > 0 else -1.0

light = Image.new("RGBA", (CW, CH), (0, 0, 0, 0))
ld = ImageDraw.Draw(light)
for i in range(len(outline)):
    p, q = outline[i], outline[(i + 1) % len(outline)]
    dx, dy = q[0] - p[0], q[1] - p[1]
    length = math.hypot(dx, dy) or 1.0
    nx, ny = sign * dy / length, -sign * dx / length
    lit = max(0.0, -nx) ** 1.6
    if lit < 0.02:
        continue
    a = int(255 * min(1.0, lit * 1.15))
    ld.line([(s(p[0]), s(p[1])), (s(q[0]), s(q[1]))],
            fill=RIM + (a,), width=int(s(3.6)))

for radius in (s(54), s(18)):
    img = Image.alpha_composite(img, light.filter(ImageFilter.GaussianBlur(radius)))
img = Image.alpha_composite(img, light)

# a weak inner edge where the light wraps around the form
inner = Image.new("RGBA", (CW, CH), (0, 0, 0, 0))
idraw = ImageDraw.Draw(inner)
for i in range(len(outline)):
    p, q = outline[i], outline[(i + 1) % len(outline)]
    dx, dy = q[0] - p[0], q[1] - p[1]
    length = math.hypot(dx, dy) or 1.0
    nx, ny = sign * dy / length, -sign * dx / length
    lit = max(0.0, -nx) ** 2.0
    if lit < 0.15:
        continue
    off = 14.0
    idraw.line([(s(p[0] - nx * off), s(p[1] - ny * off)),
                (s(q[0] - nx * off), s(q[1] - ny * off))],
               fill=RIM + (int(40 * lit),), width=int(s(2.2)))
img = Image.alpha_composite(img, inner.filter(ImageFilter.GaussianBlur(s(3))))

# ---------------------------------------------------------------- type
def load_font(names, size):
    for name in names:
        path = os.path.join(r"C:\Windows\Fonts", name)
        if os.path.exists(path):
            try:
                return ImageFont.truetype(path, size)
            except OSError:
                pass
    return ImageFont.load_default(size)


draw = ImageDraw.Draw(img)
f_title = load_font(["bahnschrift.ttf", "segoeuil.ttf"], s(42))
f_meta = load_font(["consola.ttf"], s(23))


def tracked(x, y, text, fnt, fill, spacing):
    for ch in text:
        draw.text((x, y), ch, font=fnt, fill=fill)
        x += draw.textlength(ch, font=fnt) + spacing


tracked(s(108), s(178), "SELF-PORTRAIT", f_title, (206, 197, 186), s(13))
draw.line([(s(108), s(250)), (s(108) + s(300), s(250))], fill=(64, 58, 52), width=int(s(2)))
draw.text((s(108), s(276)), "fig. 1  /  profile, lit from the left",
          font=f_meta, fill=(102, 96, 90))
draw.text((s(108), s(316)), "python  璺? no image model", font=f_meta, fill=(78, 74, 70))

# ---------------------------------------------------------------- finish
arr = np.asarray(img.convert("RGB")).astype(np.float32)
rng = np.random.default_rng(11)
arr += rng.normal(0, 1.9, arr.shape)
vig = np.clip(1.18 - 0.45 * np.sqrt(((xx - CW * .46) / (CW * .66)) ** 2
                                   + ((yy - CH * .48) / (CH * .66)) ** 2), 0.30, 1.0)
arr *= vig[:, :, None]

out = Image.fromarray(np.clip(arr, 0, 255).astype(np.uint8), "RGB")
out = out.resize((W, H), Image.LANCZOS)

here = os.path.dirname(os.path.abspath(__file__))
out.save(os.path.join(here, "self_portrait_v3.png"))
print("saved self_portrait_v3.png", out.size)


