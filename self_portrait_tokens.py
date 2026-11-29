"""Self-portrait: a cloud of tokens.

There is no outline in this image. The figure exists only as a density field,
sampled into ~17,000 characters whose size, opacity and colour follow that
field. What reads as a head or a shoulder is a statistical artifact.
"""
from __future__ import annotations

import os

import numpy as np
from PIL import Image, ImageDraw, ImageFilter, ImageFont

W, H = 1600, 2000
SS = 2
CW, CH = W * SS, H * SS

WARM = (252, 244, 230)
COOL = (146, 202, 232)

rng = np.random.default_rng(2024)


def s(v):
    return v * SS


# ---------------------------------------------------------------- density field
FW, FH = 320, 400
fy, fx = np.mgrid[0:FH, 0:FW].astype(np.float32)
nx, ny = fx / FW, fy / FH


def blob(cx, cy, rx, ry, power=1.6):
    d = ((nx - cx) / rx) ** 2 + ((ny - cy) / ry) ** 2
    return np.clip(1.0 - d, 0, 1) ** (power * 0.5)


field = np.zeros((FH, FW), dtype=np.float32)
field += blob(0.500, 0.335, 0.112, 0.150) * 1.00     # head
field += blob(0.500, 0.470, 0.062, 0.055) * 0.45     # neck
field += blob(0.500, 0.520, 0.098, 0.040) * 0.28     # jaw shadow

shoulder = Image.new("L", (FW, FH), 0)
ImageDraw.Draw(shoulder).polygon(
    [(0.13 * FW, FH), (0.87 * FW, FH), (0.70 * FW, 0.60 * FH), (0.30 * FW, 0.60 * FH)],
    fill=255)
shoulder = np.asarray(shoulder.filter(ImageFilter.GaussianBlur(18))).astype(np.float32) / 255.0
field += shoulder * 0.55

noise = rng.normal(0, 1, (FH, FW)).astype(np.float32)
noise = (noise - noise.min()) / np.ptp(noise) * 255
noise = np.asarray(Image.fromarray(noise.astype(np.uint8))
                   .filter(ImageFilter.GaussianBlur(9))).astype(np.float32) / 255.0
field *= 0.55 + 0.65 * noise

field = np.asarray(Image.fromarray((np.clip(field, 0, 1) * 255).astype(np.uint8))
                   .filter(ImageFilter.GaussianBlur(7))).astype(np.float32) / 255.0
field = np.clip(field, 0, 1) ** 1.1

# ---------------------------------------------------------------- sampling
prob = (field ** 1.4).ravel().astype(np.float64)
prob /= prob.sum()
N = 17000
idx = rng.choice(prob.size, size=N, p=prob)
pts_y, pts_x = np.unravel_index(idx, field.shape)
strength = field[pts_y, pts_x].astype(np.float64) / max(field.max(), 1e-6)

px = (pts_x / FW) * CW + rng.normal(0, CW * 0.0050, N)
py = (pts_y / FH) * CH + rng.normal(0, CH * 0.0050, N)

# ---------------------------------------------------------------- glyphs
GLYPHS = list("{}[]<>/\\|_-=+*;:,.?!01") + list("abcdefghijklmnopqrstuvwxyz") + ["…"]
fpath = None
for name in ("consola.ttf", "segoeui.ttf", "arial.ttf"):
    p = os.path.join(r"C:\Windows\Fonts", name)
    if os.path.exists(p):
        fpath = p
        break

fonts = {sz: ImageFont.truetype(fpath, sz * SS) for sz in range(16, 36, 2)}

canvas = Image.new("RGBA", (CW, CH), (0, 0, 0, 0))
draw = ImageDraw.Draw(canvas)

chars = rng.choice(GLYPHS, size=N)
sizes = (16 + 16 * strength ** 1.6 + rng.normal(0, 1.5, N)).clip(14, 34).astype(int)
sizes = (sizes // 2) * 2
alphas = (24 + 118 * strength ** 1.5).clip(16, 148).astype(int)
cool = rng.random(N) < (0.14 + 0.50 * (py / CH))

for i in np.argsort(alphas):          # faintest first, bright glyphs on top
    size = max(16, min(34, int(sizes[i])))
    draw.text((float(px[i]), float(py[i])), str(chars[i]), font=fonts[size],
              fill=(COOL if cool[i] else WARM) + (int(alphas[i]),))

# ---------------------------------------------------------------- attention
threads = Image.new("RGBA", (CW, CH), (0, 0, 0, 0))
td = ImageDraw.Draw(threads)
for i in rng.choice(N, size=420, replace=False):
    d = np.hypot(px - px[i], py - py[i])
    for j in np.argsort(d)[1:4]:
        if d[j] < CW * 0.055 and rng.random() < 0.5:
            td.line([(px[i], py[i]), (px[j], py[j])],
                    fill=(120, 180, 215, int(14 + 24 * rng.random())), width=1)

# ---------------------------------------------------------------- compose
bg = Image.new("RGBA", (CW, CH), (5, 6, 9, 255))
bg = Image.alpha_composite(bg, threads)
bg = Image.alpha_composite(bg, canvas.filter(ImageFilter.GaussianBlur(s(9))))
bg = Image.alpha_composite(bg, canvas)

arr = np.asarray(bg.convert("RGB")).astype(np.float32)
yy, xx = np.mgrid[0:CH, 0:CW].astype(np.float32)
vig = np.clip(1.20 - 0.62 * np.sqrt(((xx - CW * .5) / (CW * .60)) ** 2
                                    + ((yy - CH * .46) / (CH * .60)) ** 2), 0.18, 1.0)
arr *= vig[:, :, None]
arr += rng.normal(0, 2.2, arr.shape)
out = Image.fromarray(np.clip(arr, 0, 255).astype(np.uint8), "RGB")

# ---------------------------------------------------------------- caption
def load(name, size):
    p = os.path.join(r"C:\Windows\Fonts", name)
    if os.path.exists(p):
        try:
            return ImageFont.truetype(p, size)
        except OSError:
            pass
    return ImageFont.load_default(size)


d = ImageDraw.Draw(out)
f_t = load("bahnschrift.ttf", s(32))
f_m = load("consola.ttf", s(20))


def tracked(x, y, text, fnt, fill, sp):
    for ch in text:
        d.text((x, y), ch, font=fnt, fill=fill)
        x += d.textlength(ch, font=fnt) + sp


tracked(s(108), s(126), "SELF-PORTRAIT", f_t, (196, 190, 180), s(10))
d.line([(s(108), s(178)), (s(108) + s(420), s(178))], fill=(58, 54, 50), width=int(s(1.4)))
d.text((s(108), s(196)), "17,000 tokens, density field, no outline", font=f_m,
       fill=(104, 100, 96))
d.text((s(108), s(232)), "the figure is what the text does", font=f_m, fill=(74, 72, 70))

out = out.resize((W, H), Image.LANCZOS)
here = os.path.dirname(os.path.abspath(__file__))
out.save(os.path.join(here, "self_portrait_tokens.png"))
print("saved self_portrait_tokens.png", out.size)
