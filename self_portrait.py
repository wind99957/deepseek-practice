"""Self-portrait, drawn with code.

No image model involved: every pixel is generated here with Pillow + numpy.
Render is done at 2x and downsampled for clean edges.
"""
from __future__ import annotations

import math
import os

import numpy as np
from PIL import Image, ImageChops, ImageDraw, ImageFilter, ImageFont

# ---------------------------------------------------------------- setup
W, H = 1600, 2000
SS = 2                      # supersampling factor
CW, CH = W * SS, H * SS     # canvas size actually drawn on


def s(v: float) -> float:
    """Scale a coordinate from 1600x2000 design space to the canvas."""
    return v * SS


ACCENT = (103, 232, 249)     # cyan
ACCENT_DIM = (56, 148, 178)
INK = (150, 176, 200)
INK_DIM = (78, 104, 130)
BEZEL = (19, 28, 43)
BEZEL_EDGE = (46, 66, 92)
SCREEN_TOP = (13, 26, 44)
SCREEN_BOT = (7, 13, 24)
BODY = (13, 22, 36)
BODY_EDGE = (36, 56, 80)


def font(name: str, size: float, index: int = 0) -> ImageFont.FreeTypeFont:
    for candidate in (name, "segoeui.ttf", "arial.ttf"):
        path = candidate if os.path.isabs(candidate) else os.path.join(
            r"C:\Windows\Fonts", candidate)
        if os.path.exists(path):
            try:
                return ImageFont.truetype(path, size, index=index)
            except OSError:
                continue
    return ImageFont.load_default(size)


# ---------------------------------------------------------------- background
yy, xx = np.mgrid[0:CH, 0:CW].astype(np.float32)
t = (yy / CH)[:, :, None]
top_bg = np.array([9, 13, 21], dtype=np.float32)
bot_bg = np.array([3, 5, 9], dtype=np.float32)
base = top_bg * (1 - t) + bot_bg * t
base = np.broadcast_to(base, (CH, CW, 3)).astype(np.float32)

# soft halo behind the head
hc_x, hc_y = CW * 0.5, CH * 0.40
dist = np.sqrt(((xx - hc_x) / (CW * 0.62)) ** 2 + ((yy - hc_y) / (CH * 0.48)) ** 2)
halo = np.clip(1.0 - dist, 0.0, 1.0) ** 2.2
for i in range(3):
    base[:, :, i] += np.array(ACCENT)[i] * halo * 0.16

bg = Image.fromarray(np.clip(base, 0, 255).astype(np.uint8), "RGB").convert("RGBA")
draw = ImageDraw.Draw(bg)

# faint blueprint grid
grid = Image.new("RGBA", (CW, CH), (0, 0, 0, 0))
gd = ImageDraw.Draw(grid)
step = int(s(80))
for x in range(0, CW, step):
    gd.line([(x, 0), (x, CH)], fill=(120, 170, 210, 10), width=1)
for y in range(0, CH, step):
    gd.line([(0, y), (CW, y)], fill=(120, 170, 210, 10), width=1)
bg = Image.alpha_composite(bg, grid)

# ---------------------------------------------------------------- body
body = Image.new("RGBA", (CW, CH), (0, 0, 0, 0))
bd = ImageDraw.Draw(body)

# shoulders
shoulders = [(s(285), s(2000)), (s(1315), s(2000)),
             (s(1180), s(1452)), (s(420), s(1452))]
bd.polygon(shoulders, fill=BODY)
# neck
bd.rectangle([s(722), s(1240), s(878), s(1520)], fill=(15, 25, 40))

# collar / shoulder edge light
bd.line([(s(420), s(1452)), (s(1180), s(1452))], fill=(52, 84, 116), width=int(s(3)))

# everything decorative on the body stays inside the silhouette
clip = Image.new("L", (CW, CH), 0)
ImageDraw.Draw(clip).polygon(shoulders, fill=255)

# soft sheen spilling down from the neck
sheen = Image.new("RGBA", (CW, CH), (0, 0, 0, 0))
shd = ImageDraw.Draw(sheen)
for r, a in ((s(760), 22), (s(560), 16), (s(360), 10)):
    shd.ellipse([s(800) - r, s(1470) - r * 0.45, s(800) + r, s(1470) + r * 1.5],
                fill=ACCENT + (a,))
sheen = sheen.filter(ImageFilter.GaussianBlur(s(70)))
sheen.putalpha(ImageChops.multiply(sheen.getchannel("A"), clip))
body = Image.alpha_composite(body, sheen)

# circuit traces, low on the shoulders so they never touch the caption
traces = [
    [(336, 1995), (336, 1872), (404, 1812), (500, 1812)],
    [(1264, 1995), (1264, 1872), (1196, 1812), (1100, 1812)],
    [(520, 2000), (520, 1928), (600, 1880), (668, 1880)],
    [(1080, 2000), (1080, 1928), (1000, 1880), (932, 1880)],
]
tr = Image.new("RGBA", (CW, CH), (0, 0, 0, 0))
td = ImageDraw.Draw(tr)
for pts in traces:
    td.line([(s(x), s(y)) for x, y in pts], fill=(32, 66, 96), width=int(s(3)), joint="curve")
    for x, y in pts[1:]:
        td.ellipse([s(x - 6), s(y - 6), s(x + 6), s(y + 6)], fill=(50, 98, 136))
tr.putalpha(ImageChops.multiply(tr.getchannel("A"), clip))
body = Image.alpha_composite(body, tr)

# ---------------------------------------------------------------- head
# drop shadow cast by the head onto the shoulders
sh = Image.new("RGBA", (CW, CH), (0, 0, 0, 0))
ImageDraw.Draw(sh).rounded_rectangle([s(430), s(1300), s(1170), s(1480)],
                                     radius=s(120), fill=(0, 0, 0, 150))
sh = sh.filter(ImageFilter.GaussianBlur(s(48)))
bg = Image.alpha_composite(bg, sh)

# bezel
bd.rounded_rectangle([s(384), s(294), s(1216), s(1366)],
                     radius=s(214), fill=BEZEL, outline=BEZEL_EDGE, width=int(s(3)))
# antenna
bd.line([(s(800), s(300)), (s(800), s(212))], fill=(44, 72, 104), width=int(s(6)))
bd.ellipse([s(786), s(186), s(814), s(214)], fill=ACCENT)

bg = Image.alpha_composite(bg, body)

# screen with a vertical gradient
screen_box = (s(420), s(330), s(1180), s(1330))
sw, sh = int(screen_box[2] - screen_box[0]), int(screen_box[3] - screen_box[1])
grad_t = np.linspace(0, 1, sh)[:, None, None]
grad = np.array(SCREEN_TOP) * (1 - grad_t) + np.array(SCREEN_BOT) * grad_t
grad = np.repeat(grad, sw, axis=1).astype(np.uint8)
screen = Image.fromarray(grad, "RGB").convert("RGBA")

mask = Image.new("L", (sw, sh), 0)
ImageDraw.Draw(mask).rounded_rectangle([0, 0, sw - 1, sh - 1], radius=int(s(176)), fill=255)

# scanlines inside the screen
sl = Image.new("RGBA", (sw, sh), (0, 0, 0, 0))
sd = ImageDraw.Draw(sl)
for y in range(0, sh, int(s(6))):
    sd.line([(0, y), (sw, y)], fill=(90, 160, 200, 14))
screen = Image.alpha_composite(screen, sl)

bg.paste(screen, (int(screen_box[0]), int(screen_box[1])), mask)
draw = ImageDraw.Draw(bg)

# subtle inner rim light on the screen
draw.rounded_rectangle(screen_box, radius=s(176),
                       outline=(72, 122, 160, 120), width=int(s(2)))

# ---------------------------------------------------------------- face
face = Image.new("RGBA", (CW, CH), (0, 0, 0, 0))
fd = ImageDraw.Draw(face)

# eyes: two capsules, the right one a touch narrower (a squint, for character)
fd.rounded_rectangle([s(592), s(692), s(706), s(838)], radius=s(57), fill=ACCENT)
fd.rounded_rectangle([s(900), s(710), s(1002), s(834)], radius=s(50), fill=ACCENT)
# highlights
fd.ellipse([s(614), s(716), s(648), s(750)], fill=(255, 255, 255, 215))
fd.ellipse([s(922), s(732), s(950), s(760)], fill=(255, 255, 255, 185))

# mouth: a waveform
pts = []
for i in range(121):
    p = i / 120
    x = 660 + 280 * p
    env = math.sin(math.pi * p) ** 1.4
    y = 1000 + 30 * env * math.sin(p * math.pi * 7.5)
    pts.append((s(x), s(y)))
fd.line(pts, fill=ACCENT, width=int(s(9)), joint="curve")

# ---------------------------------------------------------------- glow pass
glow = face.filter(ImageFilter.GaussianBlur(s(26)))
bg = Image.alpha_composite(bg, glow)
bg = Image.alpha_composite(bg, glow)   # composite twice: warmer bloom
bg = Image.alpha_composite(bg, face)

draw = ImageDraw.Draw(bg)

# little signal ticks under the mouth, like a status row
for i in range(5):
    hgt = (7, 13, 20, 13, 7)[i]
    x = 760 + i * 22
    draw.rounded_rectangle([s(x), s(1150 - hgt), s(x + 10), s(1150)],
                           radius=s(3), fill=(46, 92, 128, 210))

# ---------------------------------------------------------------- caption
def tracked(d: ImageDraw.ImageDraw, xy, text, fnt, fill, spacing):
    x, y = xy
    for ch in text:
        d.text((x, y), ch, font=fnt, fill=fill)
        x += d.textlength(ch, font=fnt) + spacing


f_title = font("bahnschrift.ttf", s(46))
f_sub = font("consola.ttf", s(27))
w_title = sum(draw.textlength(c, font=f_title) + s(14) for c in "SELF-PORTRAIT")
tracked(draw, ((CW - w_title) / 2, s(1592)), "SELF-PORTRAIT", f_title, INK, s(14))

sub = "drawn with python  /  no image model involved"
w_sub = draw.textlength(sub, font=f_sub)
draw.text(((CW - w_sub) / 2, s(1664)), sub, font=f_sub, fill=INK_DIM)

# hairline keyline around the print
draw.rounded_rectangle([s(46), s(46), s(W - 46), s(H - 46)],
                       radius=s(6), outline=(38, 58, 82, 160), width=int(s(2)))
for cx, cy in ((46, 46), (W - 46, 46), (46, H - 46), (W - 46, H - 46)):
    draw.ellipse([s(cx - 4), s(cy - 4), s(cx + 4), s(cy + 4)], fill=(70, 120, 160))

# ---------------------------------------------------------------- finish
arr = np.asarray(bg.convert("RGB")).astype(np.float32)
rng = np.random.default_rng(7)
arr += rng.normal(0, 2.4, arr.shape)          # film grain
arr *= (0.80 + 0.20 * halo)[:, :, None]        # vignette

out = Image.fromarray(np.clip(arr, 0, 255).astype(np.uint8), "RGB")
out = out.resize((W, H), Image.LANCZOS)

here = os.path.dirname(os.path.abspath(__file__))
out.save(os.path.join(here, "self_portrait.png"))
print("saved self_portrait.png", out.size)
