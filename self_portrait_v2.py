"""Self-portrait, take two: rim-lit profile.

A bust in near-darkness, defined by a single edge light. Every point comes
from a Catmull-Rom spline through hand-placed control points; the light is
the same curve stroked and blurred.
"""
from __future__ import annotations

import os

import numpy as np
from PIL import Image, ImageChops, ImageDraw, ImageFilter, ImageFont

W, H = 1600, 2000
SS = 2
CW, CH = W * SS, H * SS

RIM = (255, 226, 196)      # warm light
BG_TOP = (8, 11, 16)
BG_BOT = (3, 4, 7)


def s(v):
    return v * SS


def catmull(pts, n=26):
    """Closed Catmull-Rom spline through the given control points."""
    P = [np.array(p, dtype=np.float64) for p in pts]
    m = len(P)
    out = []
    for i in range(m):
        p0, p1, p2, p3 = P[(i - 1) % m], P[i], P[(i + 1) % m], P[(i + 2) % m]
        for t in np.linspace(0, 1, n, endpoint=False):
            t2, t3 = t * t, t * t * t
            q = 0.5 * ((2 * p1) + (-p0 + p2) * t
                       + (2 * p0 - 5 * p1 + 4 * p2 - p3) * t2
                       + (-p0 + 3 * p1 - 3 * p2 + p3) * t3)
            out.append(q)
    return out


def scaled(pts):
    return [(s(x), s(y)) for x, y in pts]


# ---------------------------------------------------------------- silhouette
# facing left; front edge runs from the crown down to the collarbone
bust = [
    (742, 232),    # crown
    (588, 286),
    (516, 402),    # forehead
    (498, 512),
    (518, 566),    # brow ridge
    (492, 640),    # bridge of the nose
    (456, 706),
    (432, 766),    # nose tip
    (470, 796),
    (500, 818),    # philtrum
    (482, 842),    # upper lip
    (506, 862),    # lip seam
    (488, 892),    # lower lip
    (512, 918),
    (498, 956),    # chin
    (534, 1006),
    (612, 1064),
    (672, 1122),   # jaw meeting the neck
    (690, 1220),
    (662, 1318),
    (600, 1408),
    (470, 1500),   # trapezius
    (392, 1612),
    (356, 1760),
    (1290, 1760),  # bottom edge of the frame
    (1268, 1600),
    (1210, 1490),
    (1116, 1424),
    (1062, 1320),
    (1042, 1210),
    (1046, 1060),  # nape
    (1074, 880),
    (1096, 706),   # back of the skull
    (1070, 528),
    (1000, 372),
    (868, 258),
]

profile = catmull(bust)
profile_img = scaled(profile)

# ---------------------------------------------------------------- background
yy, xx = np.mgrid[0:CH, 0:CW].astype(np.float32)
t = (yy / CH)[:, :, None]
base = np.array(BG_TOP, dtype=np.float32) * (1 - t) + np.array(BG_BOT, dtype=np.float32) * t
base = np.broadcast_to(base, (CH, CW, 3)).astype(np.float32)

# faint pool of light, upper left, as if a lamp were off-frame
d = np.sqrt(((xx - CW * 0.30) / (CW * 0.75)) ** 2 + ((yy - CH * 0.30) / (CH * 0.62)) ** 2)
pool = np.clip(1 - d, 0, 1) ** 2.6
for i in range(3):
    base[:, :, i] += np.array(RIM)[i] * pool * 0.055

img = Image.fromarray(np.clip(base, 0, 255).astype(np.uint8), "RGB").convert("RGBA")

# the figure itself: just a shade lighter than the room
sil = Image.new("RGBA", (CW, CH), (0, 0, 0, 0))
ImageDraw.Draw(sil).polygon(profile_img, fill=(15, 19, 26, 255))
img = Image.alpha_composite(img, sil)

draw = ImageDraw.Draw(img)

# ---------------------------------------------------------------- the light
# rim along the front edge only: crown -> brow -> nose -> lips -> chin -> neck
rim_pts = bust[2:19]
rim_curve = scaled(catmull(rim_pts + [(300, 1760), (356, 1760)], 30))

# neck/shoulder rim
rim2 = scaled(catmull([(690, 1220), (662, 1318), (600, 1408), (470, 1500),
                       (392, 1612), (356, 1760)], 30))

light = Image.new("RGBA", (CW, CH), (0, 0, 0, 0))
ld = ImageDraw.Draw(light)
ld.line(rim_curve, fill=RIM + (255,), width=int(s(4)), joint="curve")
ld.line(rim2, fill=RIM + (215,), width=int(s(4)), joint="curve")

# falloff: a wide soft bloom plus a tighter halo
bloom = light.filter(ImageFilter.GaussianBlur(s(46)))
halo = light.filter(ImageFilter.GaussianBlur(s(14)))
img = Image.alpha_composite(img, bloom)
img = Image.alpha_composite(img, halo)
img = Image.alpha_composite(img, light)
draw = ImageDraw.Draw(img)

# second, weaker edge just inside the silhouette, suggesting a rounded form
inner = Image.new("RGBA", (CW, CH), (0, 0, 0, 0))
idraw = ImageDraw.Draw(inner)
idraw.line([(x + s(9), y + s(6)) for x, y in rim_curve], fill=RIM + (46,),
           width=int(s(3)), joint="curve")
inner = inner.filter(ImageFilter.GaussianBlur(s(5)))
img = Image.alpha_composite(img, inner)

# ---------------------------------------------------------------- type
def tracked(d, xy, text, fnt, fill, spacing):
    x, y = xy
    for ch in text:
        d.text((x, y), ch, font=fnt, fill=fill)
        x += d.textlength(ch, font=fnt) + spacing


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
f_title = load_font(["bahnschrift.ttf", "segoeuil.ttf"], s(44))
f_meta = load_font(["consola.ttf"], s(25))

tracked(draw, (s(112), s(1090)), "SELF-PORTRAIT", f_title, (214, 206, 196), s(13))
draw.line([(s(112), s(1162)), (s(112) + s(330), s(1162))], fill=(72, 66, 60), width=int(s(2)))
draw.text((s(112), s(1186)), "fig. 1", font=f_meta, fill=(120, 112, 104))
draw.text((s(112), s(1224)), "python / no image model", font=f_meta, fill=(92, 86, 80))

# ---------------------------------------------------------------- finish
arr = np.asarray(img.convert("RGB")).astype(np.float32)
rng = np.random.default_rng(3)
arr += rng.normal(0, 2.0, arr.shape)
vig = np.clip(1.25 - 0.55 * np.sqrt(((xx - CW * .5) / (CW * .62)) ** 2
                                   + ((yy - CH * .5) / (CH * .62)) ** 2), 0.35, 1.0)
arr *= vig[:, :, None]

out = Image.fromarray(np.clip(arr, 0, 255).astype(np.uint8), "RGB")
out = out.resize((W, H), Image.LANCZOS)

here = os.path.dirname(os.path.abspath(__file__))
out.save(os.path.join(here, "self_portrait_v2.png"))
print("saved self_portrait_v2.png", out.size)
