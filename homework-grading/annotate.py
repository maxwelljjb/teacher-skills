#!/usr/bin/env python3
"""Draw HAND-DRAWN style red grading marks on a student homework photo.

v2 (2026-12-02): marks imitate a teacher's red pen, following Ryan's
reference photo -- a check is one fluid stroke: steep dip, rounded bottom,
then a long sweeping tail that thins to a point. A cross is two quick
slightly-bowed slashes. Every mark is jittered (tail length, dip depth,
rotation, width, size) from a seeded RNG, so no two marks look stamped
from the same mould, while a re-run with the same seed is reproducible.

Usage:
    python3 annotate.py <photo> <marks.json> [-o output.jpg]

marks.json (coordinates 0-1000 normalised, x right, y down):
{
  "seed": 20261202,                      // optional, varies the handwriting
  "marks": [
    {"x": 820, "y": 210, "type": "correct"},   // correct|wrong|half|unsure
    {"x": 815, "y": 360, "type": "wrong", "size": 60}
  ],
  "score": {"text": "8/10", "x": 880, "y": 60}   // optional
}
"size" is the mark's nominal width in 0-1000 units (default 55); the
renderer adds +-15% per-mark variation on top of it.
"""
import json
import math
import random
import sys
from pathlib import Path

from PIL import Image, ImageDraw, ImageFont

RED = (232, 12, 22)
FONT_CANDIDATES = [
    "/usr/share/fonts/truetype/dejavu/DejaVuSans-Bold.ttf",
    "/usr/share/fonts/truetype/noto/NotoSans-Bold.ttf",
]


def load_font(px):
    for path in FONT_CANDIDATES:
        if Path(path).exists():
            try:
                return ImageFont.truetype(path, px)
            except Exception:
                pass
    return ImageFont.load_default()


def catmull_rom(points, samples=72):
    """Smooth curve through points; returns sampled [(x, y), ...]."""
    pts = [points[0]] + list(points) + [points[-1]]
    out = []
    for i in range(len(pts) - 3):
        p0, p1, p2, p3 = pts[i], pts[i + 1], pts[i + 2], pts[i + 3]
        n = max(4, samples // (len(pts) - 3))
        for j in range(n):
            t = j / n
            t2, t3 = t * t, t * t * t
            x = 0.5 * ((2 * p1[0]) + (-p0[0] + p2[0]) * t +
                       (2 * p0[0] - 5 * p1[0] + 4 * p2[0] - p3[0]) * t2 +
                       (-p0[0] + 3 * p1[0] - 3 * p2[0] + p3[0]) * t3)
            y = 0.5 * ((2 * p1[1]) + (-p0[1] + p2[1]) * t +
                       (2 * p0[1] - 5 * p1[1] + 4 * p2[1] - p3[1]) * t2 +
                       (-p0[1] + 3 * p1[1] - 3 * p2[1] + p3[1]) * t3)
            out.append((x, y))
    out.append(points[-1])
    return out


def stamp_stroke(draw, path, widths):
    """Draw a tapered stroke by stamping filled circles along the path."""
    n = len(path)
    for i, (x, y) in enumerate(path):
        w = widths[min(i, len(widths) - 1)] if not callable(widths) else widths(i / max(1, n - 1))
        r = max(0.8, w / 2.0)
        draw.ellipse([x - r, y - r, x + r, y + r], fill=RED)


def width_profile(n, start, peak, end):
    """Widths along a stroke: ramp start->peak in the first 30%, then
    taper peak->end. Returns a callable t->width."""
    def f(t):
        if t < 0.3:
            return start + (peak - start) * (t / 0.3)
        return peak + (end - peak) * ((t - 0.3) / 0.7)
    return f


def rotate(points, cx, cy, deg):
    a = math.radians(deg)
    ca, sa = math.cos(a), math.sin(a)
    return [(cx + (x - cx) * ca - (y - cy) * sa,
             cy + (x - cx) * sa + (y - cy) * ca) for x, y in points]


def draw_check(draw, cx, cy, s, rng):
    """One fluid pen tick: steep dip, round bottom, long tapering tail."""
    tail = rng.uniform(1.35, 1.95)          # tail length factor (lengthened per Ryan, 2026-12-02)
    dip = rng.uniform(0.30, 0.44)           # dip depth
    base_w = s * rng.uniform(0.10, 0.14)    # stroke width
    pts = [
        (cx - 0.46 * s, cy - dip * s * 0.85),
        (cx - 0.30 * s, cy + dip * s * 0.45),
        (cx - 0.10 * s, cy + dip * s),
        (cx + 0.16 * s, cy + dip * s * 0.35),
        (cx + (0.30 + 0.40 * tail) * s, cy - dip * s * 1.18),
    ]
    pts = rotate(pts, cx, cy, rng.uniform(-6, 5))
    path = catmull_rom(pts, samples=90)
    stamp_stroke(draw, path, width_profile(0, base_w * 0.65, base_w, base_w * 0.12))
    return pts


def draw_cross(draw, cx, cy, s, rng):
    """Two quick slashes, slightly bowed, tapered at all four ends."""
    base_w = s * rng.uniform(0.10, 0.135)
    rot = rng.uniform(-5, 5)
    h = s * rng.uniform(0.36, 0.44)         # half-height
    w = s * rng.uniform(0.30, 0.38)         # half-width
    for (x0, y0, x1, y1) in [(-w, -h, w, h), (w, -h * rng.uniform(0.85, 1.0), -w, h)]:
        bow = rng.uniform(-0.05, 0.05) * s
        mid = (cx + (x0 + x1) / 2 + bow, cy + (y0 + y1) / 2 + bow * 0.6)
        pts = [(cx + x0, cy + y0), mid, (cx + x1, cy + y1)]
        pts = rotate(pts, cx, cy, rot)
        path = catmull_rom(pts, samples=48)
        stamp_stroke(draw, path, width_profile(0, base_w * 0.9, base_w, base_w * 0.9)
                     if False else (lambda t, bw=base_w: bw * (0.35 + 0.65 * math.sin(math.pi * min(1.0, max(0.0, t))) ** 0.7)))


def draw_half(draw, cx, cy, s, rng):
    """Hand tick with a slash through its tail (teacher's half-correct)."""
    pts = draw_check(draw, cx, cy, s, rng)
    base_w = s * 0.085
    x0, y0 = cx + 0.02 * s, cy - 0.42 * s
    x1, y1 = cx + 0.60 * s, cy + 0.10 * s
    path = catmull_rom([(x0, y0), ((x0 + x1) / 2, (y0 + y1) / 2), (x1, y1)], samples=36)
    stamp_stroke(draw, path, lambda t: base_w * (0.4 + 0.6 * math.sin(math.pi * t) ** 0.7))


def draw_unsure(img, cx, cy, s, rng):
    layer = Image.new("RGBA", (int(s * 1.6), int(s * 1.6)), (0, 0, 0, 0))
    d2 = ImageDraw.Draw(layer)
    font = load_font(int(s * 1.05))
    d2.text((layer.width / 2, layer.height / 2), "?", font=font,
            fill=RED + (255,), anchor="mm")
    layer = layer.rotate(rng.uniform(-8, 8), resample=Image.BICUBIC, center=(layer.width / 2, layer.height / 2))
    img.paste(layer, (int(cx - layer.width / 2), int(cy - layer.height / 2)), layer)


def main():
    if len(sys.argv) < 3:
        print(__doc__)
        sys.exit(1)
    photo_path = Path(sys.argv[1])
    spec_path = Path(sys.argv[2])
    out_path = None
    if "-o" in sys.argv:
        out_path = Path(sys.argv[sys.argv.index("-o") + 1])

    spec = json.loads(spec_path.read_text(encoding="utf-8"))
    seed = spec.get("seed", 20261202)
    img = Image.open(photo_path).convert("RGB")
    W, H = img.size
    draw = ImageDraw.Draw(img)

    def px(x1000, y1000):
        return (x1000 / 1000.0 * W, y1000 / 1000.0 * H)

    for idx, m in enumerate(spec.get("marks", [])):
        rng = random.Random(seed * 1000 + idx)
        cx, cy = px(m["x"], m["y"])
        s = m.get("size", 55) / 1000.0 * W * rng.uniform(0.88, 1.15)
        t = m["type"]
        if t == "correct":
            draw_check(draw, cx, cy, s, rng)
        elif t == "wrong":
            draw_cross(draw, cx, cy, s, rng)
        elif t == "half":
            draw_half(draw, cx, cy, s, rng)
        elif t == "unsure":
            draw_unsure(img, cx, cy, s, rng)
            draw = ImageDraw.Draw(img)
        else:
            raise ValueError(f"unknown mark type: {t}")

    score = spec.get("score")
    if score:
        sx, sy = px(score["x"], score["y"])
        layer = Image.new("RGBA", (int(W * 0.30), int(W * 0.12)), (0, 0, 0, 0))
        d2 = ImageDraw.Draw(layer)
        font = load_font(int(W * 0.052))
        d2.text((layer.width / 2, layer.height / 2), str(score["text"]),
                font=font, fill=RED + (255,), anchor="mm")
        layer = layer.rotate(random.Random(seed).uniform(-3.5, 0), resample=Image.BICUBIC,
                             center=(layer.width / 2, layer.height / 2))
        img.paste(layer, (int(sx - layer.width / 2), int(sy - layer.height / 2)), layer)

    if out_path is None:
        out_path = photo_path.with_name(photo_path.stem + "-已批改.jpg")
    if out_path.suffix.lower() in (".jpg", ".jpeg"):
        img.save(out_path, quality=92)
    else:
        img.save(out_path)
    print(f"wrote {out_path} ({len(spec.get('marks', []))} marks)")


if __name__ == "__main__":
    main()
