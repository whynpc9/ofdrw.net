#!/usr/bin/env python3
# Usage: check-gradient-svg.py RUN_DIR
# RUN_DIR holds radial.svg and axial.svg (SVG of the M09 test fixtures) and,
# optionally, sample-branch.svg (isolated RadialShd object of OFDRW 2.5.3
# testPathClip.ofd; the sample itself is not redistributed). Renders with
# rsvg-convert and compares pixel centres with hand-computed ramps.
import math, subprocess, sys, json
from PIL import Image
QR_RIGHT = 60*8  # the sample page annotation (QR ImageObject) lies at x<50mm
PPM = 8  # px per mm; SVG width/height are in mm, rsvg uses 96 dpi -> pass explicit size

def render(svg, png, w_mm, h_mm):
    subprocess.run(["rsvg-convert", "-w", str(w_mm*PPM), "-h", str(h_mm*PPM), "-o", png, svg], check=True)
    return Image.open(png).convert("RGBA")

def mix(a, b, f): return tuple(a[i] + (b[i]-a[i])*f for i in range(3))
def ramp(stops, t):
    t = min(max(t, 0), 1)
    for (o0, c0), (o1, c1) in zip(stops, stops[1:]):
        if o0 <= t <= o1: return mix(c0, c1, 0 if o1 == o0 else (t-o0)/(o1-o0))
    return stops[-1][1]
def over_white(c, a): return tuple(c[i]*a + 255*(1-a) for i in range(3))
def px(img, x, y):
    r, g, b, a = img.getpixel((int(x*PPM), int(y*PPM)))
    a /= 255; return over_white((r, g, b), a)
def check(img, x, y, exp, tol, label, out, center=None, f=None):
    # Evaluate the expectation at the sampled pixel's centre, not the exact mm.
    cx, cy = (int(x*PPM)+.5)/PPM, (int(y*PPM)+.5)/PPM
    if f is not None: exp = f(cx, cy)
    got = px(img, x, y); err = max(abs(got[i]-exp[i]) for i in range(3))
    out.append({"label": label, "mm": [x, y], "expected": [round(v) for v in exp], "got": [round(v) for v in got], "maxErr": round(err, 1), "ok": err <= tol})

def synthetic(run):
    res = []
    rad = render(f"{run}/radial.svg", f"{run}/radial.png", 100, 100)
    R, G, B = (255, 0, 0), (0, 255, 0), (0, 0, 255)
    stops = [(0, R), (0.5, G)]
    c, r = (30, 25), 12  # object (20,15) + Boundary (10,10); CTM 0.5 must not scale it
    for x, y in [(29.5, 24.5), (26, 22), (27, 20)]:
        t = math.dist((x, y), c) / r; assert t < 0.5
        check(rad, x, y, None, 2, f"radial t={t:.3f}", res, f=lambda u, v: ramp(stops, math.dist((u, v), c)/r))
    check(rad, 12, 12, over_white(B, 128/255), 4, "radial pad (blue a=128)", res)
    check(rad, 40, 20, (255, 255, 255), 0, "radial outside path", res)
    check(rad, 70, 20, (10, 20, 30), 0, "flat control", res)
    ax = render(f"{run}/axial.svg", f"{run}/axial.png", 100, 100)
    astops = [(0, R), (0.5, G), (1, B)]
    for x in (15, 25, 40, 48):
        t = (x-10)/40; check(ax, x, 20, None, 2, f"axial t={t:.3f}", res, f=lambda u, v: ramp(astops, (u-10)/40))
    check(ax, 60, 20, (255, 255, 255), 0, "axial outside path", res)
    return res

def real(run):
    img = render(f"{run}/sample-branch.svg", f"{run}/sample-branch.png", 420, 295)
    stops = [(0, (217, 37, 40)), (0.118, (217, 37, 40)), (1, (168, 41, 46))]
    c = (180.0539 + 15.1228, 15.2114 + 14.5169); r = 60.134
    x0, y0, x1, y1 = [int(v*PPM) for v in (180.0539, 15.2114, 180.0539+57.9416, 15.2114+61.9767)]
    W, H = img.size; data = img.load()
    n = ok = 0; worst = 0; reds = []; outside = 0
    for y in range(max(y0, 1), min(y1, H-1)):
        for x in range(max(x0, 1), min(x1, W-1)):
            if any(data[x+dx, y+dy][3] != 255 for dx in (-1, 0, 1) for dy in (-1, 0, 1)): continue
            p = data[x, y][:3]; t = math.dist(((x+.5)/PPM, (y+.5)/PPM), c)/r
            e = ramp(stops, t); err = max(abs(p[i]-e[i]) for i in range(3))
            n += 1; ok += err <= 4; worst = max(worst, err); reds.append(p[0])
    for y in range(0, H, 4):
        for x in range(0, W, 4):
            if data[x, y][3] and not (x0-2 <= x <= x1+2 and y0-2 <= y <= y1+2) and x >= QR_RIGHT: outside += 1
    return {"interiorPixels": n, "withinTol4": ok, "worstErr": worst, "minR": min(reds), "maxR": max(reds), "paintedOutsideBoundary(sampled/4px)": outside}

import os
run = sys.argv[1]
out = {"synthetic": synthetic(run)}
if os.path.exists(f"{run}/sample-branch.svg"): out["real"] = real(run)
print(json.dumps(out, indent=1))
real_ok = "real" not in out or (out["real"]["withinTol4"] == out["real"]["interiorPixels"] and out["real"]["paintedOutsideBoundary(sampled/4px)"] == 0)
sys.exit(0 if all(r["ok"] for r in out["synthetic"]) and real_ok else 1)
