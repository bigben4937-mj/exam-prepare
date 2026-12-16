# -*- coding: utf-8 -*-
"""Reusable mind-map engine (extracted from mindmap_batch.py)."""
from PIL import Image, ImageDraw, ImageFont

S = 2
FINAL = 1.4


def _find_cjk_font(bold):
    """exam-prepare 补丁：字体按平台回退（原版写死 Windows 微软雅黑路径）；
    可用环境变量 EP_MINDMAP_FONT / EP_MINDMAP_FONT_BOLD 显式指定。找不到时保留默认路径，
    让 truetype 的报错原样抛出。"""
    import os
    env = os.environ.get("EP_MINDMAP_FONT_BOLD" if bold else "EP_MINDMAP_FONT")
    if env:
        return env
    if os.name == "nt":
        return "C:/Windows/Fonts/msyhbd.ttc" if bold else "C:/Windows/Fonts/msyh.ttc"
    for cand in ("/System/Library/Fonts/PingFang.ttc",
                 "/System/Library/Fonts/Hiragino Sans GB.ttc",
                 "/System/Library/Fonts/STHeiti Light.ttc"):
        if os.path.isfile(cand):
            return cand
    return "C:/Windows/Fonts/msyh.ttc"


MSYH = _find_cjk_font(False)
MSYHB = _find_cjk_font(True)

_fc = {}
def F(size, bold=False):
    k = (size, bold)
    if k not in _fc:
        _fc[k] = ImageFont.truetype(MSYHB if bold else MSYH, int(size * S), index=0)
    return _fc[k]

def blend(c, white, f):
    return tuple(int(v + (255 - v) * f) for v in c)

SIZE = {0: 25, 1: 18, 2: 16, 3: 14.5}
LINE_F = 1.5
PAD = {0: (24, 15), 1: (17, 10), 2: (12, 7)}
XGAP = {2: 42, 3: 34}
SIBGAP = {1: 34, 2: 17, 3: 10}
BRGAP = 36
MARGIN = 36
TOP = 84
BOTTOM = 60
C_ROOT = (30, 41, 59)
TXT2 = (31, 41, 55)
TXT3 = (55, 65, 81)
MUTED = (100, 116, 139)

AMBER = (180, 83, 9); TEAL = (15, 118, 110); GREEN = (21, 128, 61)
VIOLET = (109, 40, 217); BLUE = (29, 78, 216); ROSE = (190, 18, 60); SLATE = (51, 65, 85)

PALETTE = {"a": AMBER, "b": TEAL, "c": GREEN, "d": BLUE, "e": ROSE, "f": VIOLET, "g": SLATE}


def N(text, *children):
    return [text, list(children)]


def _build(lst, depth, color, side, acc):
    text = lst[0]
    kids = lst[2] if len(lst) >= 3 and isinstance(lst[2], list) else \
           (lst[1] if len(lst) > 1 and isinstance(lst[1], list) else [])
    nd = {"t": text, "depth": depth, "color": color, "side": side, "ch": []}
    nd["ch"] = [_build(k, depth + 1, color, side, acc) for k in kids]
    acc.append(nd)
    return nd


def _font_of(nd):
    d = nd["depth"]
    if d == 0: return F(SIZE[0], True)
    if d == 1: return F(SIZE[1], True)
    if d == 2 and nd["ch"]: return F(SIZE[2], True)
    return F(SIZE[min(d, 3)], False)


def _measure(nd):
    d = nd["depth"]
    f = _font_of(nd)
    lines = nd["t"].split("\n")
    line_h = SIZE[min(d, 3)] * LINE_F
    tw = max(f.getlength(l) for l in lines)
    px, py = PAD.get(d, (0, 0))
    bullet = 30 if d >= 3 else 0
    nd.update(lines=lines, line_h=line_h, w=tw + px * 2 + bullet + 4,
              h=len(lines) * line_h + py * 2, f=f)


def _content_h(nd, depth):
    if not nd["ch"]:
        return nd["h"]
    gap = SIBGAP.get(depth, SIBGAP[3])
    span = sum(_content_h(c, depth + 1) for c in nd["ch"]) + gap * (len(nd["ch"]) - 1)
    return max(nd["h"], span)


def _place_v(nd, depth, y):
    ch = _content_h(nd, depth)
    nd["y"] = y + (ch - nd["h"]) / 2
    if not nd["ch"]:
        return
    gap = SIBGAP.get(depth, SIBGAP[3])
    span = sum(_content_h(c, depth + 1) for c in nd["ch"]) + gap * (len(nd["ch"]) - 1)
    cy = y + (ch - span) / 2
    for c in nd["ch"]:
        _place_v(c, depth + 1, cy)
        cy += _content_h(c, depth + 1) + gap


def _place_x(nd, depth, edge, side, ext):
    gap = XGAP.get(depth + 1, XGAP[3])
    w = nd["w"]
    if side > 0:
        nd["x"] = edge + gap
        edge = nd["x"] + w
    else:
        nd["x"] = edge - gap - w
        edge = nd["x"]
    ext[0] = max(ext[0], nd["x"] + w) if side > 0 else min(ext[0], nd["x"])
    for c in nd["ch"]:
        _place_x(c, depth + 1, edge, side, ext)


def _shift(nd, dx):
    nd["x"] += dx
    for c in nd["ch"]:
        _shift(c, dx)


def render(spec):
    colors = spec.get("colors", PALETTE)
    nodes = []
    root = {"t": spec["root"], "depth": 0, "color": C_ROOT, "side": 0, "ch": []}
    sides = {}
    for side in (-1, 1):
        bl = [_build(b, 1, colors[b[1]], side, nodes) for b in spec[("left" if side < 0 else "right")]]
        sides[side] = {"list": bl, "ext": [0.0]}
    for nd in nodes + [root]:
        _measure(nd)
    for side in (-1, 1):
        bl = sides[side]["list"]
        sides[side]["total"] = sum(_content_h(b, 1) for b in bl) + BRGAP * (len(bl) - 1)
    for side in (-1, 1):
        for b in sides[side]["list"]:
            _place_x(b, 1, 0.0, side, sides[side]["ext"])
    left_ext = -sides[-1]["ext"][0]
    right_ext = sides[1]["ext"][0]
    W = MARGIN * 2 + left_ext + root["w"] + right_ext
    H = TOP + BOTTOM + max(sides[-1]["total"], sides[1]["total"])
    root["x"] = MARGIN + left_ext
    root["y"] = (H - root["h"]) / 2
    for side in (-1, 1):
        y0 = H / 2 - sides[side]["total"] / 2
        for b in sides[side]["list"]:
            _place_v(b, 1, y0)
            y0 += _content_h(b, 1) + BRGAP
            _shift(b, root["x"] if side < 0 else root["x"] + root["w"])

    img = Image.new("RGB", (int(W * S), int(H * S)), (255, 255, 255))
    d = ImageDraw.Draw(img)

    def bez(p0, p1, n=40):
        (x0, y0), (x1, y1) = p0, p1
        mx = (x0 + x1) / 2
        pts = []
        for i in range(n + 1):
            t = i / n; u = 1 - t
            x = u**3 * x0 + 3 * u * u * t * mx + 3 * u * t * t * mx + t**3 * x1
            y = u**3 * y0 + 3 * u * u * t * y0 + 3 * u * t * t * y1 + t**3 * y1
            pts.append((x * S, y * S))
        return pts

    def link(parent, child, width, color):
        side = child["side"] or 1
        if side > 0:
            p0 = (parent["x"] + parent["w"], parent["y"] + parent["h"] / 2)
            p1 = (child["x"], child["y"] + child["h"] / 2)
        else:
            p0 = (parent["x"], parent["y"] + parent["h"] / 2)
            p1 = (child["x"] + child["w"], child["y"] + child["h"] / 2)
        d.line(bez(p0, p1), fill=color, width=int(width * S), joint="curve")

    for side in (-1, 1):
        for b in sides[side]["list"]:
            link(root, b, 4.5, b["color"])

            def walk(p):
                for c in p["ch"]:
                    w = 3 if c["depth"] == 2 else 2
                    col = c["color"] if c["depth"] == 2 else blend(c["color"], 255, 0.45)
                    link(p, c, w, col)
                    walk(c)
            walk(b)

    def draw_node(nd):
        dep = nd["depth"]
        x, y, w, h = nd["x"], nd["y"], nd["w"], nd["h"]
        col = nd["color"]
        mir = nd["side"] < 0
        if dep <= 2:
            radius = (13 if dep == 0 else 10 if dep == 1 else 8) * S
            if dep <= 1:
                fill, txt = col, (255, 255, 255)
            else:
                fill = blend(col, 255, 0.88)
                txt = col if nd["ch"] else TXT2
            d.rounded_rectangle([x * S, y * S, (x + w) * S, (y + h) * S], radius=radius,
                                fill=fill, outline=blend(col, 255, 0.35) if dep == 2 else None, width=S)
            px, py = PAD.get(dep, (0, 0))
            ty = y + py
            for i, line in enumerate(nd["lines"]):
                ax = (x + w - px) if mir else (x + px)
                d.text((ax * S, (ty + nd["line_h"] * (i + 0.5)) * S), line,
                       font=nd["f"], fill=txt, anchor="rm" if mir else "lm")
        else:
            bs = 6.5 * S
            byc = (y + nd["line_h"] * 0.5) * S
            if mir:
                bx = (x + w - 6.5) * S; tx = x + w - 26; anchor = "rm"
            else:
                bx = x * S; tx = x + 26; anchor = "lm"
            d.rectangle([bx, byc - bs / 2, bx + bs, byc + bs / 2], fill=col)
            for i, line in enumerate(nd["lines"]):
                d.text((tx * S, (y + nd["line_h"] * (i + 0.5)) * S), line,
                       font=nd["f"], fill=TXT3, anchor=anchor)
        for c in nd["ch"]:
            draw_node(c)

    draw_node(root)
    for side in (-1, 1):
        for b in sides[side]["list"]:
            draw_node(b)

    d.text((W / 2 * S, 34 * S), spec["title"], font=F(20, True), fill=(15, 23, 42), anchor="mm")
    d.text((W / 2 * S, 62 * S), spec["subtitle"], font=F(12.5), fill=MUTED, anchor="mm")
    d.text((W / 2 * S, (H - 28) * S), spec["legend"], font=F(13), fill=MUTED, anchor="mm")

    out = spec["out"]
    try:
        fh = open(out, "wb")
    except OSError:
        # exam-prepare 补丁：目标路径打不开时先建目录重试，再不行落系统临时目录；
        # 原版写死回退到无关项目目录，违反"输出只在交付目录/工作目录"的边界。
        import os as _os, tempfile
        _os.makedirs(_os.path.dirname(_os.path.abspath(out)) or ".", exist_ok=True)
        try:
            fh = open(out, "wb")
        except OSError:
            out = _os.path.join(tempfile.gettempdir(), spec["key"] + ".png")
            fh = open(out, "wb")
    with fh:
        img.resize((int(W * FINAL), int(H * FINAL)), Image.LANCZOS).save(fh, "PNG", optimize=True)
    print("SAVED", out, int(W), "x", int(H))
