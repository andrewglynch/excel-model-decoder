#!/usr/bin/env python3
"""
Draw the tab-to-tab flow of a workbook as a PNG, for the Model map tab.

Usage:
    python diagram.py <map.json> <out.png> [--analysis analysis.json]

Boxes are tabs, coloured by tab type (from analysis.json when given, else by the
map's inferred role), laid out left to right in the order data flows. Arrows
show which tab feeds which, labelled with the number of formulas on the link.
Hidden tabs have a dashed outline. Tabs not linked to anything sit in a strip
underneath. Section dividers are left out.

Needs Pillow. apply.py calls draw() directly; this script is for previewing.
"""
import json
import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))
import palette as P  # noqa: E402

S = 2                                  # drawn at 2x, shown at 1x, so it stays crisp
BOX_W, BOX_H = 190 * S, 64 * S
COL_GAP, ROW_GAP = 120 * S, 28 * S
MARGIN = 24 * S
ROLE_TO_TYPE = {"input": "input", "source calculation": "calculation", "calculation": "calculation",
                "output": "output", "standalone": None, "checks": "control"}
FONT_FILES = ["DejaVuSans.ttf", "LiberationSans-Regular.ttf", "Arial.ttf", "arial.ttf"]
BOLD_FILES = ["DejaVuSans-Bold.ttf", "LiberationSans-Bold.ttf", "Arial Bold.ttf", "arialbd.ttf"]


def _font(files, size):
    from PIL import ImageFont
    for f in files:
        for base in ("", "/usr/share/fonts/truetype/dejavu/", "/usr/share/fonts/truetype/liberation/",
                     "/Library/Fonts/", "C:/Windows/Fonts/"):
            try:
                return ImageFont.truetype(base + f, size)
            except OSError:
                continue
    try:
        return ImageFont.load_default(size=size)
    except TypeError:
        return ImageFont.load_default()


def _rgb(hexcode):
    return tuple(int(hexcode[i:i + 2], 16) for i in (0, 2, 4))


def _dashed_rect(d, box, colour, width, dash=10 * S):
    x0, y0, x1, y1 = box
    for (a, b) in [((x0, y0), (x1, y0)), ((x1, y0), (x1, y1)), ((x1, y1), (x0, y1)), ((x0, y1), (x0, y0))]:
        length = ((b[0] - a[0]) ** 2 + (b[1] - a[1]) ** 2) ** 0.5
        n = max(1, int(length // dash))
        for i in range(0, n, 2):
            p = (a[0] + (b[0] - a[0]) * i / n, a[1] + (b[1] - a[1]) * i / n)
            q = (a[0] + (b[0] - a[0]) * min(i + 1, n) / n, a[1] + (b[1] - a[1]) * min(i + 1, n) / n)
            d.line([p, q], fill=colour, width=width)


def _arrow(d, pts, colour, width):
    d.line(pts, fill=colour, width=width, joint="curve")
    (x0, y0), (x1, y1) = pts[-2], pts[-1]
    import math
    ang = math.atan2(y1 - y0, x1 - x0)
    size = 11 * S
    left = (x1 - size * math.cos(ang - 0.45), y1 - size * math.sin(ang - 0.45))
    right = (x1 - size * math.cos(ang + 0.45), y1 - size * math.sin(ang + 0.45))
    d.polygon([(x1, y1), left, right], fill=colour)


def draw(m, out_png, tab_types=None):
    """Draw the flow diagram to out_png. Returns (width, height) at display size."""
    from PIL import Image, ImageDraw

    tab_types = tab_types or {}
    title_f, small_f, label_f = _font(BOLD_FILES, 15 * S), _font(FONT_FILES, 12 * S), _font(BOLD_FILES, 11 * S)
    tabs = [t for t in m["tabs"] if t["role"] != "divider"]
    admin = {t["name"] for t in tabs if tab_types.get(t["name"]) == "control" or t["role"] == "checks"}
    edges = [e for e in m["edges"] if e["from"] not in admin and e["to"] not in admin]
    linked = {e["from"] for e in edges} | {e["to"] for e in edges}
    flow = [t for t in tabs if t["name"] in linked]
    loose = [t for t in tabs if t["name"] not in linked]
    order = {t["name"]: i for i, t in enumerate(m["tabs"])}

    layers = sorted({t["layer"] for t in flow})
    cols = {L: sorted([t for t in flow if t["layer"] == L], key=lambda t: order[t["name"]]) for L in layers}
    rows_max = max([len(v) for v in cols.values()] or [1])

    layer_of = {t["name"]: t["layer"] for t in flow}
    col_of = {L: i for i, L in enumerate(layers)}
    spans = [e for e in edges if e["from"] in layer_of and e["to"] in layer_of
             and col_of[layer_of[e["to"]]] - col_of[layer_of[e["from"]]] > 1]
    LANE = 16 * S
    lanes_h = (len(spans) * LANE + 12 * S) if spans else 0
    flow_h = rows_max * BOX_H + (rows_max - 1) * ROW_GAP
    width = MARGIN * 2 + max(1, len(layers)) * BOX_W + max(0, len(layers) - 1) * COL_GAP
    loose_w = MARGIN * 2 + len(loose) * BOX_W + max(0, len(loose) - 1) * ROW_GAP
    width = max(width, loose_w, 560 * S)
    loose_h = (40 * S + BOX_H) if loose else 0
    height = MARGIN * 2 + 26 * S + lanes_h + flow_h + loose_h

    img = Image.new("RGB", (width, height), "white")
    d = ImageDraw.Draw(img)
    grey, dark = _rgb("595959"), _rgb("262626")
    d.text((MARGIN, MARGIN - 6 * S), "Data flows left to right. Arrows show which tab feeds which, "
           "with the number of formulas on each link. Dashed = hidden tab.", font=small_f, fill=grey)
    top = MARGIN + 26 * S + lanes_h

    pos = {}
    for ci, L in enumerate(layers):
        col = cols[L]
        col_h = len(col) * BOX_H + (len(col) - 1) * ROW_GAP
        y = top + (flow_h - col_h) // 2
        x = MARGIN + ci * (BOX_W + COL_GAP)
        for t in col:
            pos[t["name"]] = (x, y, x + BOX_W, y + BOX_H)
            y += BOX_H + ROW_GAP
    ly = top + flow_h + 40 * S
    if loose:
        d.text((MARGIN, ly - 22 * S), "Not part of the flow (covers, checks and admin tabs):",
               font=small_f, fill=grey)
    for i, t in enumerate(loose):
        x = MARGIN + i * (BOX_W + ROW_GAP)
        pos[t["name"]] = (x, ly, x + BOX_W, ly + BOX_H)

    # arrows first, so boxes sit on top of them
    ins, outs = {}, {}
    for e in edges:
        outs.setdefault(e["from"], []).append(e)
        ins.setdefault(e["to"], []).append(e)

    def port(name, side, e, lst):
        x0, y0, x1, y1 = pos[name]
        k = lst.index(e)
        y = y0 + (k + 1) * (y1 - y0) / (len(lst) + 1)
        return (x1 if side == "out" else x0, y)

    labels = []
    for e in edges:
        if e["from"] not in pos or e["to"] not in pos:
            continue
        a = port(e["from"], "out", e, outs[e["from"]])
        b = port(e["to"], "in", e, ins[e["to"]])
        if e in spans:  # skips a column: go up to its own lane above the boxes, across, and down
            k = spans.index(e)
            lane = top - 12 * S - k * LANE
            off = (k + 1) * 6 * S
            pts = [a, (a[0] + off, a[1]), (a[0] + off, lane), (b[0] - off, lane), (b[0] - off, b[1]), b]
            lab = ((a[0] + b[0]) / 2, lane)
        elif b[0] > a[0]:
            midx = (a[0] + b[0]) / 2
            pts = [a, (midx, a[1]), (midx, b[1]), b]
            lab = (midx, (a[1] + b[1]) / 2 if a[1] != b[1] else a[1])
        else:  # feeds backwards or within a layer (a loop): route underneath
            below = top + flow_h + 14 * S
            pts = [a, (a[0] + 14 * S, a[1]), (a[0] + 14 * S, below), (b[0] - 14 * S, below),
                   (b[0] - 14 * S, b[1]), b]
            lab = ((a[0] + b[0]) / 2, below)
        _arrow(d, pts, grey, 2 * S)
        n = e["formulas"]
        labels.append((lab, f"{n} formula{'s' if n != 1 else ''}"))
    for (x, y), text in labels:
        w = d.textlength(text, font=label_f)
        d.rectangle([x - w / 2 - 5 * S, y - 9 * S, x + w / 2 + 5 * S, y + 9 * S], fill="white")
        d.text((x - w / 2, y - 7 * S), text, font=label_f, fill=dark)

    for t in tabs:
        box = pos[t["name"]]
        ttype = tab_types.get(t["name"]) or ROLE_TO_TYPE.get(t["role"])
        fill = _rgb(P.TAB[ttype]) if ttype in P.TAB else (255, 255, 255)
        txt = (255, 255, 255) if sum(fill) < 300 else dark
        d.rectangle(box, fill=fill)
        if t["state"] != "visible":
            _dashed_rect(d, box, grey, 2 * S)
        else:
            d.rectangle(box, outline=grey, width=2 * S)
        name = t["name"]
        while d.textlength(name, font=title_f) > BOX_W - 20 * S and len(name) > 4:
            name = name[:-2] + "…" if not name.endswith("…") else name[:-2] + "…"
        kind = (tab_types.get(t["name"]) or t["role"]).capitalize()
        role = kind + (" · hidden" if t["state"] != "visible" else "")
        cx = (box[0] + box[2]) / 2
        d.text((cx - d.textlength(name, font=title_f) / 2, box[1] + 12 * S), name, font=title_f, fill=txt)
        d.text((cx - d.textlength(role, font=small_f) / 2, box[1] + 36 * S), role, font=small_f, fill=txt)

    img.save(out_png)
    return width // S, height // S


if __name__ == "__main__":
    import argparse
    ap = argparse.ArgumentParser(description=__doc__.split("\n\n")[0])
    ap.add_argument("map_json")
    ap.add_argument("out_png")
    ap.add_argument("--analysis", help="analysis.json with tab_types filled in (for tab colours)")
    ns = ap.parse_args()
    m = json.load(open(ns.map_json))
    tt = json.load(open(ns.analysis)).get("tab_types") if ns.analysis else None
    print(draw(m, ns.out_png, tt))
