#!/usr/bin/env python3
"""
The flow map on the Model map tab, built from native Excel shapes.

One box per tab, filled with its tab colour, in columns by flow step (left to
right), with the tab name and one small line (type, hidden, formula count). Every
box is a link to its tab; hovering shows what it reads and feeds. Files the
workbook links to sit in their own column on the left as dashed boxes. Tabs that
nothing reads (covers, checks, old working) sit in a row underneath.

Lines show which tab feeds which. No text on them: weight is shown by thickness
(three widths). Only the main links are drawn (MAX_LINKS by formula count); the
tabs table under the map lists the rest. Lines run through the gaps between
boxes, never through a box; a link that skips a step goes round the top. They
are drawn paths, so they don't follow a box if someone drags it.

Used by apply.py. Run on its own to print the layout as a check:
    python diagram.py <map.json> [--types types.json]
"""
import json
import sys
from collections import defaultdict
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))
import palette as P  # noqa: E402

BOX_W, BOX_H = 170, 46                   # px
COL_GAP, ROW_GAP = 64, 20
HEAD_H, LANE = 22, 7
MAX_LINKS, MAX_EXT_LINKS = 12, 8
ROLE_TO_TYPE = {"input": "input", "source calculation": "calculation", "calculation": "calculation",
                "output": "output", "standalone": None, "checks": "control"}
TYPE_WORD = {"input": "Input", "calculation": "Calculation", "output": "Output", "control": "Checks and admin",
             "divider": "Divider"}


def _dark(hexcode):
    r, g, b = (int(hexcode[i:i + 2], 16) for i in (0, 2, 4))
    return 0.299 * r + 0.587 * g + 0.114 * b < 128


def tab_box(n, t, k, x, y, edges, ext_edges):
    fill = P.TAB.get(k) if k in P.TAB else "FFFFFF"
    reads = sorted({e["from"] for e in edges if e["to"] == n} | {e["file"] for e in ext_edges if e["to"] == n})
    feeds = sorted({e["to"] for e in edges if e["from"] == n})
    sub = [TYPE_WORD.get(k, (t["role"] or "").capitalize() or "Tab")]
    if t["state"] != "visible":
        sub.append("hidden")
    if t.get("formulas"):
        sub.append(f"{t['formulas']:,} formula{'s' if t['formulas'] != 1 else ''}")
    tip = []
    if reads:
        tip.append("Reads from " + ", ".join(reads))
    if feeds:
        tip.append("Feeds " + ", ".join(feeds))
    tip = (". ".join(tip) or "Not linked to other tabs") + ". Click to open."
    return {"name": n, "sub": " · ".join(sub), "fill": fill, "dash": t["state"] != "visible",
            "link": n, "x": x, "y": y, "tip": tip[:250], "white": _dark(fill)}


def layout(m, tab_types=None):
    """Positions (px, from the map's top-left) for boxes, lines and headings."""
    tt = tab_types or {}
    tabs = {t["name"]: t for t in m["tabs"] if t["role"] != "divider" and tt.get(t["name"]) != "divider"}
    kind = {n: tt.get(n) or ROLE_TO_TYPE.get(t["role"]) for n, t in tabs.items()}
    # checks and admin tabs, and hidden tabs that feed nothing (old working), stay out of the flow
    feeds_out = {e["from"] for e in m["edges"]}
    admin = {n for n in tabs if kind[n] == "control"
             or (tabs[n]["state"] != "visible" and n not in feeds_out)}
    edges = [e for e in m["edges"] if e["from"] in tabs and e["to"] in tabs
             and e["from"] not in admin and e["to"] not in admin]
    ext_edges = [e for e in m.get("external_edges", []) if e["to"] in tabs and e["to"] not in admin]
    shown = sorted(edges, key=lambda e: -e["formulas"])[:MAX_LINKS]
    shown_ext = sorted(ext_edges, key=lambda e: -e["formulas"])[:MAX_EXT_LINKS]
    hidden_links = (len(edges) - len(shown)) + (len(ext_edges) - len(shown_ext))

    linked = {e["from"] for e in edges} | {e["to"] for e in edges} | {e["to"] for e in ext_edges}
    flow = [n for n in tabs if n in linked and n not in admin]
    loose = [n for n in tabs if n not in flow]
    order = {t["name"]: i for i, t in enumerate(m["tabs"])}

    # columns: external files first (if any), then one per flow step
    layers = sorted({tabs[n]["layer"] for n in flow})
    files = sorted({e["file"] for e in ext_edges},
                   key=lambda f: -sum(e["formulas"] for e in ext_edges if e["file"] == f))
    columns = ([["files", files]] if files else []) + \
        [[L, sorted([n for n in flow if tabs[n]["layer"] == L], key=order.get)] for L in layers]
    col_of = {}
    for ci, (_, members) in enumerate(columns):
        for n in members:
            col_of[n] = ci

    # order boxes in each column by where their links come from and go to (fewer crossings)
    links = [(e["from"], e["to"]) for e in edges] + [(e["file"], e["to"]) for e in ext_edges]
    for _ in range(3):
        for sweep in (range(1, len(columns)), range(len(columns) - 2, -1, -1)):
            for ci in sweep:
                pos = {n: i for _, mem in columns for i, n in enumerate(mem)}

                def bary(n):
                    nb = [pos[a] for a, b in links if b == n and a in pos] + \
                         [pos[b] for a, b in links if a == n and b in pos]
                    return sum(nb) / len(nb) if nb else pos[n]
                columns[ci][1] = sorted(columns[ci][1], key=bary)

    allshown = [(e["from"], e["to"], e["formulas"], False) for e in shown] + \
               [(e["file"], e["to"], e["formulas"], True) for e in shown_ext]
    n_skips = sum(1 for a, b, _, _ in allshown if col_of[b] - col_of[a] != 1)
    lanes_h = n_skips * LANE + (10 if n_skips else 0)
    top = HEAD_H + lanes_h
    rows_max = max([len(mem) for _, mem in columns] or [0])
    flow_h = rows_max * BOX_H + max(0, rows_max - 1) * ROW_GAP

    boxes, heads, lines, xy = [], [], [], {}
    for ci, (key, members) in enumerate(columns):
        x = ci * (BOX_W + COL_GAP)
        if key == "files":
            heads.append((x, 0, "Other files"))
        else:
            step = layers.index(key) + 1
            heads.append((x, 0, f"Step {step}" + (" · inputs" if step == 1 else "")))
        for i, n in enumerate(members):
            y = top + i * (BOX_H + ROW_GAP)
            xy[n] = (x, y)
            if key == "files":
                boxes.append({"name": n, "sub": "Another file", "fill": "FFFFFF", "dash": True, "link": None,
                              "x": x, "y": y, "tip": f"Linked file: {n}", "white": False})
            else:
                boxes.append(tab_box(n, tabs[n], kind[n], x, y, edges, ext_edges))

    per_row = max(1, len(columns) or 4)
    loose_y = top + flow_h + (36 if flow else 0)
    if loose:
        heads.append((0, loose_y - 22, "Not part of the flow"))
        for i, n in enumerate(sorted(loose, key=order.get)):
            x = (i % per_row) * (BOX_W + COL_GAP)
            y = loose_y + (i // per_row) * (BOX_H + ROW_GAP)
            boxes.append(tab_box(n, tabs[n], kind[n], x, y, edges, ext_edges))
        n_rows = -(-len(loose) // per_row)
        height = loose_y + n_rows * BOX_H + (n_rows - 1) * ROW_GAP
    else:
        height = top + flow_h
    width = max(len(columns), 1) * BOX_W + max(0, len(columns) - 1) * COL_GAP
    if loose:
        width = max(width, min(len(loose), per_row) * (BOX_W + COL_GAP) - COL_GAP)

    # line weights: three widths by formula count
    counts = sorted(k for _, _, k, _ in allshown)

    def weight(k):
        if len(counts) < 3:
            return 1.5
        lo, hi = counts[len(counts) // 3], counts[2 * len(counts) // 3]
        return 0.75 if k < lo else (1.5 if k < hi else 2.75)

    # ports: spread links along a box's edge, ordered by the height of the other end
    outs, ins = defaultdict(list), defaultdict(list)
    for a, b, _, _ in allshown:
        outs[a].append(b)
        ins[b].append(a)
    for n in outs:
        outs[n].sort(key=lambda o: xy[o][1])
    for n in ins:
        ins[n].sort(key=lambda o: xy[o][1])

    def port(n, other, side):
        lst = outs[n] if side == "out" else ins[n]
        x, y = xy[n]
        return (x + BOX_W if side == "out" else x, y + (lst.index(other) + 1) * BOX_H / (len(lst) + 1))

    gap_out, gap_in, lane_i = defaultdict(int), defaultdict(int), 0
    for a, b, k, ext in sorted(allshown, key=lambda z: (col_of[z[0]], xy[z[0]][1], xy[z[1]][1])):
        p0, p1 = port(a, b, "out"), port(b, a, "in")
        ca, cb = col_of[a], col_of[b]
        g1 = p0[0] + 12 + (gap_out[ca] % 6) * 7          # stagger lines sharing a gap
        gap_out[ca] += 1
        if cb - ca == 1:                                   # next column: across the gap between them
            pts = [p0, (g1, p0[1]), (g1, p1[1]), p1]
        else:                                              # skips a step (or goes back): round the top
            lane = top - 8 - lane_i * LANE
            lane_i += 1
            g2 = p1[0] - 12 - (gap_in[cb] % 6) * 7
            gap_in[cb] += 1
            pts = [p0, (g1, p0[1]), (g1, lane), (g2, lane), (g2, p1[1]), p1]
        lines.append({"pts": pts, "w": weight(k), "dash": ext})
    return {"boxes": boxes, "lines": lines, "heads": heads, "width": width + 4, "height": height + 4,
            "hidden_links": hidden_links, "files": files}


if __name__ == "__main__":
    import argparse
    ap = argparse.ArgumentParser(description="Print the flow map layout")
    ap.add_argument("map_json")
    ap.add_argument("--types")
    ns = ap.parse_args()
    lay = layout(json.load(open(ns.map_json)), json.load(open(ns.types)) if ns.types else None)
    for b in lay["boxes"]:
        print(f"box  {b['name']:20} at {b['x']:5.0f},{b['y']:5.0f}  {b['sub']}")
    print(f"{len(lay['lines'])} lines, {lay['hidden_links']} smaller links not drawn, "
          f"{lay['width']}x{lay['height']} px")
