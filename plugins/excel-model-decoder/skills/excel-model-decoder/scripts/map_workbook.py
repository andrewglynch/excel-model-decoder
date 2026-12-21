#!/usr/bin/env python3
"""
Map how a workbook fits together, for someone who has never seen it.

Usage:
    python map_workbook.py <workbook.xlsx> <out_dir> [--no-checks]

Writes, in <out_dir>:
    map.md     human-readable map: tabs, flow, inputs, switches, outputs, risks
    map.json   the same facts, structured (apply.py can turn it into a Model map tab)
    flow.mmd   Mermaid flowchart of how data moves between tabs

Read-only: the workbook is never changed.

--no-checks skips the formula-quality checks (buried numbers, inconsistent
formulas) borrowed from analyse.py. Use it for very large workbooks if the
full run is slow.
"""
import json
import os
import re
import sys
from collections import Counter, defaultdict
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))
import palette as P  # noqa: E402
from openpyxl.utils import column_index_from_string  # noqa: E402
from workbook_graph import (BLIND, ERRORS, LOOKUPS, VOLATILE, Workbook, a1, box_a1,  # noqa: E402
                            formula_text, is_number, qs)

MAX_LIST = 25
RESULT_WORDS = re.compile(r"total|net|profit|ebitda|ebit|margin|cash|npv|irr|balance|closing|"
                          r"revenue|income|surplus|deficit|result|summary|payback|value|dscr|return",
                          re.I)


# ---- per-tab profile -----------------------------------------------------------
def profile_tab(W, name):
    ws = W.wb[name]
    cells = W.cells[name]
    n_formula = n_input = n_text = 0
    for (r, c), cell in cells.items():
        v = cell.value
        if formula_text(v):
            n_formula += 1
        elif is_number(v) or cell.is_date:
            n_input += 1
        elif isinstance(v, str):
            n_text += 1
    # title: first text in the top-left area
    title = ""
    for (r, c) in sorted(cells):
        v = cells[(r, c)].value
        if r <= 4 and isinstance(v, str) and not formula_text(v):
            title = v.strip()
            break
    # row labels: leftmost text cell per row, first few dozen rows that carry numbers
    labels, seen = [], set()
    by_row = defaultdict(list)
    for (r, c) in cells:
        by_row[r].append(c)
    for r in sorted(by_row):
        cols = sorted(by_row[r])
        first = cells[(r, cols[0])].value
        has_num = any(formula_text(cells[(r, c)].value) or is_number(cells[(r, c)].value) for c in cols)
        if isinstance(first, str) and not formula_text(first) and has_num and first.strip() not in seen:
            seen.add(first.strip())
            labels.append(first.strip())
        if len(labels) >= 30:
            break
    # header row: first row in the top 15 with 3+ text / year / date cells
    header = []
    for r in sorted(by_row)[:15]:
        row = [cells[(r, c)] for c in sorted(by_row[r])]
        hd = [x for x in row if (isinstance(x.value, str) and not formula_text(x.value)) or x.is_date
              or (isinstance(x.value, int) and 1990 <= x.value <= 2100)
              or (formula_text(x.value) and W.date_formula(name, x.row, x.column))]
        if len(hd) >= 3:
            def show(x):
                v = W.date_value(name, x.row, x.column) if formula_text(x.value) else x.value
                return v.strftime("%b %Y") if hasattr(v, "strftime") else str(v)
            vals = [show(x) for x in hd]
            header = vals[:6] + (["...", vals[-1]] if len(vals) > 7 else vals[6:7])
            break
    # cached errors
    errors = []
    if W.vals is not None:
        for (r, c) in cells:
            v = W.value(name, r, c)
            if isinstance(v, str) and v in ERRORS:
                errors.append((a1(r, c), v))
    funcs = Counter()
    long_f = []
    for (sh, r, c), f in W.formulas.items():
        if sh != name:
            continue
        for fn in W.funcs[(sh, r, c)]:
            funcs[fn] += 1
        if len(f) > 250:
            long_f.append((a1(r, c), len(f)))
    validations = []
    for dv in ws.data_validations.dataValidation:
        if dv.type == "list":
            validations.append({"cells": str(dv.sqref), "source": dv.formula1})
    return {
        "name": name, "state": ws.sheet_state, "used_range": ws.dimensions,
        "title": title, "header": header, "row_labels": labels,
        "formulas": n_formula, "inputs": n_input, "text": n_text,
        "merged": len(ws.merged_cells.ranges), "conditional_formats": len(ws.conditional_formatting),
        "errors": errors, "volatile": {k: v for k, v in funcs.items() if k in VOLATILE},
        "lookups": {k: v for k, v in funcs.items() if k in LOOKUPS},
        "long_formulas": sorted(long_f, key=lambda x: -x[1])[:5],
        "dropdowns": validations,
    }


# ---- tab flow --------------------------------------------------------------------
def scc(nodes, edges):
    """Tarjan: list of strongly connected components."""
    adj = defaultdict(list)
    for (a, b) in edges:
        adj[a].append(b)
    index, low, stack, on, out, i = {}, {}, [], set(), [], [0]

    def visit(v):
        index[v] = low[v] = i[0]
        i[0] += 1
        stack.append(v)
        on.add(v)
        for w in adj[v]:
            if w not in index:
                visit(w)
                low[v] = min(low[v], low[w])
            elif w in on:
                low[v] = min(low[v], index[w])
        if low[v] == index[v]:
            comp = []
            while True:
                w = stack.pop()
                on.discard(w)
                comp.append(w)
                if w == v:
                    break
            out.append(comp)

    sys.setrecursionlimit(10000)
    for n in nodes:
        if n not in index:
            visit(n)
    return out


def looks_like_divider(W, name, t):
    """A section divider tab: no formulas, almost empty, a divider-style name
    (arrows, dashes, ALL CAPS, "section", "start", "end")."""
    if t["formulas"] or len(W.cells.get(name, {})) > 6:
        return False
    caps = name.strip() == name.strip().upper() and any(ch.isalpha() for ch in name)
    return caps or bool(re.search(r"[<>=|#*~_]|-{2,}|\b(section|start|end|divider)\b", name, re.I))


CHECK_TAB = re.compile(r"^\s*(error\s+)?(checks?|controls?|admin)\s*$", re.I)


def check_tabs(W):
    """Tabs that only watch the model (a Checks tab and the like). They read from
    everywhere, so they are kept out of the flow: otherwise the real output tabs
    would stop looking like the end of the line."""
    return {n for n in W.sheets if CHECK_TAB.match(n)}


def flow(W, tabs, watchers=frozenset()):
    edges = Counter({k: v for k, v in W.tab_edges().items() if k[1] not in watchers})
    names = W.sheets
    comps = scc(names, edges)
    comp_of = {n: i for i, comp in enumerate(comps) for n in comp}
    cedges = {(comp_of[a], comp_of[b]) for (a, b) in edges if comp_of[a] != comp_of[b]}
    # longest-path layer on the condensed graph
    layer = {}

    def lay(ci):
        if ci in layer:
            return layer[ci]
        preds = [a for (a, b) in cedges if b == ci]
        layer[ci] = 0 if not preds else 1 + max(lay(p) for p in preds)
        return layer[ci]

    for ci in range(len(comps)):
        lay(ci)
    indeg, outdeg = Counter(), Counter()
    for (a, b) in edges:
        outdeg[a] += 1
        indeg[b] += 1
    roles = {}
    for n in names:
        t = tabs[n]
        mostly_inputs = t["inputs"] > t["formulas"]
        if n in watchers:
            roles[n] = "checks"
        elif not indeg[n] and not outdeg[n]:
            roles[n] = "divider" if looks_like_divider(W, n, t) else "standalone"
        elif not indeg[n]:
            roles[n] = "input" if mostly_inputs or not t["formulas"] else "source calculation"
        elif not outdeg[n]:
            roles[n] = "output"
        else:
            roles[n] = "calculation"
    loops = [sorted(c) for c in comps if len(c) > 1]
    return edges, {n: layer[comp_of[n]] for n in names}, roles, loops


def mermaid(W, edges, layers, roles, tabs):
    ids = {n: f"T{i}" for i, n in enumerate(W.sheets)}
    colour = {"input": P.TAB["input"], "source calculation": P.TAB["calculation"],
              "calculation": P.TAB["calculation"], "output": P.TAB["output"], "standalone": "FFFFFF",
              "divider": P.TAB["divider"], "checks": P.TAB["control"]}
    lines = ["flowchart LR"]
    for n in sorted(W.sheets, key=lambda x: (layers[x], W.sheets.index(x))):
        lab = n.replace('"', "'")
        if tabs[n]["state"] != "visible":
            lab += " (hidden)"
        lines.append(f'    {ids[n]}["{lab}"]')
    for (a, b), k in sorted(edges.items(), key=lambda x: -x[1]):
        lines.append(f"    {ids[a]} -->|{k}| {ids[b]}")
    ext = sorted({x.external for refs in W.refs.values() for x in refs if x.external})
    for i, e in enumerate(ext):
        lines.append(f'    X{i}[("External: {os.path.basename(e)}")]')
        users = sorted({k[0] for k, refs in W.refs.items() if any(x.external == e for x in refs)})
        for u in users:
            lines.append(f"    X{i} -.-> {ids[u]}")
    for role, hexcode in colour.items():
        cls = role.replace(" ", "_")
        text = "#fff" if sum(int(hexcode[i:i + 2], 16) for i in (0, 2, 4)) < 300 else "#000"
        lines.append(f"    classDef {cls} fill:#{hexcode},stroke:#595959,color:{text}")
    for n in W.sheets:
        lines.append(f"    class {ids[n]} {roles[n].replace(' ', '_')}")
    for n in W.sheets:
        if tabs[n]["state"] != "visible":
            lines.append(f"    style {ids[n]} stroke-dasharray: 5 5")
    return "\n".join(lines)


# ---- inputs, switches, outputs -----------------------------------------------------
def numfmt(W, sheet, r, c):
    """The cell's own number format ("General" if none), so the map can show values as the model does."""
    cell = W.cells.get(sheet, {}).get((r, c))
    return getattr(cell, "number_format", None) or "General"


def fmt(v, nf="General"):
    """Readable text for a value: percentages as %, money-sized numbers with commas and
    no more than 2 decimals, small numbers to 4 significant figures."""
    if v is None:
        return ""
    if isinstance(v, bool):
        return str(v)
    if isinstance(v, (int, float)) and "%" in (nf or ""):
        return f"{v:.1%}".replace(".0%", "%")
    if isinstance(v, float):
        if v.is_integer():
            return f"{int(v):,}"
        if abs(v) < 1:
            return f"{v:.4g}"
        return f"{v:,.2f}"
    if isinstance(v, int):
        return f"{v:,}"
    if hasattr(v, "strftime"):
        return v.strftime("%d %b %Y")
    s = str(v)
    return s if len(s) <= 40 else s[:37] + "..."


RECORD_COLUMN = 5   # this many typed inputs down one column = a list of records, shown as one entry


def key_inputs(W, dep, from_tabs, roles=None):
    out = []
    feeds = {a for (a, b) in W.tab_edges()}
    for sh in W.sheets:
        if W.wb[sh].sheet_state != "visible" and sh not in feeds:
            continue                     # a hidden tab nothing reads drives nothing
        for (r, c), cell in W.cells[sh].items():
            v = cell.value
            if formula_text(v) or not (is_number(v) or cell.is_date or isinstance(v, (str, bool))):
                continue
            k = dep.get((sh, r, c), 0)
            if not k:
                continue
            direct = (sh, r, c) in W.single_refd
            if isinstance(v, str) and not direct:   # text in a lookup table is data, not a driver
                continue
            out.append({"cell": f"{qs(sh)}!{a1(r, c)}", "label": W.label(sh, r, c),
                        "value": fmt(v, numfmt(W, sh, r, c)),
                        "raw": v if is_number(v) else None, "numfmt": numfmt(W, sh, r, c),
                        "used_by": k, "other_tabs": sorted(from_tabs.get((sh, r, c), [])), "direct": direct})
    # a column of per-record values (one row per person or item) is one input, labelled by its
    # column header: ranking it row by row buries the real drivers, and row labels can be names
    cols = defaultdict(list)
    for d in out:
        sh, ref = d["cell"].rsplit("!", 1)
        m = re.match(r"([A-Z]+)(\d+)", ref)
        cols[(sh, m.group(1))].append((int(m.group(2)), d))
    merged = []

    def record_list(sh, col, lst):
        """A list of records (one row per person or item) sits in a table with other
        input columns on the same rows; a block of assumptions has one value column. A
        column on an output tab, or one with formulas among its typed values, is not a list."""
        raw = sh.strip("'").replace("''", "'")
        if (roles or {}).get(raw) == "output":
            return False
        rows = [r for r, _ in lst]
        ci = column_index_from_string(col)
        if any((raw, r, ci) in W.formulas for r in range(min(rows), max(rows) + 1)):
            return False
        if len(lst) >= 20:
            return True
        rows = {r for r, _ in lst}
        for (sh2, col2), other in cols.items():
            if sh2 == sh and col2 != col and len(other) >= RECORD_COLUMN \
                    and len(rows & {r for r, _ in other}) >= 0.8 * min(len(rows), len(other)):
                return True
        return False

    for (sh, col), lst in cols.items():
        if len(lst) < RECORD_COLUMN or not record_list(sh, col, lst):
            merged += [d for _, d in lst]
            continue
        lst.sort(key=lambda x: x[0])
        first = lst[0][1]
        header = first["label"].split(" / ")[-1] if first["label"] else ""
        vals = {d["value"] for _, d in lst}
        merged.append({"cell": f"{sh}!{col}{lst[0][0]}:{col}{lst[-1][0]}",
                       "label": f"{header or 'Values'} (list of {len(lst)})",
                       "value": f"all {first['value']}" if len(vals) == 1 else f"{len(lst)} values",
                       "raw": None, "used_by": sum(d["used_by"] for _, d in lst),
                       "other_tabs": sorted(set().union(*[d["other_tabs"] for _, d in lst])),
                       "direct": any(d["direct"] for _, d in lst), "records": len(lst)})
    # a row of typed values across five or more columns (a monthly series, say) is one input
    rows_ = defaultdict(list)
    for d in merged:
        if d.get("records"):
            continue
        sh, ref = d["cell"].rsplit("!", 1)
        m = re.match(r"([A-Z]+)(\d+)$", ref)
        if m:
            rows_[(sh, int(m.group(2)))].append((column_index_from_string(m.group(1)), d))
    series = []
    for (sh, r), lst in rows_.items():
        if len(lst) < RECORD_COLUMN:
            continue
        lst.sort(key=lambda x: x[0])
        first = lst[0][1]
        row_lab = first["label"].split(" / ")[0] if first["label"] else ""
        series.append({"cell": f"{sh}!{lst[0][1]['cell'].rsplit('!', 1)[1]}:{lst[-1][1]['cell'].rsplit('!', 1)[1]}",
                       "label": f"{row_lab or 'Values'} ({len(lst)} columns)",
                       "value": f"{len(lst)} values", "raw": None,
                       "used_by": sum(d["used_by"] for _, d in lst),
                       "other_tabs": sorted(set().union(*[d["other_tabs"] for _, d in lst])),
                       "direct": any(d["direct"] for _, d in lst), "records": len(lst)})
        for _, d in lst:
            d["_drop"] = True
    merged = [d for d in merged if not d.get("_drop")] + series
    out = merged
    on_output = lambda d: (roles or {}).get(d["cell"].rsplit("!", 1)[0].strip("'").replace("''", "'")) \
        == "output"  # noqa: E731
    # typed numbers on output tabs (targets, budgets) come first: they drive the headline directly
    # lists and series rank by how much each value is used, not the total across all of them
    out.sort(key=lambda d: (not d["direct"], not on_output(d), -len(d["other_tabs"]),
                            -d["used_by"] / d.get("records", 1)))
    return out


def switches(W, tabs, dep):
    out = []
    for sh in W.sheets:
        for dv in tabs[sh]["dropdowns"]:
            for rng in dv["cells"].split():
                first = rng.split(":")[0]
                m = re.match(r"([A-Z]+)(\d+)", first)
                if not m:
                    continue
                r, c = int(m.group(2)), column_index_from_string(m.group(1))
                out.append({"cells": f"{qs(sh)}!{rng}", "label": W.label(sh, r, c),
                            "current": fmt(W.raw(sh, r, c)), "options": dv["source"],
                            "used_by": dep.get((sh, r, c), 0)})
    # CHOOSE / scenario-style selectors without a dropdown
    sel = Counter()
    for k, refs in W.refs.items():
        if "CHOOSE" in W.funcs[k] or ("INDEX" in W.funcs[k] and "MATCH" not in W.funcs[k]):
            f = W.formulas[k]
            m = re.search(r"(?:CHOOSE|INDEX)\(\s*([^,()]+)", f, re.I)
            if m and refs:
                sel[(k[0], m.group(1))] += 1
    known = {s["cells"] for s in out}
    for (sh, arg), n in sel.most_common(10):
        if n >= 3 and not any(arg.replace("$", "") in c for c in known):
            out.append({"cells": f"{qs(sh)}: {arg}", "label": "selector used in CHOOSE/INDEX",
                        "current": "", "options": "", "used_by": n})
    return out


NOT_HEADLINE = re.compile(r"\bcheck|\bdiff(erence)?\b|\bvariance to\b|\berror", re.I)


def value_cell(W, sh, r, run):
    """The cell whose value stands for a row of results: a total column if there is one
    (a SUM over the rest of the row, or a sum of every other cell in it), else the last."""
    if len(run) == 1:
        return run[0]
    others = set(run)
    for c in run:
        refs = [x for x in W.refs.get((sh, r, c), []) if not x.external and (x.sheet or sh) == sh and x.box]
        covered = set()
        for x in refs:
            if x.box[0] <= r <= x.box[2]:
                covered |= {cc for cc in range(x.box[1], x.box[3] + 1)}
        rest = others - {c}
        if rest and rest <= covered:
            return c
        # a total of the row's other cells even when they're not all formulas (e.g. typed targets)
        if covered and len(covered & set(range(min(run), max(run) + 1))) >= max(2, len(rest)):
            return c
    return run[-1]


def block_title(W, sh, r, c, c_min=0):
    """The title over a block of columns starting at column c: text above the block's
    column-header row, in the block's first column or just to its left (but right of the
    previous block, c_min), e.g. "Base" over C:E and "Increased headcount" over K:M."""
    cells = W.cells.get(sh, {})
    hr = None
    for rr in range(r - 1, max(0, r - 60), -1):          # the column-header row of this block
        cell = cells.get((rr, c))
        if cell is not None and isinstance(cell.value, str) and not formula_text(cell.value):
            hr = rr
            break
    if hr is None:
        return ""
    for rr in range(hr - 1, max(0, hr - 6), -1):
        for cc in range(c, max(c_min, c - 4), -1):
            cell = cells.get((rr, cc))
            if cell is not None and isinstance(cell.value, str) and not formula_text(cell.value) \
                    and len(cell.value) <= 40:
                return cell.value.strip()
    return ""


def key_outputs(W, roles, dep, from_tabs):
    picked = []
    for (sh, r, c), tabs_ in from_tabs.items():
        if (sh, r, c) in W.formulas:
            picked.append({"cell": f"{qs(sh)}!{a1(r, c)}", "label": W.label(sh, r, c),
                           "value": fmt(W.value(sh, r, c), numfmt(W, sh, r, c)), "read_by": sorted(tabs_),
                           "raw": W.value(sh, r, c) if is_number(W.value(sh, r, c)) else None,
                           "numfmt": numfmt(W, sh, r, c)})
    picked.sort(key=lambda d: (-len(d["read_by"]), d["cell"]))
    # end results: formulas on output (sink) tabs that no other tab reads; one line per row
    ends = []
    for sh in W.sheets:
        if roles[sh] not in ("output", "standalone"):
            continue
        rows = defaultdict(list)
        for (s, r, c) in W.formulas:
            if s == sh and not from_tabs.get((s, r, c)):
                rows[r].append(c)
        for r in sorted(rows):
            cols = sorted(rows[r])
            # side-by-side blocks on one row (a base case at C:E, an alternative at K:M) are
            # separate results: split where other cells on the row leave a gap of 2+ columns
            runs, cur = [], [cols[0]]
            for c in cols[1:]:
                if c - cur[-1] > 2:
                    runs.append(cur)
                    cur = [c]
                else:
                    cur.append(c)
            runs.append(cur)
            lab = W.row_label(sh, r, cols[0])
            for i, run in enumerate(runs):
                title = block_title(W, sh, r, run[0], runs[i - 1][-1] if i else 0) if len(runs) > 1 else ""
                vc = value_cell(W, sh, r, run)
                last = W.value(sh, r, vc)
                is_err = isinstance(last, str) and last.startswith("#")
                head = W.col_label(sh, r, vc)
                parts = [x for x in (title, head) if x and x != lab]
                ends.append({"tab": sh, "row": r, "cells": f"{qs(sh)}!{box_a1((r, run[0], r, run[-1]))}",
                             "cell": f"{qs(sh)}!{a1(r, vc)}",
                             "label": lab + (f" ({', '.join(parts)})" if parts else ""),
                             "last_value": fmt(last, numfmt(W, sh, r, vc)),
                             "raw": last if is_number(last) else None, "numfmt": numfmt(W, sh, r, vc),
                             "headline": bool(RESULT_WORDS.search(lab or "")) and not is_err
                             and not NOT_HEADLINE.search(lab or ""),
                             "hidden": W.wb[sh].sheet_state != "visible", "block": runs.index(run)})
    # visible tabs first, hidden scratch tabs last; the first (base) block before alternatives
    ends.sort(key=lambda d: (not d["headline"], d["hidden"], roles[d["tab"]] != "output",
                             d["block"], W.sheets.index(d["tab"]), d["row"]))
    return picked, ends


# ---- risks ---------------------------------------------------------------------------
def risks(W, tabs, loops, checks):
    out = []
    ext = Counter(x.external for refs in W.refs.values() for x in refs if x.external)
    if ext:
        out.append(("External links", "; ".join(f"{os.path.basename(k)} ({v} formulas)" for k, v in ext.items())
                    + ". Values come from other files and may be stale or broken if those files move."))
    # formulas reading another file's copy of a tab this workbook also has: changes here won't reach them
    same = Counter((k[0], x.sheet, os.path.basename(x.external)) for k, refs in W.refs.items() for x in refs
                   if x.external and x.sheet in W.sheets)
    if same:
        by = "; ".join(f"{tab}: {n} formula{'s' if n != 1 else ''} read {other} in {f}"
                       for (tab, other, f), n in same.most_common(8))
        out.insert(0, ("Reading another file's copy of a tab", by + ". This file has its own tab of the same name, "
                       "so changes made here won't reach those formulas. Usually a copy-between-files mistake."))
    if getattr(W, "show_objects", "all") in ("none", "placeholders"):
        out.append(("Pictures and shapes hidden", "This workbook is set to hide objects (Excel's 'For objects, show: "
                    "Nothing', usually an accidental Ctrl+6), so charts, pictures and buttons don't show. "
                    "Press Ctrl+6 in Excel to show them."))
    hidden = [f"{n} ({tabs[n]['state']})" for n in W.sheets if tabs[n]["state"] != "visible"]
    if hidden:
        out.append(("Hidden tabs", ", ".join(hidden) + ". Unhide to see everything the model uses."))
    errs = {n: tabs[n]["errors"] for n in W.sheets if tabs[n]["errors"]}
    feeds = {a for (a, b) in W.tab_edges()}
    dead = {n for n in W.sheets if tabs[n]["state"] != "visible" and n not in feeds}
    used = {n: e for n, e in errs.items() if n not in dead}
    unused = {n: e for n, e in errs.items() if n in dead}
    if used:
        out.append(("Error values showing", "; ".join(
            f"{n}: {len(e)} cells, e.g. {e[0][0]} {e[0][1]}" for n, e in used.items())))
    if unused:
        out.append(("Errors on tabs nothing reads", "; ".join(f"{n}: {len(e)} cells" for n, e in unused.items())
                    + ". These hidden tabs don't feed the model, so the errors don't reach any result."))
    personal = sorted({os.path.basename(p) for p in W.ext_files.values()
                       if re.search(r"-my\.sharepoint\.com/personal/|/Users/[^/]+/|OneDrive -|/OneDrive/|"
                                    r"\\Users\\|/Desktop/|/Downloads/", p.replace("\\", "/"), re.I)})
    if personal:
        out.append(("Links to personal storage", ", ".join(personal) + " sit in someone's personal OneDrive or "
                    "computer, so the links break for anyone else and when that person leaves."))
    blind = {n: {k: v for k, v in tabs[n]["volatile"].items() if k in BLIND} for n in W.sheets}
    blind = {n: v for n, v in blind.items() if v}
    if blind:
        out.append(("INDIRECT / OFFSET", "; ".join(f"{n}: " + ", ".join(f"{k} x{v}" for k, v in d.items())
                                                   for n, d in blind.items())
                    + ". These build references on the fly, so the map and trace can't see what they point at."))
    if loops:
        out.append(("Two-way tab links", "; ".join(" <-> ".join(l) for l in loops)
                    + ". These tabs feed each other, which makes the order of calculation harder to follow."))
    if W.iterative_calc:
        out.append(("Iterative calculation is ON", "The workbook allows circular references. "
                    "Check whether any circularity is deliberate (e.g. interest on average cash) or a mistake."))
    if W.calc_mode != "auto":
        out.append(("Calculation mode", f"Set to {W.calc_mode}. Press F9 before trusting any figure."))
    if W.has_vba:
        out.append(("Macros", "The file contains VBA. Some behaviour may be driven by code, not formulas."))
    bad_names = [n for n, t in W.name_text.items() if "#REF!" in (t or "")]
    if bad_names:
        out.append(("Broken named ranges", ", ".join(bad_names[:10])))
    unused = [n for n in W.name_text if W.name_used[n.split("!")[-1].lower()] == 0]
    if unused:
        out.append(("Unused named ranges", f"{len(unused)}, e.g. " + ", ".join(unused[:6])))
    longs = [(n, c, l) for n in W.sheets for c, l in tabs[n]["long_formulas"]]
    if longs:
        longs.sort(key=lambda x: -x[2])
        out.append(("Very long formulas", ", ".join(f"{qs(n)}!{c} ({l} chars)" for n, c, l in longs[:5])))
    if checks:
        b = {n: v["buried"] for n, v in checks.items() if v["buried"]}
        i = {n: v["inconsistent"] for n, v in checks.items() if v["inconsistent"]}
        if i:
            out.append(("Formulas out of step with their neighbours", "; ".join(f"{n}: {v}" for n, v in i.items())
                        + ". Run the repaint to see them highlighted in dark red."))
        if b:
            out.append(("Numbers typed inside formulas", "; ".join(f"{n}: {v}" for n, v in b.items())
                        + ". Assumptions hidden in formulas are easy to miss when inputs change."))
    return out


def run_checks(path):
    try:
        import analyse
        res = analyse.analyse(path)
    except Exception as e:  # never let the checks stop the map
        return {"_error": str(e)}
    out = {}
    for n, s in res["sheets"].items():
        cats = Counter(d["cat"] for d in s["cells"].values())
        out[n] = {"buried": cats.get("buried", 0), "inconsistent": cats.get("inconsistent", 0),
                  "examples": [f"{c}: {d.get('f', '')}" for c, d in s["cells"].items()
                               if d["cat"] in ("inconsistent", "buried")][:3]}
    return out


# ---- report ------------------------------------------------------------------------------
def build(path, do_checks=True):
    W = Workbook(path)
    tabs = {n: profile_tab(W, n) for n in W.sheets}
    watchers = check_tabs(W)
    edges, layers, roles, loops = flow(W, tabs, watchers)
    dep, from_tabs = W.dependents_count()
    from_tabs = defaultdict(set, {k: v - watchers for k, v in from_tabs.items() if v - watchers})
    inputs = key_inputs(W, dep, from_tabs, roles)
    sw = switches(W, tabs, dep)
    picked, ends = key_outputs(W, roles, dep, from_tabs)
    if do_checks and len(W.formulas) > 30000:
        print(f"Large workbook ({len(W.formulas):,} formulas): the formula checks can take a couple of minutes. "
              "Add --no-checks to skip them.", file=sys.stderr, flush=True)
    checks = run_checks(path) if do_checks else {}
    if "_error" in checks:
        checks_err, checks = checks["_error"], {}
    else:
        checks_err = None
    rk = risks(W, tabs, loops, checks)
    names = [{"name": n, "refers_to": t, "uses": W.name_used[n.split("!")[-1].lower()]}
             for n, t in W.name_text.items()]
    return {
        "file": os.path.basename(path),
        "summary": {"tabs": len(W.sheets), "hidden_tabs": sum(1 for t in tabs.values() if t["state"] != "visible"),
                    "formulas": len(W.formulas), "inputs": sum(t["inputs"] for t in tabs.values()),
                    "named_ranges": len(W.name_text), "pivot_tables": W.pivot_count, "charts": W.chart_count,
                    "excel_tables": W.table_count, "macros": W.has_vba, "iterative_calc": W.iterative_calc,
                    "has_cached_values": W.vals is not None},
        "tabs": [dict(tabs[n], role=roles[n], layer=layers[n],
                      reads_from=sorted({a for (a, b) in edges if b == n}),
                      feeds=sorted({b for (a, b) in edges if a == n})) for n in W.sheets],
        "edges": [{"from": a, "to": b, "formulas": k} for (a, b), k in edges.most_common()],
        "external_edges": [{"file": f, "to": t, "formulas": k} for (f, t), k in Counter(
            (os.path.basename(x.external), key[0]) for key, refs in W.refs.items()
            for x in {(r.external, r.sheet): r for r in refs if r.external}.values()).most_common()],
        "loops": loops, "key_inputs": inputs[:60], "switches": sw,
        "outputs_picked_up": picked[:60], "end_results": ends[:80],
        "named_ranges": names, "risks": [{"what": a, "detail": b} for a, b in rk],
        "checks": checks, "checks_error": checks_err,
        "mermaid": mermaid(W, edges, layers, roles, tabs),
    }


def md(m):
    s = m["summary"]
    L = [f"# Workbook map: {m['file']}", ""]
    L.append(f"{s['tabs']} tabs ({s['hidden_tabs']} hidden), {s['formulas']:,} formulas, "
             f"{s['inputs']:,} typed numbers/dates, {s['named_ranges']} named ranges, "
             f"{s['pivot_tables']} pivot tables, {s['charts']} charts, {s['excel_tables']} Excel tables. "
             f"Macros: {'yes' if s['macros'] else 'no'}.")
    if not s["has_cached_values"]:
        L.append("No cached values available, so values below may be blank.")
    L += ["", "## Tabs in flow order", "",
          "| Step | Tab | Role (inferred) | Title / what it looks like | Reads from | Feeds | Formulas | Inputs |",
          "|---|---|---|---|---|---|---|---|"]
    for t in sorted(m["tabs"], key=lambda t: (t["layer"], [x["name"] for x in m["tabs"]].index(t["name"]))):
        hid = " (hidden)" if t["state"] != "visible" else ""
        desc = t["title"] or ""
        if t["header"]:
            desc += f" | columns: {', '.join(t['header'])}"
        L.append(f"| {t['layer'] + 1} | {t['name']}{hid} | {t['role']} | {desc} | "
                 f"{', '.join(t['reads_from']) or '-'} | {', '.join(t['feeds']) or '-'} | "
                 f"{t['formulas']:,} | {t['inputs']:,} |")
    L += ["", "## Row labels by tab (what each tab is about)", ""]
    for t in m["tabs"]:
        if t["row_labels"]:
            L.append(f"- **{t['name']}**: " + "; ".join(t["row_labels"][:20]))
    L += ["", "## Flow diagram (Mermaid)", "", "```mermaid", m["mermaid"], "```", ""]
    L += ["## Key inputs (typed values that drive formulas, most widely used first)", "",
          "| Cell | Label | Value | Formulas using it | Other tabs using it |", "|---|---|---|---|---|"]
    for d in m["key_inputs"][:MAX_LIST]:
        L.append(f"| {d['cell']} | {d['label']} | {d['value']} | {d['used_by']} | {', '.join(d['other_tabs']) or '-'} |")
    if m["switches"]:
        L += ["", "## Switches and dropdowns (scenario selectors)", "",
              "| Cells | Label | Current | Options | Formulas using it |", "|---|---|---|---|---|"]
        for d in m["switches"]:
            L.append(f"| {d['cells']} | {d['label']} | {d['current']} | {d['options']} | {d['used_by']} |")
    L += ["", "## Results handed between tabs (outputs picked up elsewhere)", "",
          "| Cell | Label | Value | Read by |", "|---|---|---|---|"]
    for d in m["outputs_picked_up"][:MAX_LIST]:
        L.append(f"| {d['cell']} | {d['label']} | {d['value']} | {', '.join(d['read_by'])} |")
    L += ["", "## End results (formulas on the final tabs, one line per row)", "",
          "| Cells | Label | Last value | Looks like a headline |", "|---|---|---|---|"]
    for d in m["end_results"][:40]:
        L.append(f"| {d['cells']} | {d['label']} | {d['last_value']} | {'yes' if d['headline'] else ''} |")
    if m["named_ranges"]:
        L += ["", "## Named ranges", "", "| Name | Refers to | Times used |", "|---|---|---|"]
        for d in m["named_ranges"][:40]:
            L.append(f"| {d['name']} | {d['refers_to']} | {d['uses']} |")
    L += ["", "## Things to watch", ""]
    for r in m["risks"] or [{"what": "Nothing obvious", "detail": "No structural red flags found."}]:
        L.append(f"- **{r['what']}**: {r['detail']}")
    if m["checks_error"]:
        L.append(f"- Formula checks could not run: {m['checks_error']}")
    L += ["", "_Roles, labels and headline results are inferred automatically. Check them against the workbook._"]
    return "\n".join(L)


if __name__ == "__main__":
    args = [a for a in sys.argv[1:] if not a.startswith("--")]
    if len(args) != 2:
        sys.exit(__doc__)
    src, out_dir = args
    os.makedirs(out_dir, exist_ok=True)
    m = build(src, do_checks="--no-checks" not in sys.argv)
    with open(os.path.join(out_dir, "map.json"), "w") as fh:
        json.dump(m, fh, indent=1, default=str)
    with open(os.path.join(out_dir, "map.md"), "w") as fh:
        fh.write(md(m))
    with open(os.path.join(out_dir, "flow.mmd"), "w") as fh:
        fh.write(m["mermaid"])
    print(f"Mapped {m['summary']['tabs']} tabs, {m['summary']['formulas']:,} formulas -> {out_dir}/map.md")
    for t in sorted(m["tabs"], key=lambda t: t["layer"]):
        print(f"  step {t['layer'] + 1}: {t['name']!r:32} {t['role']:18} reads {t['reads_from']}")
    print(f"  {len(m['risks'])} things to watch")
