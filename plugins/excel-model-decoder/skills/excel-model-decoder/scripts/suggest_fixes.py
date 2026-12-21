#!/usr/bin/env python3
"""
List the fixes that would make a workbook easier to read and safer to use.

Usage:
    python suggest_fixes.py <workbook.xlsx> <analysis.json> <map.json> <fixes.json> [--previous decisions.json]

analysis.json must have tab_types filled in. Writes fixes.json: a list of fixes,
each with an id, group, where, problem, fix, how ("auto" = fix.py applies it,
"claude" = Claude does it by hand, "you" = needs the user) and a spec that fix.py
reads. Review it before passing it to apply.py --fixes: rename the input labels
to plain English, drop anything that isn't worth suggesting, and add checks or
readability fixes the script can't see (see SKILL.md).

--previous carries over Yes/No answers from an earlier round (fix.py writes it),
so a fix someone declined comes back pre-marked No.
"""
import json
import re
import sys
from collections import defaultdict
from pathlib import Path

import openpyxl
from openpyxl.formula.translate import Translator
from openpyxl.utils import column_index_from_string, get_column_letter

sys.path.insert(0, str(Path(__file__).resolve().parent))
from analyse import tokens, buried_tokens  # noqa: E402
from apply import compress  # noqa: E402
from package import quote_sheet  # noqa: E402

GROUPS = {
    "move_hardcode": "Move numbers typed inside formulas into input cells",
    "align_formula": "Formulas out of step with their row",
    "unhide_tab": "Hidden tabs",
    "add_check": "Checks to add",
    "manual": "Harder to follow: worth simplifying",
}
TYPE_LABEL = {"move_hardcode": "Hard-code", "align_formula": "Rogue formula", "unhide_tab": "Hidden tab",
              "add_check": "Check", "manual": "Readability"}


def rc(coord):
    m = re.match(r"([A-Z]+)(\d+)", coord)
    return int(m.group(2)), column_index_from_string(m.group(1))


def row_label(ws, r, c):
    for cc in range(c - 1, 0, -1):
        v = ws.cell(r, cc).value
        if isinstance(v, str) and not v.startswith("="):
            return v.strip()
    return ""


def key_of(f):
    s = f["spec"]
    return "|".join(str(x) for x in (f["type"], f["where"], s.get("number", ""), s.get("name", "")))


def suggest(path, a, m):
    wb = openpyxl.load_workbook(path)
    tt = a["tab_types"]
    visible = {ws.title for ws in wb.worksheets if ws.sheet_state == "visible"}
    target = next((n for n in a["sheet_order"] if tt.get(n) == "input" and n in visible), None)
    model_tabs = [n for n in a["sheet_order"] if tt.get(n) not in ("control", "divider")]
    have_checks = set()
    if "Checks" in wb.sheetnames:
        have_checks = {r[0] for r in wb["Checks"].iter_rows(min_col=2, max_col=2, values_only=True) if r[0]}
    fixes = []

    # 1. numbers typed inside formulas -> input cells
    for sheet in model_tabs:
        ws = wb[sheet]
        groups = defaultdict(list)
        for coord, d in a["sheets"][sheet]["cells"].items():
            if d["cat"] != "buried":
                continue
            toks = tokens(d["f"])
            for t in buried_tokens(toks or []):
                r, c = rc(coord)
                groups[(d.get("shape"), t.value, r if d.get("shape") else coord)].append(coord)
        for (shape, num, _), cells in groups.items():
            cells = sorted(set(cells), key=lambda x: (rc(x)[0], rc(x)[1]))
            r, c = rc(cells[0])
            label = row_label(ws, r, c)
            f0 = a["sheets"][sheet]["cells"][cells[0]]["f"]
            n = len(cells)
            dest = target or "a new Inputs tab"
            fixes.append({
                "type": "move_hardcode", "how": "auto",
                "where": f"{quote_sheet(sheet)}!{compress(cells)}",
                "problem": f"{num} is typed inside {'this formula' if n == 1 else f'{n} formulas'} "
                           f"({f0}{', and the rest of the row' if n > 1 else ''}). It's easy to miss when the "
                           "assumption changes.",
                "fix": f"Put {num} in a labelled input cell on {dest} and point "
                       f"{'the formula' if n == 1 else 'the formulas'} at it.",
                "spec": {"sheet": sheet, "cells": cells, "number": num, "target": target,
                         "label": f"{label} - {num}" if label else f"Assumption {num}"},
            })

    # 2. formulas out of step with their row -> use the row's pattern
    for sheet in model_tabs:
        cells = a["sheets"][sheet]["cells"]
        for coord, d in cells.items():
            if d["cat"] != "inconsistent":
                continue
            r, c = rc(coord)
            src = None
            for cc in (c - 1, c + 1, c - 2, c + 2):
                nb = cells.get(f"{get_column_letter(cc)}{r}") if cc > 0 else None
                if nb and nb.get("f") and nb["cat"] not in ("inconsistent",):
                    src = (f"{get_column_letter(cc)}{r}", nb["f"])
                    break
            if not src:
                continue
            new = Translator(src[1], origin=src[0]).translate_formula(coord)
            fixes.append({
                "type": "align_formula", "how": "auto", "where": f"{quote_sheet(sheet)}!{coord}",
                "problem": f"{d.get('f')} doesn't match the formulas either side of it ({d.get('why', '')}).",
                "fix": f"Replace it with {new}, the same pattern as the rest of the row. If the difference is a "
                       "deliberate one-off adjustment, say No and give it its own labelled row instead.",
                "spec": {"sheet": sheet, "cell": coord, "formula": new},
            })

    # 3. hidden tabs
    for ws in wb.worksheets:
        if ws.sheet_state != "visible" and ws.title in a["sheet_order"]:
            fixes.append({
                "type": "unhide_tab", "how": "auto", "where": ws.title,
                "problem": f"{ws.title} is hidden, but the model uses it. Hidden workings are easy to miss.",
                "fix": f"Unhide {ws.title}.",
                "spec": {"sheet": ws.title},
            })

    # 4. checks
    ranges = []
    for sheet in model_tabs:
        ws = wb[sheet]
        if ws.max_row < 2:
            continue
        ranges.append(f"SUMPRODUCT(--ISERROR({quote_sheet(sheet)}!$B$2:${get_column_letter(ws.max_column)}"
                      f"${ws.max_row}))")
    if ranges:
        fixes.append({
            "type": "add_check", "how": "auto", "where": "Checks",
            "problem": "Nothing flags it if an error value (#REF!, #DIV/0! and so on) appears anywhere in the model.",
            "fix": "Add a check that counts error values across every tab. It should be 0.",
            "spec": {"name": "No error values in the model", "formula": "+".join(ranges)},
        })
    for d in m.get("switches", []):
        opts = [o.strip() for o in str(d.get("options", "")).strip('"').split(",") if o.strip()]
        mm = re.match(r"^(.+)!\$?([A-Z]+)\$?(\d+)$", d["cells"].split(":")[0])
        if not opts or not mm:
            continue
        cell = f"{mm.group(1)}!${mm.group(2)}${mm.group(3)}"
        arr = "{" + ",".join('"' + o.replace('"', '""') + '"' for o in opts) + "}"
        fixes.append({
            "type": "add_check", "how": "auto", "where": "Checks",
            "problem": f"If someone types over the {d['label'] or 'switch'} dropdown, the model can quietly use "
                       "a value it doesn't expect.",
            "fix": f"Add a check that {cell.replace('$', '')} is one of: {', '.join(opts)}.",
            "spec": {"name": f"{d['label'] or 'Switch'} is a valid option",
                     "formula": f"IF(ISNUMBER(MATCH({cell},{arr},0)),0,1)"},
        })

    fixes = [f for f in fixes if not (f["type"] == "add_check" and f["spec"]["name"] in have_checks)]

    # 5. harder to follow: needs judgement
    for sheet in model_tabs:
        vol = [c for c, d in a["sheets"][sheet]["cells"].items()
               if d.get("f") and re.search(r"\b(INDIRECT|OFFSET)\(", d["f"], re.I)]
        if vol:
            ex = a["sheets"][sheet]["cells"][vol[0]]["f"]
            fixes.append({
                "type": "manual", "how": "claude", "where": f"{quote_sheet(sheet)}!{compress(vol)}",
                "problem": f"INDIRECT or OFFSET builds its reference while the model runs (e.g. {ex}), so you "
                           "can't trace it, it breaks silently if tabs are renamed, and it slows the workbook.",
                "fix": "Replace with a direct reference or INDEX/MATCH that does the same job.",
                "spec": {"sheet": sheet, "cells": vol, "kind": "indirect"},
            })
    for t in m["tabs"]:
        for coord, n in t.get("long_formulas", [])[:3]:
            if n < 150:
                continue
            fixes.append({
                "type": "manual", "how": "claude", "where": f"{quote_sheet(t['name'])}!{coord}",
                "problem": f"A {n}-character formula is hard to check or change.",
                "fix": "Break it into labelled steps on helper rows.",
                "spec": {"sheet": t["name"], "cells": [coord], "kind": "long_formula"},
            })
    if any(r["what"].lower().startswith("external") for r in m.get("risks", [])):
        fixes.append({
            "type": "manual", "how": "you", "where": "Whole workbook",
            "problem": "The model pulls figures from other files, which break if those files move or change.",
            "fix": "Paste the linked figures in as inputs, or document where each link points and who updates it.",
            "spec": {"kind": "external_links"},
        })

    for i, f in enumerate(fixes, start=1):
        f["id"] = f"F{i:02d}"
        f["group"] = GROUPS[f["type"]]
        f["type_label"] = TYPE_LABEL[f["type"]]
        f["key"] = key_of(f)
    return fixes


if __name__ == "__main__":
    import argparse
    ap = argparse.ArgumentParser(description="Suggest fixes for a workbook.")
    ap.add_argument("workbook")
    ap.add_argument("analysis")
    ap.add_argument("map_json")
    ap.add_argument("out")
    ap.add_argument("--previous", help="decisions.json from fix.py: carry over earlier Yes/No answers")
    ns = ap.parse_args()
    a = json.load(open(ns.analysis))
    if any(v is None for v in a["tab_types"].values()):
        sys.exit("Fill in tab_types in analysis.json first.")
    fixes = suggest(ns.workbook, a, json.load(open(ns.map_json)))
    if ns.previous:
        prev = json.load(open(ns.previous))
        for f in fixes:
            if key_of(f) in prev:
                f["adopt"] = prev[key_of(f)]
    json.dump(fixes, open(ns.out, "w"), indent=1)
    for f in fixes:
        print(f"{f['id']}  {f['type_label']:13} {f['how']:6} {f['where']:28} {f['fix'][:70]}")
