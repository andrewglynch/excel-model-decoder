#!/usr/bin/env python3
"""
List the fixes that would make a workbook easier to read and safer to use, most useful first.

Usage:
    python suggest_fixes.py <workbook.xlsx> <analysis.json> <map.json> <fixes.json>
        [--types types.json] [--overrides overrides.json] [--target "Inputs"] [--previous decisions.json]

Tab types must be set (in --types or in analysis.json). Overrides are respected: a
cell overridden away from "inconsistent" or "buried" gets no fix.

Writes fixes.json: a list ranked by impact, numbered F01, F02, ... in that order.
apply.py shows the top 10 on the Suggested fixes tab by default. Each fix has an
id, group, where, problem, fix, how ("auto" = fix.py applies it, "claude" = Claude
does it by hand, "you" = needs the user), a score, and a spec that fix.py reads.

Review it before passing it to apply.py --fixes: rename the input labels to plain
English, check repoint fixes (see SKILL.md), drop anything not worth suggesting,
and add model-specific checks.

--target: the tab that numbers moved out of formulas go to. Default: an input tab
named like "Inputs" or "Assumptions", else the first input tab. Say which in the
report, so the user can change it.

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
from analyse import tokens, buried_tokens, normalise  # noqa: E402
from apply import compress  # noqa: E402
import package as PK  # noqa: E402
from package import quote_sheet  # noqa: E402

GROUPS = {
    "repoint_external": "Formulas reading another file's copy of a tab",
    "align_formula": "Formulas out of step with their neighbours",
    "move_hardcode": "Numbers typed inside formulas",
    "unit_conversion": "Unit conversions inside formulas",
    "add_check": "Checks to add",
    "unhide_tab": "Hidden tabs",
    "manual": "Worth simplifying",
}
TYPE_LABEL = {"move_hardcode": "Hard-code", "align_formula": "Rogue formula", "unhide_tab": "Hidden tab",
              "add_check": "Check", "manual": "Readability", "repoint_external": "External copy",
              "unit_conversion": "Units"}
UNIT_DIVISORS = {1000.0: ("thousands", '#,##0,;(#,##0,);"-"'),
                 1000000.0: ("millions", '#,##0.0,,;(#,##0.0,,);"-"')}
EXT_REF = re.compile(r"'?\[(\d+)\]((?:[^'!\[\]]|'')+)'?!")
ERRORS = {"#NULL", "#DIV", "#VALUE", "#REF", "#NAME", "#NUM", "#N/A", "#SPILL", "#CALC"}


def rc(coord):
    m = re.match(r"\$?([A-Z]+)\$?(\d+)", coord)
    return int(m.group(2)), column_index_from_string(m.group(1))


def row_label(ws, r, c):
    for cc in range(c - 1, 0, -1):
        v = ws.cell(r, cc).value
        if isinstance(v, str) and not v.startswith("="):
            return v.strip()
    return ""


def col_header(ws, r, c):
    for rr in range(r - 1, 0, -1):
        v = ws.cell(rr, c).value
        if isinstance(v, str) and not v.startswith("=") and len(v) <= 40:
            return v.strip()
    return ""


def key_of(f):
    s = f["spec"]
    nums = ",".join(n["number"] for n in s.get("numbers", [])) or str(s.get("number", ""))
    return "|".join(str(x) for x in (f["type"], f["where"], nums, s.get("name", "")))


def choose_target(a, wb, explicit=None):
    if explicit:
        return explicit
    tt = a["tab_types"]
    inputs = [n for n in a["sheet_order"] if tt.get(n) == "input" and wb[n].sheet_state == "visible"]
    named = [n for n in inputs if re.search(r"input|assumption", n, re.I)]
    return (named or inputs or [None])[0]


def suggest(path, a, m, target=None):
    wb = openpyxl.load_workbook(path)
    vals = openpyxl.load_workbook(path, data_only=True)
    tt = a["tab_types"]
    target = choose_target(a, wb, target)
    ext_names = PK.external_files(path)
    feeds = defaultdict(set)
    for e in m["edges"]:
        feeds[e["from"]].add(e["to"])
    unused_hidden = [n for n in a["sheet_order"] if wb[n].sheet_state != "visible"
                     and not feeds.get(n) and tt.get(n) != "output"]
    model_tabs = [n for n in a["sheet_order"] if tt.get(n) not in ("control", "divider") and n not in unused_hidden]
    have_checks = set()
    if "Checks" in wb.sheetnames:
        have_checks = {r[0] for r in wb["Checks"].iter_rows(min_col=2, max_col=2, values_only=True) if r[0]}

    def matters(sheet):            # tabs whose numbers reach other tabs or are the answer
        return bool(feeds.get(sheet)) or tt.get(sheet) == "output"

    fixes = []

    # 1. formulas reading another file's copy of a tab that exists in this workbook
    same_name_hits = 0
    for sheet in model_tabs:
        hits = defaultdict(list)
        for coord, d in a["sheets"][sheet]["cells"].items():
            for mm in EXT_REF.finditer(str(d.get("f") or "")):
                tab = mm.group(2).replace("''", "'")
                if tab in wb.sheetnames:
                    hits[(mm.group(1), tab)].append(coord)
        for (idx, tab), cells in hits.items():
            cells = sorted(set(cells), key=rc)
            fname = ext_names.get(idx, f"external file {idx}")
            n = len(cells)
            same_name_hits += n
            fixes.append({
                "type": "repoint_external", "how": "claude",
                "where": f"{quote_sheet(sheet)}!{compress(cells)}",
                "problem": f"{n} formula{'s' if n != 1 else ''} read the {tab} tab in another file ({fname}), "
                           f"not this file's own {tab} tab. Change something here and they won't move.",
                "fix": f"Point {'it' if n == 1 else 'them'} at this file's {tab} tab instead. Claude checks the two "
                       "tabs are laid out the same first, and says so if they aren't.",
                "spec": {"sheet": sheet, "cells": cells, "ext": idx, "tab": tab},
                "score": 200 + min(n, 1000) / 5,
            })

    # 2. formulas out of step: copy the pattern from the neighbour the cell was measured against
    for sheet in model_tabs:
        cells = a["sheets"][sheet]["cells"]
        for coord, d in cells.items():
            if PK.effective_cat(a, sheet, coord) != "inconsistent" or not d.get("ref_cell"):
                continue
            ref = d["ref_cell"]
            ref_f = cells.get(ref, {}).get("f")
            if not ref_f or EXT_REF.search(ref_f):
                continue                    # neighbour shares a fault (or reads another file): see section 1
            new = Translator(ref_f, origin=ref).translate_formula(coord)
            cur = str(d.get("f", ""))
            if new.replace(" ", "") == cur.replace(" ", ""):
                continue                    # would change nothing
            axis = d.get("axis", "row")
            where_txt = {"row": "the cells either side", "column": "the cells above and below",
                         "end of row": "the cells before it in the row"}[axis]
            typed = not cur.startswith("=")
            clean = axis in ("row", "column")
            problem = (f"{coord} holds {'a typed ' + cur if typed else cur}, but {where_txt} follow the pattern "
                       f"{ref_f} (in {ref}).")
            if clean:
                fix = (f"Use the same pattern here: {new}. If {'the typed number' if typed else 'the difference'} "
                       "is deliberate (an actual, an override, a one-off adjustment), say No and give it its own "
                       "labelled row instead.")
            else:
                fix = (f"Claude checks whether {coord} should follow the row's pattern ({new}) or is a different "
                       "calculation that needs its own label.")
            fixes.append({
                "type": "align_formula", "how": "auto" if clean else "claude",
                "where": f"{quote_sheet(sheet)}!{coord}", "problem": problem, "fix": fix,
                "spec": {"sheet": sheet, "cell": coord, "formula": new, "from": ref, "axis": axis},
                "score": (120 if clean else 50) + (40 if matters(sheet) else 0),
            })

    # 3. numbers typed inside formulas: one fix per formula pattern, all its numbers together
    for sheet in model_tabs:
        ws = wb[sheet]
        groups = defaultdict(lambda: {"cells": [], "nums": [], "units": []})
        for coord, d in a["sheets"][sheet]["cells"].items():
            if PK.effective_cat(a, sheet, coord) != "buried" or not d.get("f"):
                continue
            toks = tokens(d["f"]) or []
            buried = buried_tokens(toks)
            # group on the formula's pattern with its typed numbers masked, so =A5*2, =A6*3
            # and =A7*4 copied down a column are one fix, not three
            r0, c0 = rc(coord)
            masked = normalise([type("T", (), {"type": "OPERAND", "subtype": "NUMBER", "value": "#"})()
                                if t in buried else t for t in toks], r0, c0)
            g = groups[masked]
            g["cells"].append(coord)
            g["f"] = d["f"]
            for t in buried:
                i = next(k for k, x in enumerate(toks) if x is t)
                prev = toks[i - 1] if i else None
                v = float(t.value)
                if v in UNIT_DIVISORS and prev is not None and prev.value == "/":
                    if t.value not in g["units"]:
                        g["units"].append(t.value)
                elif t.value not in g["nums"]:
                    g["nums"].append(t.value)
        for shape, g in groups.items():
            cells = sorted(set(g["cells"]), key=rc)
            n = len(cells)
            r, c = rc(cells[0])
            one_col = len({rc(x)[1] for x in cells}) == 1 and n > 1
            # a column copied down: label from its header (row labels there can be people's names)
            base = col_header(ws, r, c) if one_col else row_label(ws, r, c)
            where = f"{quote_sheet(sheet)}!{compress(cells)}"
            what = f"{'this formula' if n == 1 else f'{n} formulas'} ({g['f']}{', and the rest' if n > 1 else ''})"
            if g["nums"]:
                nums = g["nums"]
                listed = ", ".join(nums[:-1]) + (" and " if len(nums) > 1 else "") + nums[-1]
                fixes.append({
                    "type": "move_hardcode", "how": "auto" if target else "claude", "where": where,
                    "problem": f"{listed} {'is' if len(nums) == 1 else 'are'} typed inside {what}. Easy to miss "
                               "when the assumption changes.",
                    "fix": f"Put {'it' if len(nums) == 1 else 'each'} in a labelled input cell on "
                           f"{target or 'an inputs tab'} and point the formulas at {'it' if len(nums) == 1 else 'them'}.",
                    "spec": {"sheet": sheet, "cells": cells, "target": target,
                             "numbers": [{"number": x, "label": f"{base} - {x}" if base else f"Assumption {x}"}
                                         for x in nums]},
                    "score": 50 + min(n, 500) / 5 + 10 * len(nums) + (40 if matters(sheet) else 0),
                })
            for u in g["units"]:
                word, fmt = UNIT_DIVISORS[float(u)]
                fixes.append({
                    "type": "unit_conversion", "how": "auto", "where": where,
                    "problem": f"{what[0].upper() + what[1:]} divide{'s' if n == 1 else ''} by {u} to show {word}. "
                               "Unit changes inside formulas get missed and double-counted.",
                    "fix": f"Take the /{u} out and show {word} with a number format instead (the value stays in "
                           f"full units). Check the column header says {word}.",
                    "spec": {"sheet": sheet, "cells": cells, "divisor": u, "numfmt": fmt},
                    "score": 15 + min(n, 500) / 20,
                })

    # 4. hidden tabs: unhide the ones the model uses; flag the ones nothing reads
    for ws in wb.worksheets:
        if ws.sheet_state == "visible" or ws.title not in a["sheet_order"]:
            continue
        if ws.title in unused_hidden:
            fixes.append({
                "type": "manual", "how": "you", "where": ws.title,
                "problem": f"{ws.title} is hidden and nothing in the model reads it: probably old working.",
                "fix": f"Delete {ws.title}, or rename it to show it's an archive. Its own formulas weren't reviewed.",
                "spec": {"sheet": ws.title, "kind": "unused_tab"}, "score": 5,
            })
        else:
            fixes.append({
                "type": "unhide_tab", "how": "auto", "where": ws.title,
                "problem": f"{ws.title} is hidden, but the model reads it. Hidden workings are easy to miss.",
                "fix": f"Unhide {ws.title}.", "spec": {"sheet": ws.title}, "score": 30,
            })

    # 5. checks
    ranges, errors = [], defaultdict(int)
    for sheet in model_tabs:
        ws = wb[sheet]
        ranges.append(f"SUMPRODUCT(--ISERROR({quote_sheet(sheet)}!$A$1:${get_column_letter(max(1, ws.max_column))}"
                      f"${max(1, ws.max_row)}))")
        for row in vals[sheet].iter_rows(values_only=True):
            for v in row:
                if isinstance(v, str) and v.startswith("#") and v.rstrip("!?/0").upper() in ERRORS:
                    errors[sheet] += 1
    name = "No error values in the model"
    if ranges and name not in have_checks:
        now = sum(errors.values())
        worst = ", ".join(f"{k} ({v})" for k, v in sorted(errors.items(), key=lambda x: -x[1])[:3])
        fixes.append({
            "type": "add_check", "how": "auto", "where": "Checks",
            "problem": "Nothing flags it if an error value (#REF!, #DIV/0! and so on) appears in the model."
                       + (f" There are {now} now, mostly on {worst}, so this check will show CHECK until they're "
                          "cleared." if now else ""),
            "fix": "Add a check that counts error values across the tabs the model uses. It should be 0.",
            "spec": {"name": name, "formula": "+".join(ranges)}, "score": 80,
        })
    for d in m.get("switches", []):
        opts = [o.strip() for o in str(d.get("options", "")).strip('"').split(",") if o.strip()]
        mm = re.match(r"^(.+)!\$?([A-Z]+)\$?(\d+)$", d["cells"].split(":")[0])
        cname = f"{d['label'] or 'Switch'} is a valid option"
        if not opts or not mm or cname in have_checks:
            continue
        cell = f"{mm.group(1)}!${mm.group(2)}${mm.group(3)}"
        arr = "{" + ",".join('"' + o.replace('"', '""') + '"' for o in opts) + "}"
        fixes.append({
            "type": "add_check", "how": "auto", "where": "Checks",
            "problem": f"If someone types over the {d['label'] or 'switch'} dropdown, the model can quietly use "
                       "a value it doesn't expect.",
            "fix": f"Add a check that {cell.replace('$', '')} is one of: {', '.join(opts)}.",
            "spec": {"name": cname, "formula": f"IF(ISNUMBER(MATCH({cell},{arr},0)),0,1)"}, "score": 60,
        })

    # 6. harder to follow: needs judgement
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
                "spec": {"sheet": sheet, "cells": vol, "kind": "indirect"}, "score": 70,
            })
    for t in m["tabs"]:
        if t["name"] not in model_tabs:
            continue
        for coord, n in t.get("long_formulas", [])[:3]:
            if n < 150:
                continue
            fixes.append({
                "type": "manual", "how": "claude", "where": f"{quote_sheet(t['name'])}!{coord}",
                "problem": f"A {n}-character formula is hard to check or change.",
                "fix": "Break it into labelled steps on helper rows.",
                "spec": {"sheet": t["name"], "cells": [coord], "kind": "long_formula"}, "score": 20,
            })
    if ext_names:
        files = ", ".join(sorted(set(ext_names.values())))
        fixes.append({
            "type": "manual", "how": "you", "where": "Whole workbook",
            "problem": f"The model pulls figures from other files ({files}), which break or go stale if those "
                       "files move or change.",
            "fix": "Paste the linked figures in as inputs, or note on the Cover where each link points and who "
                   "updates it.",
            "spec": {"kind": "external_links"}, "score": 25,
        })

    fixes.sort(key=lambda f: -f["score"])
    for i, f in enumerate(fixes, start=1):
        f["id"] = f"F{i:02d}"
        f["group"] = GROUPS[f["type"]]
        f["type_label"] = TYPE_LABEL[f["type"]]
        f["key"] = key_of(f)
    return fixes, target


if __name__ == "__main__":
    import argparse
    ap = argparse.ArgumentParser(description="Suggest fixes for a workbook, most useful first.")
    ap.add_argument("workbook")
    ap.add_argument("analysis")
    ap.add_argument("map_json")
    ap.add_argument("out")
    ap.add_argument("--types", help="types.json: tab types, if not set in analysis.json")
    ap.add_argument("--overrides", help="overrides.json: category overrides, if not set in analysis.json")
    ap.add_argument("--target", help="tab to move numbers typed inside formulas to")
    ap.add_argument("--previous", help="decisions.json from fix.py: carry over earlier Yes/No answers")
    ns = ap.parse_args()
    a = PK.load_analysis(ns.analysis, ns.types, ns.overrides)
    missing = [n for n, v in a["tab_types"].items() if not v]
    if missing:
        sys.exit(f"Set tab types first (types.json or analysis.json) for: {missing}")
    fixes, target = suggest(ns.workbook, a, json.load(open(ns.map_json)), ns.target)
    if ns.previous:
        prev = json.load(open(ns.previous))
        for f in fixes:
            if key_of(f) in prev:
                f["adopt"] = prev[key_of(f)]
    json.dump(fixes, open(ns.out, "w"), indent=1)
    print(f"{len(fixes)} fixes, most useful first. Numbers move to: {target or 'no input tab found'}")
    for f in fixes:
        print(f"{f['id']}  {f['score']:6.0f}  {f['type_label']:13} {f['how']:6} {f['where'][:30]:30} {f['fix'][:60]}")
