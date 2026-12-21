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
# numbers that are almost always calendar or time constants: grouped into one low-priority fix
TIME = {12.0: "Months in a year", 52.0: "Weeks in a year", 365.0: "Days in a year", 366.0: "Days in a leap year",
        24.0: "Hours in a day", 60.0: "Minutes in an hour", 220.0: "Working days in a year",
        225.0: "Working days in a year", 230.0: "Working days in a year", 252.0: "Working days in a year",
        260.0: "Working days in a year", 7.5: "Hours in a working day", 8.0: "Hours in a working day"}
HOURS_CONTEXT = re.compile(r"hour|day|time|util|capacity|fte", re.I)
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


def safe_row_label(ws, r, c):
    """The row label, unless it comes from a list (a column with five or more text values
    around it, such as names or roles): a default label must never be a person's name."""
    for cc in range(c - 1, 0, -1):
        v = ws.cell(r, cc).value
        if isinstance(v, str) and not v.startswith("="):
            near = sum(1 for rr in range(max(1, r - 6), r + 7)
                       if rr != r and isinstance(ws.cell(rr, cc).value, str)
                       and not str(ws.cell(rr, cc).value).startswith("="))
            return "" if near >= 4 else v.strip()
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
    # a hidden tab nothing reads is old working or an output nobody uses, whatever its type
    unused_hidden = [n for n in a["sheet_order"] if wb[n].sheet_state != "visible" and not feeds.get(n)]
    model_tabs = [n for n in a["sheet_order"] if tt.get(n) not in ("control", "divider") and n not in unused_hidden]
    have_checks = set()
    if "Checks" in wb.sheetnames:
        have_checks = {r[0] for r in wb["Checks"].iter_rows(min_col=2, max_col=2, values_only=True) if r[0]}

    def matters(sheet):            # tabs whose numbers reach other tabs or are the answer
        return bool(feeds.get(sheet)) or tt.get(sheet) == "output"

    fixes = []

    def neutral(num, place):
        r, c = rc(place["cells"][0])
        return f"{num} ({place['sheet']}, column {get_column_letter(c)})"

    def where_of(places):
        p0 = places[0]
        w = f"{quote_sheet(p0['sheet'])}!{compress(p0['cells'])}"
        tabs = {p["sheet"] for p in places}
        if len(tabs) > 1:
            w += f" and {len(tabs) - 1} more tab{'s' if len(tabs) > 2 else ''}"
        elif len(places) > 1:
            w += f" and {len(places) - 1} more"
        return w

    # 1. formulas reading another file's copy of a tab that exists in this workbook. Before
    # suggesting a repoint, compare the copy Excel saved of the other file with this tab:
    # if they don't line up, repointing would send every formula to the wrong cells.
    cache = PK.external_cache(path)
    tab_vals = {}

    def values_of(tab):
        if tab not in tab_vals:
            d = {}
            for row in vals[tab].iter_rows():
                for c in row:
                    if c.value is not None:
                        d[(c.row, c.column)] = c.value
            tab_vals[tab] = d
        return lambda r, c: tab_vals[tab].get((r, c))

    hits = defaultdict(lambda: defaultdict(list))        # (file index, tab) -> sheet -> cells
    for sheet in model_tabs:
        for coord, d in a["sheets"][sheet]["cells"].items():
            for mm in EXT_REF.finditer(str(d.get("f") or "")):
                tab = mm.group(2).replace("''", "'")
                if tab in wb.sheetnames:
                    hits[(mm.group(1), tab)][sheet].append(coord)
    for (idx, tab), by_sheet in hits.items():
        places = sorted([{"sheet": sh, "cells": sorted(set(c), key=rc)} for sh, c in by_sheet.items()],
                        key=lambda p: -len(p["cells"]))
        fname = ext_names.get(idx, f"external file {idx}")
        n = sum(len(p["cells"]) for p in places)
        where = where_of(places)
        on = ", ".join(p["sheet"] for p in places[:4]) + ("..." if len(places) > 4 else "")
        problem = (f"{n} formula{'s' if n != 1 else ''} on {on} read the {tab} tab in another file ({fname}), "
                   f"not this file's own {tab} tab. Change something here and they won't move.")
        cached = cache.get(idx, {}).get("sheets", {}).get(tab, {})
        n_cmp, here, shift, at_shift = PK.layout_match(cached, values_of(tab))
        score = 200 + min(n, 1000) / 5
        if n_cmp and here >= 0.8 * n_cmp:
            fixes.append({
                "type": "repoint_external", "how": "auto", "where": where,
                "problem": problem + f" The two tabs line up: {here} of {n_cmp} values Excel saved from "
                                     f"the other file sit at the same cells here.",
                "fix": f"Point {'it' if n == 1 else 'them'} at this file's {tab} tab instead.",
                "spec": {"places": places, "ext": idx, "tab": tab, "match": [here, n_cmp]},
                "score": score})
            continue
        if not n_cmp:
            why = ("Excel saved no values from the other file to compare against, so whether the two tabs "
                   "line up can't be checked automatically.")
        elif shift and at_shift >= 0.5 * n_cmp:
            why = (f"The two tabs don't line up: only {here} of {n_cmp} saved values match at the same cells, "
                   f"but {at_shift} match {abs(shift)} rows {'lower' if shift > 0 else 'higher'} here, so "
                   "this file's layout has moved.")
        elif shift:
            why = (f"The two tabs don't line up: only {here} of {n_cmp} saved values match at the same cells "
                   f"(the closest is {abs(shift)} rows {'lower' if shift > 0 else 'higher'} here, with "
                   f"{at_shift} matching), so a straight repoint would read the wrong cells.")
        else:
            why = (f"The two tabs don't line up: only {here} of {n_cmp} saved values match at the same cells, "
                   "so a straight repoint would read the wrong cells.")
        fixes.append({
            "type": "manual", "how": "claude", "where": where, "problem": problem + " " + why,
            "fix": f"Claude works out which cells of this file's {tab} tab each formula should read, or "
                   "you confirm the other file is meant to be the source.",
            "spec": {"places": places, "kind": "external_copy", "ext": idx, "tab": tab,
                     "match": [here, n_cmp], "shift": shift},
            "score": score - 10})

    # 2. formulas out of step: copy the pattern from the neighbour the cell was measured against.
    # Cells on one tab that would get the same pattern are one fix.
    rogue = defaultdict(list)
    for sheet in model_tabs:
        cells = a["sheets"][sheet]["cells"]
        for coord, d in cells.items():
            if PK.effective_cat(a, sheet, coord) != "inconsistent" or not d.get("ref_cell"):
                continue
            ref = d["ref_cell"]
            ref_f = cells.get(ref, {}).get("f")
            if not ref_f or EXT_REF.search(ref_f):
                continue                    # neighbour shares a fault (or reads another file): see section 1
            if not any(t.subtype == "RANGE" for t in (tokens(ref_f) or [])):
                continue                    # a "pattern" like =1-1 is itself a hard-code, not a pattern
            new = Translator(ref_f, origin=ref).translate_formula(coord)
            cur = str(d.get("f", ""))
            if new.replace(" ", "") == cur.replace(" ", ""):
                continue                    # would change nothing
            r0, c0 = rc(coord)
            shape = normalise(tokens(new) or [], r0, c0)
            axis = d.get("axis", "row")
            # same fix on parallel tabs (a copy of a tab for another scenario) is one fix
            rogue[(shape, axis, cur.startswith("="))].append((sheet, coord, cur, new, ref, ref_f))
    for (shape, axis, is_formula), items in rogue.items():
        items.sort(key=lambda x: (x[0], rc(x[1])))
        sheet, coord, cur, new, ref, ref_f = items[0]
        by_tab = defaultdict(list)
        for x in items:
            by_tab[x[0]].append(x[1])
        places = [{"sheet": sh, "cells": c} for sh, c in by_tab.items()]
        n = len(items)
        where_txt = {"row": "the cells either side", "column": "the cells above and below",
                     "end of row": "the cells before it in the row"}[axis]
        clean = axis in ("row", "column")
        if n == 1:
            problem = (f"{coord} holds {cur if is_formula else 'a typed ' + cur}, but {where_txt} follow the "
                       f"pattern {ref_f} (in {ref}).")
        else:
            problem = (f"{n} cells ({', '.join(x[1] for x in items[:5])}{'...' if n > 5 else ''}"
                       f"{' on ' + ', '.join(by_tab) if len(by_tab) > 1 else ''}) "
                       f"{'differ from' if is_formula else 'hold typed numbers instead of'} the pattern "
                       f"{where_txt} follow, e.g. {coord} holds {cur} where {ref} has {ref_f}.")
        if clean:
            fix = (f"Use the same pattern{' in each' if n > 1 else ''}: {new}{' and so on' if n > 1 else ''}. "
                   f"If {'the typed number' if not is_formula else 'the difference'} is deliberate (an actual, "
                   "an override, a one-off adjustment), say No and give it its own labelled row instead.")
        else:
            fix = ("Claude checks whether each should follow the row's pattern or is a different calculation "
                   "that needs its own label.")
        fixes.append({
            "type": "align_formula", "how": "auto" if clean else "claude",
            "where": where_of(places), "problem": problem, "fix": fix,
            "spec": {"sheet": sheet, "axis": axis,
                     "edits": [{"sheet": x[0], "cell": x[1], "formula": x[3], "from": x[4]} for x in items]},
            "score": (120 if clean else 50) + (40 if any(matters(t) for t in by_tab) else 0) + min(n, 20),
        })

    # 3. numbers typed inside formulas. One fix per assumption: cells sharing a formula
    # pattern form a group; groups with the same set of numbers (2+), or the same single
    # number under the same label, merge across formula variants and tabs. Calendar and
    # time constants (12, 365, 220 ...) are one low-priority fix for the whole model.
    base = []                              # (sheet, cells, numbers, label, f)
    units = []                             # (sheet, cells, divisor, f)
    time_places = defaultdict(lambda: defaultdict(list))
    for sheet in model_tabs:
        ws = wb[sheet]
        groups = defaultdict(lambda: {"cells": [], "nums": [], "units": []})
        for coord, d in a["sheets"][sheet]["cells"].items():
            if PK.effective_cat(a, sheet, coord) != "buried" or not d.get("f"):
                continue
            toks = tokens(d["f"]) or []
            buried = buried_tokens(toks)
            r0, c0 = rc(coord)
            masked = normalise([type("T", (), {"type": "OPERAND", "subtype": "NUMBER", "value": "#"})()
                                if t in buried else t for t in toks], r0, c0)
            g = groups[masked]
            g["cells"].append(coord)
            g["f"] = d["f"]
            g["masked"] = masked
            for t in buried:
                i = next(k for k, x in enumerate(toks) if x is t)
                prev = toks[i - 1] if i else None
                v = float(t.value)
                if v in UNIT_DIVISORS and prev is not None and prev.value == "/":
                    if t.value not in g["units"]:
                        g["units"].append(t.value)
                elif v in TIME and (v not in (7.5, 8.0) or HOURS_CONTEXT.search(
                        row_label(ws, r0, c0) + " " + col_header(ws, r0, c0))):
                    time_places[v][sheet].append(coord)
                elif t.value not in g["nums"]:
                    g["nums"].append(t.value)
        for g in groups.values():
            cells = sorted(set(g["cells"]), key=rc)
            r, c = rc(cells[0])
            cols_ = {rc(x)[1] for x in cells}
            rows_ = {rc(x)[0] for x in cells}
            # labels: a column copied down takes its header; a single row its row label; anything
            # spanning several rows never takes one row's label (it can be a person's name)
            if len(cols_) == 1 and len(cells) > 1:
                label = col_header(ws, r, c)
            elif len(rows_) == 1:
                label = safe_row_label(ws, r, c)
            else:
                label = ""
            if g["nums"]:
                base.append((sheet, cells, tuple(g["nums"]), label, g["f"], g["masked"]))
            for u in g["units"]:
                units.append((sheet, cells, u, g["f"]))

    merged = {}
    for sheet, cells, nums, label, f, masked in base:
        # several numbers together are distinctive; one number merges across tabs when it sits
        # in the same formula pattern (parallel tabs) or under the same label
        key = ("set", tuple(sorted(nums, key=float))) if len(nums) > 1 else \
              ("one", nums[0], label.lower()) if label else ("shape", nums[0], masked)
        m_ = merged.setdefault(key, {"places": [], "nums": list(nums), "label": label, "f": f})
        m_["places"].append({"sheet": sheet, "cells": cells})
        if m_["label"] != label:
            m_["label"] = ""                      # labels differ between places: use neutral ones

    for m_ in merged.values():
        places, nums = m_["places"], m_["nums"]
        n = sum(len(p["cells"]) for p in places)
        tabs = sorted({p["sheet"] for p in places})
        listed = ", ".join(nums[:-1]) + (" and " if len(nums) > 1 else "") + nums[-1]
        spread = f" on {len(tabs)} tabs ({', '.join(tabs[:4])}{'...' if len(tabs) > 4 else ''})" if len(tabs) > 1 else ""
        what = f"{'this formula' if n == 1 else f'{n} formulas'}{spread} (e.g. {m_['f']})"
        fixes.append({
            "type": "move_hardcode", "how": "auto" if target else "claude", "where": where_of(places),
            "problem": f"{listed} {'is' if len(nums) == 1 else 'are'} typed inside {what}. Easy to miss when "
                       "the assumption changes.",
            "fix": f"Put {'it' if len(nums) == 1 else 'each'} in one labelled input cell on "
                   f"{target or 'an inputs tab'} and point every one of those formulas at "
                   f"{'it' if len(nums) == 1 else 'them'}.",
            "spec": {"target": target, "numbers": [
                {"number": x, "label": f"{m_['label']} - {x}" if m_["label"] else neutral(x, places[0]),
                 "places": places} for x in nums]},
            "score": 50 + min(n, 500) / 5 + 10 * len(nums) + 15 * (len(tabs) - 1)
                     + (40 if any(matters(t) for t in tabs) else 0),
        })

    if time_places:
        items, n_all = [], 0
        for v, by_sheet in sorted(time_places.items()):
            places = [{"sheet": sh, "cells": sorted(set(c), key=rc)} for sh, c in by_sheet.items()]
            n_all += sum(len(p["cells"]) for p in places)
            num = str(int(v)) if v == int(v) else str(v)
            items.append({"number": num, "label": TIME[v], "places": places})
        listed = ", ".join(f"{i['number']} ({i['label'].lower()})" for i in items)
        fixes.append({
            "type": "move_hardcode", "how": "auto" if target else "claude",
            "where": where_of([p for i in items for p in i["places"]]),
            "problem": f"Calendar and time constants are typed inside {n_all} formulas: {listed}. Usually right, "
                       "but a working-days or hours figure is an assumption someone may want to change.",
            "fix": f"Put each in one labelled input cell on {target or 'an inputs tab'} and point the formulas at "
                   "them. Low priority: say No if these never change.",
            "spec": {"target": target, "numbers": items},
            "score": 20 + min(n_all, 1000) / 50,
        })

    for sheet, cells, u, f in units:
        n = len(cells)
        word, fmt = UNIT_DIVISORS[float(u)]
        what = f"{'this formula' if n == 1 else f'{n} formulas'} (e.g. {f})"
        fixes.append({
            "type": "unit_conversion", "how": "auto", "where": f"{quote_sheet(sheet)}!{compress(cells)}",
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
                "problem": f"{ws.title} is hidden and nothing else in the model reads it: old working, or an "
                           "output nobody uses any more.",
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
