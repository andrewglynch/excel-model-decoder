#!/usr/bin/env python3
"""
Apply the fixes a user adopted on the Suggested fixes tab, to a copy.

Usage:
    python fix.py <decoded.xlsx> <fixed.xlsx> [--decisions decisions.json]
    python fix.py <decoded.xlsx> <stripped.xlsx> --strip-only

Reads the Adopt? column on the Suggested fixes tab. For every fix marked Yes
that is automatic, it edits the workbook directly (no openpyxl round trip, so
charts, images, comments and formatting survive):

    move_hardcode  puts the number in a labelled input cell under the last row of
                   the input tab, and points the formulas at it
    align_formula  replaces the rogue formula with the row's pattern
    unhide_tab     unhides the tab
    add_check      adds the check to a Checks tab (created, or extended, at the end)

Then it removes this skill's own tabs (Legend, Model map, Change log, Suggested
fixes) and notes, so the result can be decoded again from scratch. The Checks
tab is kept: it is part of the model now.

Adopted fixes that need judgement (how "claude" or "you") are listed in the
output for Claude to do by hand or explain. Two of them are mechanical once
Claude has checked them, so fix.py does apply them when adopted: repoint_external
(check the internal tab is laid out like the other file's copy first; --decline
it if not) and unit_conversion. A rogue formula marked "claude" is listed, not
applied: Claude decides the formula and sets it with --formula. Every Yes/No answer is written to
--decisions so suggest_fixes.py --previous can remember them next round.

Edited formulas lose their saved results, and the workbook is set to recalculate
fully when opened. To map the fixed copy with up-to-date values, recalculate a
copy with LibreOffice first (see SKILL.md).

--strip-only just removes this skill's tabs and notes (to decode a decoded file again).

--formula "Sheet!C8" "=Calc!N6" (repeatable) sets formulas Claude has decided on by
hand, for adopted fixes that need judgement, through the same safe path. It works
with or without a Suggested fixes tab.
"""
import json
import re
import shutil
import sys
import tempfile
import zipfile
from collections import defaultdict
from pathlib import Path

import openpyxl
from lxml import etree
from openpyxl.formula.tokenizer import Tokenizer
from openpyxl.utils import column_index_from_string, get_column_letter

sys.path.insert(0, str(Path(__file__).resolve().parent))
import package as PK  # noqa: E402
from package import N  # noqa: E402
from analyse import buried_tokens  # noqa: E402

CHECKS = "Checks"


def rc(coord):
    m = re.match(r"\$?([A-Z]+)\$?(\d+)", coord)
    return int(m.group(2)), column_index_from_string(m.group(1))


def read_choices(src):
    """[(adopt, spec dict)] from the Suggested fixes tab, if there is one."""
    wb = openpyxl.load_workbook(src, data_only=True)
    out = []
    for ws in wb.worksheets:
        if re.sub(r" \d+$", "", ws.title) != "Suggested fixes" or ws["B2"].value != "Suggested fixes":
            continue
        for row in ws.iter_rows(min_row=3, min_col=2, max_col=9, values_only=True):
            fid, adopt, spec = row[0], row[1], row[7]
            if not (isinstance(fid, str) and re.fullmatch(r"F\d+", fid) and spec):
                continue
            try:
                spec = json.loads(spec)
            except ValueError:
                continue
            spec["id"] = fid
            out.append(((adopt or "").strip().capitalize(), spec))
    return out


class SheetEdit:
    """Edits to one worksheet's XML: formulas and new cells."""

    def __init__(self, root, name, formulas):
        self.root, self.name = Path(root), name
        self.part = PK.sheet_part(root, name)
        self.tree = PK.parse(self.root / self.part)
        self.ws = self.tree.getroot()
        self.sd = self.ws.find(N + "sheetData")
        self.formulas = formulas      # openpyxl's formulas for the sheet (shared ones expanded)
        self.cells = {c.get("r"): c for c in self.sd.iter(N + "c")}

    def formula(self, ref):
        v = self.formulas.get(ref)
        return v if isinstance(v, str) and v.startswith("=") else None

    def _plain(self, c, text):
        for ch in list(c):
            if etree.QName(ch).localname in ("f", "v", "is"):
                c.remove(ch)
        if c.get("t") is not None:
            del c.attrib["t"]
        f = etree.SubElement(c, N + "f")
        f.text = text.lstrip("=")

    def set_formula(self, ref, text):
        c = self.cells.get(ref)
        if c is None:
            c = self.new_cell(ref)
        f = c.find(N + "f")
        if f is not None and f.get("t") == "shared":
            si = f.get("si")
            # break the shared group up: every member gets its own formula written out
            for other in self.sd.iter(N + "c"):
                of = other.find(N + "f")
                if other is not c and of is not None and of.get("t") == "shared" and of.get("si") == si:
                    self._plain(other, self.formula(other.get("r")) or "")
        self._plain(c, text)
        self.formulas[ref] = text if text.startswith("=") else "=" + text   # later edits build on this one

    def new_cell(self, ref, style=None):
        r, col = rc(ref)
        row = next((x for x in self.sd if int(x.get("r")) == r), None)
        if row is None:
            row = etree.Element(N + "row", r=str(r))
            after = [x for x in self.sd if int(x.get("r")) < r]
            if after:
                after[-1].addnext(row)
            else:
                self.sd.insert(0, row)
        c = etree.Element(N + "c", r=ref)
        if style is not None:
            c.set("s", str(style))
        before = [x for x in row if rc(x.get("r"))[1] < col]
        if before:
            before[-1].addnext(c)
        else:
            row.insert(0, c)
        if row.get("spans"):
            del row.attrib["spans"]
        self.cells[ref] = c
        return c

    def put_text(self, ref, text, style=None):
        c = self.new_cell(ref, style)
        c.set("t", "inlineStr")
        t = etree.SubElement(etree.SubElement(c, N + "is"), N + "t")
        t.text = text
        t.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")

    def put_number(self, ref, value, style=None):
        c = self.new_cell(ref, style)
        etree.SubElement(c, N + "v").text = str(value)

    def widen(self, col, chars):
        """Make a column at least `chars` wide (never narrower), so an added label fits."""
        cols = self.ws.find(N + "cols")
        if cols is None:
            cols = PK.insert_ws_child(self.ws, etree.Element(N + "cols"))
        for c in list(cols):
            lo, hi = int(c.get("min")), int(c.get("max"))
            if lo <= col <= hi:
                if float(c.get("width", 0)) >= chars:
                    return
                # split the range so only this column changes
                for a, b in ((lo, col - 1), (col + 1, hi)):
                    if a <= b:
                        part = etree.Element(N + "col", dict(c.attrib, min=str(a), max=str(b)))
                        (c.addprevious if b < col else c.addnext)(part)
                c.set("min", str(col))
                c.set("max", str(col))
                c.set("width", str(chars))
                c.set("customWidth", "1")
                return
        new = etree.Element(N + "col", min=str(col), max=str(col), width=str(chars), customWidth="1")
        after = [c for c in cols if int(c.get("max")) < col]
        if after:
            after[-1].addnext(new)
        else:
            cols.insert(0, new)

    def last_row(self):
        return max([int(r.get("r")) for r in self.sd if len(r)] or [1])

    def save(self):
        dim = self.ws.find(N + "dimension")
        if dim is not None:
            self.ws.remove(dim)          # optional; Excel works it out
        PK.write(self.tree, self.root / self.part)


def style_like(edit, col):
    """A style index from an existing typed number in this column, so a new input looks like
    its neighbours (its number format is then set explicitly)."""
    for ref, c in edit.cells.items():
        if rc(ref)[1] == col and c.find(N + "v") is not None and c.find(N + "f") is None \
                and c.get("t") in (None, "n"):
            return int(c.get("s", "0"))
    return 0


def input_format(value):
    """Number format for a new input cell, from its value (never inherited: a date
    format on the column would show 416 as Feb-01)."""
    v = float(value)
    if 0 < abs(v) < 1:
        return "0.0%"
    return "#,##0" if v == int(v) else "#,##0.00"


def apply_fixes(root, src, adopted, hand=()):
    import apply as AP
    root = Path(root)
    wbf = openpyxl.load_workbook(src)         # formulas, with shared formulas expanded
    styles = AP.Styles(root / "xl/styles.xml")
    edits = {}

    def edit(name):
        if name not in edits:
            ws = wbf[name]
            edits[name] = SheetEdit(root, name, {c.coordinate: c.value for row in ws.iter_rows() for c in row
                                                 if c.value is not None})
        return edits[name]

    done, manual, problems = [], [], []
    verify = []    # (fix id, sheet, cells, reference text, expected count)

    # move numbers out of formulas: inputs go in a block under the input tab's last row.
    # Every edit reads the cell's current formula, so several moves on the same cells stack.
    moves = [s for s in adopted if s["type"] == "move_hardcode"]
    for s in moves:                                   # older fixes.json: one number, one tab per fix
        if "numbers" not in s:
            s["numbers"] = [{"number": s["number"], "label": s["label"]}]
        for item in s["numbers"]:
            if "places" not in item:
                item["places"] = [{"sheet": s["sheet"], "cells": s["cells"]}]
    by_target = defaultdict(list)
    for s in moves:
        by_target[s.get("target")].append(s)
    for target, lst in by_target.items():
        if not target or target not in wbf.sheetnames:
            for s in lst:
                problems.append(f"{s['id']}: no input tab to move the numbers to; Claude to place them by hand")
                manual.append(s)
            continue
        e = edit(target)
        # label column = the most common first column on the tab; values go one to the right
        firsts = [min(rc(c)[1] for c in cs) for cs in [[x.get("r") for x in row] for row in e.sd] if cs]
        lab_col = max(set(firsts), key=firsts.count) if firsts else 2
        val_col = lab_col + 1
        r = e.last_row() + 2
        lab_style = next((e.cells[x].get("s") for x in e.cells if rc(x)[1] == lab_col
                          and e.cells[x].get("t") in ("s", "inlineStr")), None)
        base_style = style_like(e, val_col)
        e.put_text(f"{get_column_letter(lab_col)}{r}", "Moved out of formulas", lab_style)
        e.widen(lab_col, max(len(n["label"]) for s in lst for n in s["numbers"]) * 1.15 + 2)
        for s in lst:
            placed = []
            for item in s["numbers"]:
                r += 1
                num = float(item["number"])
                e.put_text(f"{get_column_letter(lab_col)}{r}", item["label"], lab_style)
                e.put_number(f"{get_column_letter(val_col)}{r}", item["number"],
                             styles.numfmt(base_style, input_format(item["number"])))
                ref = f"{PK.quote_sheet(target)}!${get_column_letter(val_col)}${r}"
                changed = 0
                for place in item["places"]:
                    fe = edit(place["sheet"])
                    n_here = 0
                    for cell in place["cells"]:
                        f = fe.formula(cell)
                        if not f:
                            continue
                        tok = Tokenizer(f)
                        hits = [t for t in buried_tokens(tok.items) if float(t.value) == num]
                        for t in hits:
                            t.value = ref
                        if hits:
                            fe.set_formula(cell, "=" + "".join(t.value for t in tok.items))
                            n_here += 1
                    verify.append((s["id"], place["sheet"], place["cells"], ref, n_here))
                    changed += n_here
                placed.append(f"{item['number']} to {target}!{get_column_letter(val_col)}{r} ('{item['label']}', "
                              f"{changed} formula{'s' if changed != 1 else ''})")
            done.append(f"{s['id']}: moved " + "; ".join(placed))

    for s in adopted:
        if s["type"] == "align_formula" and s.get("how") == "claude":
            manual.append(s)          # needs a decision about which formula: Claude sets it with --formula
        elif s["type"] == "align_formula":
            edits_ = s.get("edits") or [{"cell": s["cell"], "formula": s["formula"]}]
            for e_ in edits_:
                edit(e_.get("sheet", s["sheet"])).set_formula(e_["cell"], e_["formula"])
            tabs_ = sorted({e_.get("sheet", s["sheet"]) for e_ in edits_})
            done.append(f"{s['id']}: {len(edits_)} cell{'s' if len(edits_) != 1 else ''} on {', '.join(tabs_)} now "
                        f"follow the pattern (e.g. {edits_[0]['cell']} = {edits_[0]['formula']})")
        elif s["type"] == "repoint_external":
            pat = re.compile(r"'?\[" + re.escape(str(s["ext"])) + r"\]" + re.escape(s["tab"].replace("'", "''"))
                             + r"'?!")
            places = s.get("places") or [{"sheet": s["sheet"], "cells": s["cells"]}]
            n = expected = 0
            for place in places:
                fe = edit(place["sheet"])
                expected += len(place["cells"])
                for cell in place["cells"]:
                    f = fe.formula(cell)
                    if f and pat.search(f):
                        fe.set_formula(cell, pat.sub(PK.quote_sheet(s["tab"]) + "!", f))
                        n += 1
            done.append(f"{s['id']}: {n} formula{'s' if n != 1 else ''} now read this file's {s['tab']} tab")
            if n != expected:
                problems.append(f"{s['id']}: expected {expected} formulas to repoint, changed {n}")
        elif s["type"] == "unit_conversion":
            fe = edit(s["sheet"])
            n = 0
            for cell in s["cells"]:
                f = fe.formula(cell)
                if not f:
                    continue
                items = Tokenizer(f).items
                keep, i, hit = [], 0, False
                while i < len(items):
                    t = items[i]
                    nxt = items[i + 1] if i + 1 < len(items) else None
                    if t.value == "/" and nxt is not None and nxt.subtype == "NUMBER" \
                            and float(nxt.value) == float(s["divisor"]):
                        i += 2
                        hit = True
                        continue
                    keep.append(t.value)
                    i += 1
                if hit:
                    fe.set_formula(cell, "=" + "".join(keep))
                    c = fe.cells[cell]
                    c.set("s", str(styles.numfmt(int(c.get("s", "0")), s["numfmt"])))
                    n += 1
            done.append(f"{s['id']}: /{s['divisor']} taken out of {n} formula{'s' if n != 1 else ''} on "
                        f"{s['sheet']}; shown in {'thousands' if float(s['divisor']) == 1000 else 'millions'} "
                        "by number format")
    for ref, formula in hand:
        sheet, cell = ref.rsplit("!", 1)
        sheet = sheet.strip("'").replace("''", "'")
        edit(sheet).set_formula(cell.replace("$", ""), formula)
        done.append(f"{ref} now {formula}")

    # check every reported move really landed: count formulas pointing at each new input
    by_ref = defaultdict(lambda: [0, 0, ""])
    for fid, sheet, cells, ref, expected in verify:
        fe = edit(sheet)
        found = sum(1 for c in cells if ref.split("!")[-1] in (fe.formula(c) or "")
                    and ref.split("!")[0].strip("'") in (fe.formula(c) or "").replace("'", ""))
        by_ref[ref][0] += expected
        by_ref[ref][1] += found
        by_ref[ref][2] = fid
    for ref, (expected, found, fid) in by_ref.items():
        if found != expected or expected == 0:
            problems.append(f"{fid}: {ref} should drive {expected} formula(s) but {found} point at it")

    for e in edits.values():
        e.save()

    unhide = {s["sheet"] for s in adopted if s["type"] == "unhide_tab"}
    if unhide:
        wb_p = root / "xl/workbook.xml"
        t = PK.parse(wb_p)
        for sh in t.getroot().find(N + "sheets"):
            if sh.get("name") in unhide and sh.get("state"):
                del sh.attrib["state"]
        PK.write(t, wb_p)
        done += [f"{s['id']}: {s['sheet']} unhidden" for s in adopted if s["type"] == "unhide_tab"]

    checks = [s for s in adopted if s["type"] == "add_check"]
    if checks:
        add_checks(root, wbf, checks, styles)
        done += [f"{s['id']}: check added - {s['name']}" for s in checks]
    styles.save()

    manual += [s for s in adopted if s["type"] == "manual"]
    return done, manual, problems


def add_checks(root, wbf, new, styles):
    """Create (or extend) the Checks tab at the end of the workbook."""
    import apply as AP
    existing = []
    if CHECKS in wbf.sheetnames and wbf[CHECKS]["B2"].value == CHECKS:
        ws = wbf[CHECKS]
        for row in ws.iter_rows(min_row=6, min_col=2, max_col=3):
            name, f = row[0].value, row[1].value
            if isinstance(name, str) and isinstance(f, str) and f.startswith("="):
                existing.append((name, f[1:]))
        PK.remove_sheet(root, CHECKS)
    items = existing + [(s["name"], s["formula"]) for s in new if s["name"] not in {n for n, _ in existing}]
    first, last = 7, 7 + len(items) - 1
    rows = [[("Checks", "header")],
            [("Each check should show 0 in the Difference column. Anything else shows CHECK.", None)],
            [("Overall", "title"),
             (AP.Formula(f'IF(COUNTIF(D{first}:D{last},"CHECK")=0,"All checks pass",'
                         f'COUNTIF(D{first}:D{last},"CHECK")&" failing")'), "title")],
            [],
            [("Check", "header"), ("Difference", "header"), ("Status", "header")]]
    for i, (name, f) in enumerate(items):
        r = first + i
        rows.append([(name, None), (AP.Formula(f), None, "#,##0.00;-#,##0.00;0"),
                     (AP.Formula(f'IF(ISERROR(C{r}),"CHECK",IF(ROUND(C{r},2)=0,"OK","CHECK"))'), None)])
    # the Difference column is all formulas, so the header goes right
    rows[4][1] = ("Difference", "header")
    AP.write_rows_sheet(root, rows, styles, CHECKS, [2.5, 52, 14, 14], table_width=3)


def finish(root):
    """Drop the calculation chain and make Excel recalculate everything on open."""
    root = Path(root)
    if (root / "xl/calcChain.xml").exists():
        (root / "xl/calcChain.xml").unlink()
        rp = PK.rels_path(root, "xl/workbook.xml")
        t = PK.parse(rp)
        for r in list(t.getroot()):
            if r.get("Type", "").endswith("/calcChain"):
                t.getroot().remove(r)
        PK.write(t, rp)
        PK.content_override(root, "xl/calcChain.xml", remove=True)
    wb_p = root / "xl/workbook.xml"
    t = PK.parse(wb_p)
    cp = t.getroot().find(N + "calcPr")
    if cp is None:
        cp = etree.Element(N + "calcPr")
        anchor = t.getroot().find(N + "definedNames")
        if anchor is None:
            anchor = t.getroot().find(N + "sheets")
        anchor.addnext(cp)
    cp.set("fullCalcOnLoad", "1")
    PK.write(t, wb_p)


def strip(root):
    for name in PK.decoder_tabs(root):
        PK.remove_sheet(root, name)
    PK.remove_decoder_notes(root)


def main(src, out, decisions=None, strip_only=False, hand=(), adopt=(), decline=()):
    choices = [] if strip_only else read_choices(src)
    # answers given on the command line (for testing, or when the user says them in chat)
    choices = [("Yes" if s["id"] in adopt else "No" if s["id"] in decline else a_, s) for a_, s in choices]
    work = Path(tempfile.mkdtemp())
    with zipfile.ZipFile(src) as z:
        order = [i.filename for i in z.infolist()]
        z.extractall(work)
    result = {"output": out}
    if not strip_only:
        if decisions:
            json.dump({s["key"]: a for a, s in choices if a in ("Yes", "No") and s.get("key")},
                      open(decisions, "w"), indent=1)
            result["decisions"] = decisions
        adopted = [s for a, s in choices if a == "Yes"]
        result["adopted"] = len(adopted)
        result["declined"] = sum(1 for a, _ in choices if a == "No")
        result["blank"] = sum(1 for a, _ in choices if a not in ("Yes", "No"))
    strip(work)
    if not strip_only:
        done, manual, problems = apply_fixes(work, src, adopted, hand)
        finish(work)
        result["applied"], result["problems"] = done, problems
        result["for_claude_or_user"] = [{"id": s["id"], "kind": s.get("kind", s["type"]), "sheet": s.get("sheet"),
                                         "cells": s.get("cells"), "how": s.get("how")} for s in manual]
    now = sorted(str(p.relative_to(work)).replace("\\", "/") for p in work.rglob("*") if p.is_file())
    names = [n for n in order if n in now] + [n for n in now if n not in order]
    with zipfile.ZipFile(out, "w", zipfile.ZIP_DEFLATED) as z:
        for n in names:
            z.write(work / n, n)
    shutil.rmtree(work)
    print(json.dumps(result, indent=1))


if __name__ == "__main__":
    import argparse
    ap = argparse.ArgumentParser(description="Apply adopted suggested fixes to a copy of a decoded workbook.")
    ap.add_argument("src")
    ap.add_argument("out")
    ap.add_argument("--decisions", help="write every Yes/No answer here, for suggest_fixes.py --previous")
    ap.add_argument("--strip-only", action="store_true", help="only remove this skill's tabs and notes")
    ap.add_argument("--formula", nargs=2, action="append", default=[], metavar=("CELL", "FORMULA"),
                    help='set a formula decided by hand, e.g. --formula "Summary!C8" "=Calc!N6"')
    ap.add_argument("--adopt", default="", help="fix ids to treat as Yes, e.g. F01,F05 (overrides the tab)")
    ap.add_argument("--decline", default="", help="fix ids to treat as No, e.g. F02")
    ns = ap.parse_args()
    split = lambda x: {i.strip().upper() for i in x.split(",") if i.strip()}  # noqa: E731
    main(ns.src, ns.out, ns.decisions, ns.strip_only, ns.formula, split(ns.adopt), split(ns.decline))
