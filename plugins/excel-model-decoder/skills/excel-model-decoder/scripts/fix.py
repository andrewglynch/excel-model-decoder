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
output for Claude to do by hand or explain. Every Yes/No answer is written to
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


def style_like(edit, col, want_pct):
    """A style index from an existing value cell in this column (percent-formatted if wanted)."""
    styles = PK.parse(edit.root / "xl/styles.xml").getroot()
    xfs = styles.find(N + "cellXfs")
    nfs = styles.find(N + "numFmts")
    fmts = {f.get("numFmtId"): f.get("formatCode") for f in (nfs if nfs is not None else [])}
    best = None
    for ref, c in edit.cells.items():
        if rc(ref)[1] != col or c.find(N + "v") is None or c.get("t") not in (None, "n"):
            continue
        s = int(c.get("s", "0"))
        fid = xfs[s].get("numFmtId", "0")
        code = fmts.get(fid, {"9": "0%", "10": "0.00%"}.get(fid, ""))
        is_pct = "%" in code
        if is_pct == want_pct and "y" not in code.lower() and "d" not in code.lower():
            return s
        best = best if best is not None else s
    return best


def apply_fixes(root, src, adopted, hand=()):
    root = Path(root)
    wbf = openpyxl.load_workbook(src)         # formulas, with shared formulas expanded
    edits = {}

    def edit(name):
        if name not in edits:
            ws = wbf[name]
            edits[name] = SheetEdit(root, name, {c.coordinate: c.value for row in ws.iter_rows() for c in row
                                                 if c.value is not None})
        return edits[name]

    done, manual, problems = [], [], []

    # move numbers out of formulas: inputs go in a block under the input tab's last row
    moves = [s for s in adopted if s["type"] == "move_hardcode"]
    by_target = defaultdict(list)
    for s in moves:
        by_target[s.get("target")].append(s)
    for target, lst in by_target.items():
        if not target or target not in wbf.sheetnames:
            for s in lst:
                problems.append(f"{s['id']}: no input tab to move {s['number']} to; Claude to place it by hand")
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
        e.put_text(f"{get_column_letter(lab_col)}{r}", "Moved out of formulas", lab_style)
        e.widen(lab_col, max(len(s["label"]) for s in lst) * 1.15 + 2)
        for s in lst:
            r += 1
            num = float(s["number"])
            pct = 0 < abs(num) < 1
            e.put_text(f"{get_column_letter(lab_col)}{r}", s["label"], lab_style)
            e.put_number(f"{get_column_letter(val_col)}{r}", s["number"], style_like(e, val_col, pct))
            ref = f"{PK.quote_sheet(target)}!${get_column_letter(val_col)}${r}"
            changed = 0
            for cell in s["cells"]:
                fe = edit(s["sheet"])
                f = fe.formula(cell)
                if not f:
                    continue
                tok = Tokenizer(f)
                hits = [t for t in buried_tokens(tok.items) if float(t.value) == num]
                for t in hits:
                    t.value = ref
                if hits:
                    fe.set_formula(cell, "=" + "".join(t.value for t in tok.items))
                    changed += 1
            done.append(f"{s['id']}: {s['number']} moved to {target}!{get_column_letter(val_col)}{r} "
                        f"('{s['label']}'); {changed} formula(s) now point at it")

    for s in adopted:
        if s["type"] == "align_formula":
            edit(s["sheet"]).set_formula(s["cell"], s["formula"])
            done.append(f"{s['id']}: {s['sheet']}!{s['cell']} now {s['formula']}")
    for ref, formula in hand:
        sheet, cell = ref.rsplit("!", 1)
        sheet = sheet.strip("'").replace("''", "'")
        edit(sheet).set_formula(cell.replace("$", ""), formula)
        done.append(f"{ref} now {formula}")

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
        add_checks(root, wbf, checks)
        done += [f"{s['id']}: check added - {s['name']}" for s in checks]

    manual += [s for s in adopted if s["type"] == "manual"]
    return done, manual, problems


def add_checks(root, wbf, new):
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
    styles = AP.Styles(Path(root) / "xl/styles.xml")
    AP.write_rows_sheet(root, rows, styles, CHECKS, [2.5, 52, 14, 14], table_width=3)
    styles.save()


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


def main(src, out, decisions=None, strip_only=False, hand=()):
    choices = [] if strip_only else read_choices(src)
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
    ns = ap.parse_args()
    main(ns.src, ns.out, ns.decisions, ns.strip_only, ns.formula)
