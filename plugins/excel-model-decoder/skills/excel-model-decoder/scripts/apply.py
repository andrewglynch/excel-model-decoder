#!/usr/bin/env python3
"""
Repaint a COPY of a workbook to the modelling conventions.

Usage:
    python apply.py <original.xlsx> <analysis.json> <output.xlsx> [--map map.json]
    python apply.py <original.xlsx> <output.xlsx> --map map.json --map-only

--map adds a black "Model map" tab (from map_workbook.py) after the Legend.
--map-only adds just the Model map, as the first tab, with no repaint.

Edits only formatting inside the file (styles.xml, cell style indices, tab
colours, gridlines, horizontal and vertical alignment), adds a black "Legend"
control tab at the FRONT that
explains every colour, and a black "Change log" control tab at the end
listing what was flagged. Formulas,
values, cached results, external links, images, comments, names and
everything else are left byte-for-byte as they were.

analysis.json must have "tab_types" filled in for every sheet:
    input | calculation | output | divider | control
and may carry "overrides": {"Sheet name!A1": "<category>"}.
"""
import copy
import datetime as dt
import json
import re
import shutil
import sys
import tempfile
import zipfile
from collections import Counter, defaultdict
from pathlib import Path

from lxml import etree
from openpyxl.utils import column_index_from_string, get_column_letter, range_boundaries

sys.path.insert(0, str(Path(__file__).resolve().parent))
import palette as _P  # noqa: E402
import package as PK  # noqa: E402
from legend import COLUMN_WIDTHS as LEGEND_WIDTHS, TITLE as LEGEND_TITLE, legend_layout  # noqa: E402

NS = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
RNS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
PNS = "http://schemas.openxmlformats.org/package/2006/relationships"
CTNS = "http://schemas.openxmlformats.org/package/2006/content-types"
N = "{%s}" % NS

# ---- the conventions -------------------------------------------------------
FILL, DASHED, TAB, BORDER_COLOUR = _P.FILL, _P.DASHED, _P.TAB, _P.BORDER_COLOUR
RULE_COLOUR = "D9D9D9"   # thin line under table rows on the Model map
FONT_MODE = {
    "header": "whitebold", "buried": "white", "inconsistent": "white",
    "hardcoded": "black", "formula": "black", "link": "black", "output": "black",
    "final": "black", "note": "black", "blank": "keep",
}
LABEL = {
    "inconsistent": "Inconsistent with surrounding formulas",
    "buried": "Formula with a hard-coded number inside",
    "header": "Header / row label",
    "hardcoded": "Hard-coded value",
    "formula": "Formula",
    "link": "Direct link or lookup",
    "output": "Output picked up elsewhere in the model",
    "final": "Final output for display",
    "note": "Note / free text",
}
FONT_ORDER = ["b", "i", "strike", "condense", "extend", "outline", "shadow", "u",
              "vertAlign", "sz", "color", "name", "family", "charset", "scheme"]


class Styles:
    def __init__(self, path):
        self.path = path
        self.tree = etree.parse(str(path))
        r = self.tree.getroot()
        self.fonts = r.find(N + "fonts")
        self.fills = r.find(N + "fills")
        self.borders = r.find(N + "borders")
        self.xfs = r.find(N + "cellXfs")
        self.font_cache, self.fill_cache, self.border_cache, self.xf_cache = {}, {}, {}, {}

    def _add(self, parent, el):
        parent.append(el)
        parent.set("count", str(len(parent)))
        return len(parent) - 1

    def font(self, base_id, mode):
        if mode == "keep":
            return base_id
        key = (base_id, mode)
        if key in self.font_cache:
            return self.font_cache[key]
        src = self.fonts[base_id] if base_id < len(self.fonts) else self.fonts[0]
        parts = {etree.QName(c).localname: c for c in src}
        new = etree.Element(N + "font")
        colour = "FFFFFFFF" if mode in ("white", "whitebold") else "FF000000"
        parts["color"] = etree.Element(N + "color", rgb=colour)
        if mode in ("whitebold", "blackbold"):
            parts["b"] = etree.Element(N + "b")
        for name in FONT_ORDER:
            if name in parts:
                new.append(copy.deepcopy(parts[name]) if parts[name].getparent() is not None else parts[name])
        self.font_cache[key] = self._add(self.fonts, new)
        return self.font_cache[key]

    def fill(self, hexcode):
        if hexcode is None:
            return 0
        if hexcode in self.fill_cache:
            return self.fill_cache[hexcode]
        f = etree.Element(N + "fill")
        p = etree.SubElement(f, N + "patternFill", patternType="solid")
        etree.SubElement(p, N + "fgColor", rgb="FF" + hexcode)
        etree.SubElement(p, N + "bgColor", indexed="64")
        self.fill_cache[hexcode] = self._add(self.fills, f)
        return self.fill_cache[hexcode]

    def border(self, dashed):
        if dashed in self.border_cache:
            return self.border_cache[dashed]
        b = etree.Element(N + "border")
        for side in ("left", "right", "top", "bottom"):
            s = etree.SubElement(b, N + side)
            if dashed:
                s.set("style", "dashed")
                etree.SubElement(s, N + "color", rgb="FF" + BORDER_COLOUR)
        etree.SubElement(b, N + "diagonal")
        self.border_cache[dashed] = self._add(self.borders, b)
        return self.border_cache[dashed]

    def xf(self, base_xf, cat):
        key = (base_xf, cat)
        if key in self.xf_cache:
            return self.xf_cache[key]
        src = self.xfs[base_xf] if base_xf < len(self.xfs) else self.xfs[0]
        new = copy.deepcopy(src)
        new.set("fontId", str(self.font(int(src.get("fontId", "0")), FONT_MODE[cat])))
        new.set("fillId", str(self.fill(FILL[cat])))
        new.set("borderId", str(self.border(cat in DASHED)))
        for a in ("applyFont", "applyFill", "applyBorder"):
            new.set(a, "1")
        self.xf_cache[key] = self._add(self.xfs, new)
        return self.xf_cache[key]

    def tab_swatch(self, hexcode, white):
        """xf for a plain cell filled with a tab colour (used on the Legend)."""
        key = ("tab", hexcode, white)
        if key in self.xf_cache:
            return self.xf_cache[key]
        new = copy.deepcopy(self.xfs[0])
        new.set("fontId", str(self.font(int(self.xfs[0].get("fontId", "0")), "white" if white else "black")))
        new.set("fillId", str(self.fill(hexcode)))
        new.set("borderId", str(self.border(False)))
        for a in ("applyFont", "applyFill", "applyBorder"):
            new.set(a, "1")
        self.xf_cache[key] = self._add(self.xfs, new)
        return self.xf_cache[key]

    def underlined(self, xf_id):
        """Copy of an xf with underlined text (in-workbook links on control tabs).
        Links stay black: blue means "input" in these conventions."""
        key = ("u", xf_id)
        if key in self.xf_cache:
            return self.xf_cache[key]
        new = copy.deepcopy(self.xfs[xf_id])
        src = self.fonts[int(new.get("fontId", "0"))]
        f = copy.deepcopy(src)
        if f.find(N + "u") is None:
            parts = {etree.QName(c).localname: c for c in f}
            parts["u"] = etree.Element(N + "u")
            f = etree.Element(N + "font")
            for name in FONT_ORDER:
                if name in parts:
                    f.append(parts[name])
        new.set("fontId", str(self._add(self.fonts, f)))
        new.set("applyFont", "1")
        self.xf_cache[key] = self._add(self.xfs, new)
        return self.xf_cache[key]

    def aligned(self, xf_id, horizontal, indent=None, wrap=False):
        """Copy of an xf with horizontal alignment set (None = leave as is) and vertical centre.

        Wrap text, indent and rotation already on the cell are kept. indent (in
        characters) pads the cell from the side it is aligned to.
        """
        key = ("align", xf_id, horizontal, indent, wrap)
        if key in self.xf_cache:
            return self.xf_cache[key]
        new = copy.deepcopy(self.xfs[xf_id])
        old = new.find(N + "alignment")
        keep = {}
        if old is not None:
            keep = {k: v for k, v in old.attrib.items() if k not in ("horizontal", "vertical")}
            if horizontal is None and old.get("horizontal"):
                keep["horizontal"] = old.get("horizontal")
            if horizontal != "left":
                keep.pop("indent", None)
            new.remove(old)
        al = etree.Element(N + "alignment", vertical="center")
        if horizontal:
            al.set("horizontal", horizontal)
        for k, v in keep.items():
            al.set(k, v)
        if indent:
            al.set("indent", str(indent))
        if wrap:
            al.set("wrapText", "1")
        prot = new.find(N + "protection")
        if prot is not None:
            prot.addprevious(al)
        else:
            new.append(al)
        new.set("applyAlignment", "1")
        self.xf_cache[key] = self._add(self.xfs, new)
        return self.xf_cache[key]

    def numfmt(self, xf_id, code):
        """Copy of an xf with a number format applied (custom formats are added once)."""
        if not code or code == "General":
            return xf_id
        key = ("numfmt", xf_id, code)
        if key in self.xf_cache:
            return self.xf_cache[key]
        root = self.tree.getroot()
        nfs = root.find(N + "numFmts")
        if nfs is None:
            nfs = etree.Element(N + "numFmts", count="0")
            root.insert(0, nfs)
        fid = next((int(f.get("numFmtId")) for f in nfs if f.get("formatCode") == code), None)
        if fid is None:
            fid = max([163] + [int(f.get("numFmtId")) for f in nfs]) + 1
            etree.SubElement(nfs, N + "numFmt", numFmtId=str(fid), formatCode=code)
            nfs.set("count", str(len(nfs)))
        new = copy.deepcopy(self.xfs[xf_id])
        new.set("numFmtId", str(fid))
        new.set("applyNumberFormat", "1")
        self.xf_cache[key] = self._add(self.xfs, new)
        return self.xf_cache[key]

    def bold(self, xf_id):
        """Copy of an xf in bold black text (section titles on control tabs)."""
        key = ("bold", xf_id)
        if key in self.xf_cache:
            return self.xf_cache[key]
        new = copy.deepcopy(self.xfs[xf_id])
        new.set("fontId", str(self.font(int(new.get("fontId", "0")), "blackbold")))
        new.set("applyFont", "1")
        self.xf_cache[key] = self._add(self.xfs, new)
        return self.xf_cache[key]

    def underline(self, xf_id):
        """Copy of an xf with a thin light grey line underneath (table rows on control tabs)."""
        key = ("rule", xf_id)
        if key in self.xf_cache:
            return self.xf_cache[key]
        if "rule" not in self.border_cache:
            b = etree.Element(N + "border")
            for side in ("left", "right", "top"):
                etree.SubElement(b, N + side)
            bt = etree.SubElement(b, N + "bottom", style="thin")
            etree.SubElement(bt, N + "color", rgb="FF" + RULE_COLOUR)
            etree.SubElement(b, N + "diagonal")
            self.border_cache["rule"] = self._add(self.borders, b)
        new = copy.deepcopy(self.xfs[xf_id])
        new.set("borderId", str(self.border_cache["rule"]))
        new.set("applyBorder", "1")
        self.xf_cache[key] = self._add(self.xfs, new)
        return self.xf_cache[key]

    def save(self):
        self.tree.write(str(self.path), xml_declaration=True, encoding="UTF-8", standalone=True)


def sheet_paths(root):
    wb = etree.parse(str(root / "xl/workbook.xml"))
    rels = etree.parse(str(root / "xl/_rels/workbook.xml.rels"))
    rmap = {r.get("Id"): r.get("Target") for r in rels.getroot()}
    out = {}
    for s in wb.getroot().find(N + "sheets"):
        t = rmap[s.get("{%s}id" % RNS)]
        t = t.lstrip("/")
        out[s.get("name")] = root / (t if t.startswith("xl/") else "xl/" + t)
    return out


def contains(boxes, r, c):
    return any(b[0] <= r <= b[2] and b[1] <= c <= b[3] for b in boxes)


def finalise_categories(a):
    """Apply tab-type-dependent rules and overrides; returns {sheet: {coord: cat}}."""
    cats = {}
    for name, s in a["sheets"].items():
        ttype = a["tab_types"][name]
        boxes = a["ref_boxes"].get(name, [])
        m = {}
        for coord, d in s["cells"].items():
            cat = d["cat"]
            if cat in ("formula", "link") and d.get("output_candidate") == "strong" \
                    and a.get("apply_strong_outputs", True):
                cat = "output"
            elif cat in ("formula", "link") and ttype == "output":
                col, row = re.match(r"([A-Z]+)(\d+)", coord).groups()
                if not contains(boxes, int(row), column_index_from_string(col)):
                    cat = "final"
            m[coord] = cat
        cats[name] = m
    for key, cat in a.get("overrides", {}).items():
        sheet, coord = key.rsplit("!", 1)
        sheet = sheet.strip("'").replace("''", "'")
        cats[sheet][coord.replace("$", "")] = cat
    return cats


def repaint_sheet(path, cats, styles, merged, tab_hex):
    tree = etree.parse(str(path))
    root = tree.getroot()
    # merged areas inherit the anchor's category
    for rng in merged:
        c1, r1, c2, r2 = range_boundaries(rng)
        anchor = f"{get_column_letter(c1)}{r1}"
        if anchor in cats:
            for r in range(r1, r2 + 1):
                for c in range(c1, c2 + 1):
                    cats.setdefault(f"{get_column_letter(c)}{r}", cats[anchor])
    sd = root.find(N + "sheetData")
    merged_cells = set()
    for rng in merged:
        c1, r1, c2, r2 = range_boundaries(rng)
        merged_cells |= {(r, c) for r in range(r1, r2 + 1) for c in range(c1, c2 + 1)}
    # what each populated cell holds: "num" (numbers, dates) or "text" (text, booleans, errors)
    kind, cat_at = {}, {}
    for row in sd:
        for c in row:
            if c.find(N + "v") is None and c.find(N + "is") is None and c.find(N + "f") is None:
                continue
            col, rr = re.match(r"([A-Z]+)(\d+)", c.get("r")).groups()
            key = (int(rr), column_index_from_string(col))
            kind[key] = "num" if c.get("t") in (None, "n", "d") else "text"
            cat_at[key] = cats.get(c.get("r"), "blank")

    def horizontal(key):
        """Text left, numbers right; a header follows the data beneath it (row labels stay left)."""
        if key in merged_cells:
            return None                      # leave merged titles as they are
        if cat_at[key] != "header":
            return "right" if kind[key] == "num" else "left"
        r, c = key
        for rr in range(r + 1, r + 6):       # first non-header cell below, within a few rows
            if (rr, c) in cat_at and cat_at[(rr, c)] not in ("header", "blank", "note"):
                return "right" if kind[(rr, c)] == "num" else "left"
        return "left"

    for row in sd:
        if row.get("s") is not None:
            row.set("s", str(styles.xf(int(row.get("s")), "blank")))
        for c in row:
            cat = cats.get(c.get("r"), "blank")
            xf = styles.xf(int(c.get("s", "0")), cat)
            col, rr = re.match(r"([A-Z]+)(\d+)", c.get("r")).groups()
            key = (int(rr), column_index_from_string(col))
            if key in kind and cat != "blank":
                xf = styles.aligned(xf, horizontal(key))
            c.set("s", str(xf))
    cols = root.find(N + "cols")
    if cols is not None:
        for col in cols:
            if col.get("style") is not None:
                col.set("style", str(styles.xf(int(col.get("style")), "blank")))
    # tab colour
    pr = root.find(N + "sheetPr")
    if pr is None:
        pr = etree.Element(N + "sheetPr")
        root.insert(0, pr)
    old = pr.find(N + "tabColor")
    if old is not None:
        pr.remove(old)
    if tab_hex:
        pr.insert(0, etree.Element(N + "tabColor", rgb="FF" + tab_hex))
    # gridlines off
    for sv in root.iter(N + "sheetView"):
        sv.set("showGridLines", "0")
    tree.write(str(path), xml_declaration=True, encoding="UTF-8", standalone=True)


def compress(coords):
    """Collapse a list of A1 coords into short range text."""
    pts = sorted((column_index_from_string(re.match(r"[A-Z]+", c).group()),
                  int(re.search(r"\d+", c).group())) for c in coords)
    by_col = defaultdict(list)
    for col, row in pts:
        by_col[col].append(row)
    runs = []
    for col, rows in by_col.items():
        start = prev = rows[0]
        for r in rows[1:] + [None]:
            if r is not None and r == prev + 1:
                prev = r
                continue
            runs.append((start, col, prev, col))
            if r is not None:
                start = prev = r
    # merge horizontally adjacent runs with the same rows
    runs.sort(key=lambda x: (x[0], x[2], x[1]))
    merged = []
    for r in runs:
        if merged and merged[-1][0] == r[0] and merged[-1][2] == r[2] and merged[-1][3] + 1 == r[1]:
            merged[-1] = (r[0], merged[-1][1], r[2], r[3])
        else:
            merged.append(r)
    txt = []
    for r1, c1, r2, c2 in merged:
        a = f"{get_column_letter(c1)}{r1}"
        b = f"{get_column_letter(c2)}{r2}"
        txt.append(a if a == b else f"{a}:{b}")
    return ", ".join(txt[:8]) + (f" (+{len(txt) - 8} more)" if len(txt) > 8 else "")


def build_log(a, cats, source_name):
    """Return list of rows; each row is a list of (value, category_or_None)."""
    rows = []
    H = "header"
    today = dt.date.today().strftime("%d %B %Y")
    rows.append([("Model conventions change log", H)])
    rows.append([(f"Source file: {source_name}", None)])
    rows.append([(f"Run on: {today}. Applied to a copy; the original file is unchanged.", None)])
    rows.append([])
    rows.append([(f"What each colour means: see the {LEGEND_TITLE} tab at the front of the workbook.", None)])
    rows.append([])
    rows.append([("Tab", H), ("Visibility", H), ("Tab type", H), ("Cells repainted", H)])
    for name in a["sheet_order"]:
        s = a["sheets"][name]
        rows.append([(name, None), (s["state"], None), (a["tab_types"][name], None),
                     (len(s["cells"]), None)])
    rows.append([])

    # inconsistent
    rows.append([("Inconsistent formulas (dark red)", H), ("Cell", H), ("Formula or value", H), ("Why flagged", H)])
    for name in a["sheet_order"]:
        items = [(c, d) for c, d in a["sheets"][name]["cells"].items() if cats[name].get(c) == "inconsistent"]
        # group rows of identical-shape flags (e.g. a whole row pointing at the wrong place)
        bucket = defaultdict(list)
        for c, d in items:
            bucket[(d.get("shape", ""), d.get("why", "")[:12])].append((c, d))
        for (_, _), lst in bucket.items():
            c0, d0 = lst[0]
            rows.append([(name, None), (compress([c for c, _ in lst]), None),
                         (str(d0.get("f", "")), None), (d0.get("why", ""), None)])
    rows.append([])

    # buried
    rows.append([("Hard-coded numbers inside formulas (pink)", H), ("Cells", H), ("Example formula", H), ("Numbers found", H)])
    for name in a["sheet_order"]:
        bucket = defaultdict(list)
        for c, d in a["sheets"][name]["cells"].items():
            if cats[name].get(c) == "buried":
                bucket[(d.get("shape", c), tuple(d.get("nums", [])))].append((c, d))
        for (_, nums), lst in bucket.items():
            rows.append([(name, None), (compress([c for c, _ in lst]), None),
                         (lst[0][1].get("f", ""), None), (", ".join(nums), None)])
    rows.append([])

    # outputs
    rows.append([("Outputs coloured green", H), ("Cells", H), ("Basis", H)])
    for name in a["sheet_order"]:
        lst = [c for c, k in cats[name].items() if k == "output"]
        if lst:
            rows.append([(name, None), (compress(lst), None),
                         ("Total-type formula at the edge of a block, picked up by another tab", None)])
    rows.append([])
    rows.append([("Possible outputs (left orange or grey)", H), ("Cells", H)])
    rows.append([("Promote to green any that are genuine results of the tab.", None)])
    for name in a["sheet_order"]:
        lst = [c for c, d in a["sheets"][name]["cells"].items()
               if d.get("output_candidate") == "weak" and cats[name].get(c) in ("formula", "link")]
        if lst:
            rows.append([(name, None), (compress(lst), None)])
    rows.append([])

    rows.append([("Things to know", H)])
    hidden = [n for n in a["sheet_order"] if a["sheets"][n]["state"] != "visible"]
    if hidden:
        rows.append([("Hidden tabs were repainted too: " + ", ".join(hidden), None)])
    cf = [f"{n} ({a['sheets'][n]['conditional_formats']})" for n in a["sheet_order"]
          if a["sheets"][n]["conditional_formats"]]
    if cf:
        rows.append([("Conditional formatting was left in place and may override fills on: " + ", ".join(cf), None)])
    if a.get("has_external_links"):
        rows.append([("The workbook links to other files. Links were left untouched; formulas using them are classified like any other.", None)])
    rows.append([("Alignment was set to the conventions (text left, numbers right, vertical centre). Nothing was moved: content still starts where it did.", None)])
    rows.append([("Links with a sign flip (=-A1) and lookups wrapped in IFERROR are treated as links (grey).", None)])
    rows.append([("The inconsistency check compares formula shape with neighbours. It will not catch a formula with the right shape pointing at the wrong row.", None)])
    rows.append([("This is an automated first pass. Check the flagged cells before relying on the result.", None)])
    return rows


def write_log_sheet(root, rows, styles):
    return write_rows_sheet(root, rows, styles, "Change log", [2.5, 48, 34, 60, 50])


class Formula(str):
    """A cell value to write as a formula (without the leading =) rather than text."""


PICTURE = "\x00picture"   # a row holding only this marks where the flow map goes
ROW_PX = 20                # a default 15pt row is 20 pixels high


def write_rows_sheet(root, rows, styles, title, widths, position=None, first=False, table_width=None,
                     shapes=None, validations=(), hidden_cols=(), wrap_cols=(), freeze_row=None):
    """A black control tab built from rows of cells, starting in B2.

    Each cell is (value, style[, number_format[, link]]). style is None (plain),
    "header" (navy bar), "title" (bold section title) or a category. link is a
    place in the workbook such as 'Inputs'!C7; the cell becomes a clickable link.
    A Formula value is written as a formula.

    table_width: header rows are extended to that many columns so every bar is the
    same width, and table rows get a thin line underneath.
    shapes: a diagram.layout() flow map, drawn as Excel shapes where a row holds only
    PICTURE; enough empty rows are left for it.
    validations: [(sqref, "Yes,No")] dropdown lists. hidden_cols: 1-based column
    numbers to hide. wrap_cols: 1-based columns whose text wraps (rows grow to fit).
    """
    if shapes:
        out = []
        for row in rows:
            if row and row[0][0] == PICTURE:
                out.append([(PICTURE, None)])
                out += [[] for _ in range(-(-shapes["height"] // ROW_PX))]
            else:
                out.append(row)
        rows = out
    base = 0
    sid = {k: styles.xf(base, k) for k in FILL if k != "blank"}
    plain = styles.xf(base, "note")
    sid["title"] = styles.bold(plain)
    ws = etree.Element(N + "worksheet", nsmap={None: NS, "r": RNS})
    pr = etree.SubElement(ws, N + "sheetPr")
    etree.SubElement(pr, N + "tabColor", rgb="FF" + TAB["control"])
    etree.SubElement(pr, N + "pageSetUpPr", fitToPage="1")
    svs = etree.SubElement(ws, N + "sheetViews")
    sv = etree.SubElement(svs, N + "sheetView", showGridLines="0", workbookViewId="0")
    if first:
        sv.set("tabSelected", "1")
    if freeze_row:
        etree.SubElement(sv, N + "pane", ySplit=str(freeze_row - 1), topLeftCell=f"A{freeze_row}",
                         activePane="bottomLeft", state="frozen")
    etree.SubElement(ws, N + "sheetFormatPr", defaultRowHeight="15")
    cols = etree.SubElement(ws, N + "cols")
    # column A stays empty and narrow: the tab starts in B2 like every other tab
    for i, w in enumerate(widths, start=1):
        c = etree.SubElement(cols, N + "col", min=str(i), max=str(i), width=str(w), customWidth="1")
        if i in hidden_cols:
            c.set("hidden", "1")
    sd = etree.SubElement(ws, N + "sheetData")

    def is_num(v):
        return isinstance(v, (int, float)) and not isinstance(v, bool)

    def is_header_row(row):
        return bool(row) and all(len(x) > 1 and x[1] == "header" for x in row)

    def header_align(ri, ci):
        """A column header sits right if the column below it holds numbers, else left."""
        for row in rows[ri + 1:]:
            if not row or is_header_row(row):
                break
            if ci < len(row) and is_num(row[ci][0]):
                return "right"
        return "left"

    links, pic_row = [], None
    for ri, row in enumerate(rows):
        r = etree.SubElement(sd, N + "row", r=str(ri + 2))
        if row and row[0][0] == PICTURE:
            pic_row = ri + 1          # 0-based row index of this sheet row
            continue
        header = is_header_row(row)
        table_row = table_width and not header and len(row) >= 2
        cells = list(row)
        if table_width and (header or table_row):
            pad = ("", "header") if header else ("", None)
            cells += [pad] * (table_width - len(cells))
        lines = 1
        for ci, cell in enumerate(cells):
            val, cat = cell[0], cell[1]
            nf = cell[2] if len(cell) > 2 else None
            link = cell[3] if len(cell) > 3 else None
            col = ci + 2
            ref = f"{get_column_letter(col)}{ri + 2}"
            if cat == "header":
                h = header_align(ri, ci) if ci < len(row) else "left"
            else:
                h = "right" if is_num(val) else "left"
            xf = sid[cat] if cat else plain
            if is_num(val):
                xf = styles.numfmt(xf, nf)
            if link and val != "":
                xf = styles.underlined(xf)
                links.append((ref, link, str(val)))
            if table_row and cat not in DASHED:
                xf = styles.underline(xf)
            # pad left-aligned text after the first column, so it never runs
            # straight on from a right-aligned number in the column before
            pad = 1 if table_width and ci > 0 and h == "left" else None
            wrap = col in wrap_cols and not header
            if wrap and isinstance(val, str) and val:
                chars = max(8, int(widths[col - 1] * 1.15) - 2)
                lines = max(lines, sum(-(-len(p) // chars) or 1 for p in val.split("\n")))
            s = str(styles.aligned(xf, h, indent=pad, wrap=wrap))
            if isinstance(val, Formula):
                c = etree.SubElement(r, N + "c", r=ref, s=s)
                etree.SubElement(c, N + "f").text = str(val).lstrip("=")
            elif val == "":
                etree.SubElement(r, N + "c", r=ref, s=s)
            elif is_num(val):
                c = etree.SubElement(r, N + "c", r=ref, s=s)
                etree.SubElement(c, N + "v").text = str(val)
            else:
                c = etree.SubElement(r, N + "c", r=ref, s=s, t="inlineStr")
                is_ = etree.SubElement(c, N + "is")
                t = etree.SubElement(is_, N + "t")
                t.text = str(val)
                t.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
        if lines > 1:
            r.set("ht", str(15 * lines + 3))
            r.set("customHeight", "1")
    if validations:
        dvs = etree.SubElement(ws, N + "dataValidations", count=str(len(validations)))
        for sqref, options in validations:
            dv = etree.SubElement(dvs, N + "dataValidation", type="list", allowBlank="1",
                                  showErrorMessage="1", sqref=sqref)
            etree.SubElement(dv, N + "formula1").text = '"' + options + '"'
    PK.add_hyperlinks(ws, links)
    etree.SubElement(ws, N + "pageMargins", left="0.5", right="0.5", top="0.6",
                     bottom="0.6", header="0.3", footer="0.3")
    etree.SubElement(ws, N + "pageSetup", orientation="landscape", fitToWidth="1", fitToHeight="0")

    part, name = register_sheet(root, ws, title, first=first, position=position)
    if shapes and pic_row is not None:
        t = PK.parse(Path(root) / part)
        x0 = int(widths[0] * 7 + 5) + 2                   # just inside column B
        PK.add_shapes(root, part, t.getroot(), shapes, x0, pic_row * ROW_PX + 4)
        PK.write(t, Path(root) / part)
    return part, name


def register_sheet(root, ws, base_name, first=False, position=None):
    """Write a worksheet part and register it in the package.

    first=True puts the tab at the front of the workbook and makes it the tab
    that opens. Because tab-specific things in workbook.xml point at tabs by
    POSITION (localSheetId on defined names such as print areas and local
    named ranges, activeTab and firstSheet on the window), those positions are
    shifted by one so nothing ends up pointing at the wrong tab.
    """
    wdir = root / "xl/worksheets"
    n = 1
    while (wdir / f"sheet{n}.xml").exists():
        n += 1
    part = wdir / f"sheet{n}.xml"
    etree.ElementTree(ws).write(str(part), xml_declaration=True, encoding="UTF-8", standalone=True)

    rels_p = root / "xl/_rels/workbook.xml.rels"
    rels = etree.parse(str(rels_p))
    ids = {r.get("Id") for r in rels.getroot()}
    k = 1
    while f"rId{k}" in ids:
        k += 1
    rid = f"rId{k}"
    etree.SubElement(rels.getroot(), "{%s}Relationship" % PNS, Id=rid,
                     Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet",
                     Target=f"worksheets/sheet{n}.xml")
    rels.write(str(rels_p), xml_declaration=True, encoding="UTF-8", standalone=True)

    wb_p = root / "xl/workbook.xml"
    wb = etree.parse(str(wb_p))
    wroot = wb.getroot()
    sheets = wroot.find(N + "sheets")
    names = {sh.get("name") for sh in sheets}
    name, i = base_name, 2
    while name in names:
        name, i = f"{base_name} {i}", i + 1
    max_id = max(int(sh.get("sheetId")) for sh in sheets)
    el = etree.Element(N + "sheet", name=name, sheetId=str(max_id + 1))
    el.set("{%s}id" % RNS, rid)
    if first:
        sheets.insert(0, el)
        dn = wroot.find(N + "definedNames")
        if dn is not None:
            for d in dn:
                if d.get("localSheetId") is not None:
                    d.set("localSheetId", str(int(d.get("localSheetId")) + 1))
        bv = wroot.find(N + "bookViews")
        if bv is not None:
            for wv in bv:
                wv.set("activeTab", "0")
                wv.set("firstSheet", "0")
        # only the new tab may be selected, or Excel opens with tabs grouped
        for p in sheet_paths(root).values():
            if p.exists() and p != part:
                t = etree.parse(str(p))
                changed = False
                for sv in t.getroot().iter(N + "sheetView"):
                    if sv.get("tabSelected") is not None:
                        del sv.attrib["tabSelected"]
                        changed = True
                if changed:
                    t.write(str(p), xml_declaration=True, encoding="UTF-8", standalone=True)
    elif position is not None and position < len(sheets):
        sheets.insert(position, el)
        dn = wroot.find(N + "definedNames")
        if dn is not None:
            for d in dn:
                if d.get("localSheetId") is not None and int(d.get("localSheetId")) >= position:
                    d.set("localSheetId", str(int(d.get("localSheetId")) + 1))
        bv = wroot.find(N + "bookViews")
        if bv is not None:
            for wv in bv:
                for att in ("activeTab", "firstSheet"):
                    if wv.get(att) is not None and int(wv.get(att)) >= position:
                        wv.set(att, str(int(wv.get(att)) + 1))
    else:
        sheets.append(el)
    wb.write(str(wb_p), xml_declaration=True, encoding="UTF-8", standalone=True)

    ct_p = root / "[Content_Types].xml"
    ct = etree.parse(str(ct_p))
    etree.SubElement(ct.getroot(), "{%s}Override" % CTNS, PartName=f"/xl/worksheets/sheet{n}.xml",
                     ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml")
    ct.write(str(ct_p), xml_declaration=True, encoding="UTF-8", standalone=True)
    return f"xl/worksheets/sheet{n}.xml", name


def write_legend_sheet(root, styles):
    """Build the Legend tab (starts in B2, gridlines off, black tab) at the front."""
    right_cats = {"hardcoded", "formula", "link", "output", "final", "buried", "inconsistent"}
    plain = styles.aligned(styles.xf(0, "note"), "left")
    ws = etree.Element(N + "worksheet", nsmap={None: NS, "r": RNS})
    pr = etree.SubElement(ws, N + "sheetPr")
    etree.SubElement(pr, N + "tabColor", rgb="FF" + TAB["control"])
    etree.SubElement(pr, N + "pageSetUpPr", fitToPage="1")
    svs = etree.SubElement(ws, N + "sheetViews")
    etree.SubElement(svs, N + "sheetView", showGridLines="0", tabSelected="1", workbookViewId="0")
    etree.SubElement(ws, N + "sheetFormatPr", defaultRowHeight="15")
    cols = etree.SubElement(ws, N + "cols")
    for letter, w in LEGEND_WIDTHS.items():
        i = column_index_from_string(letter)
        etree.SubElement(cols, N + "col", min=str(i), max=str(i), width=str(w), customWidth="1")
    sd = etree.SubElement(ws, N + "sheetData")
    for rnum, cells in legend_layout():
        r = etree.SubElement(sd, N + "row", r=str(rnum))
        for letter, text, style in cells:
            if style is None:
                s = plain
            elif isinstance(style, tuple):
                s = styles.aligned(styles.tab_swatch(style[1], style[2]), "left")
            else:
                s = styles.aligned(styles.xf(0, style), "right" if style in right_cats else "left")
            c = etree.SubElement(r, N + "c", r=f"{letter}{rnum}", s=str(s))
            if text != "":
                c.set("t", "inlineStr")
                t = etree.SubElement(etree.SubElement(c, N + "is"), N + "t")
                t.text = text
                t.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
    etree.SubElement(ws, N + "pageMargins", left="0.7", right="0.7", top="0.75",
                     bottom="0.75", header="0.3", footer="0.3")
    etree.SubElement(ws, N + "pageSetup", orientation="landscape", fitToWidth="1", fitToHeight="0")
    return register_sheet(root, ws, LEGEND_TITLE, first=True)


MAP_WIDTHS = [2.5, 40, 24, 15, 20, 22, 46]   # column A (spacer), then B:G
MAP_TABLE_WIDTH = len(MAP_WIDTHS) - 1         # header bars and row lines run B:G
REF_SPLIT = re.compile(r"^(?:'((?:[^']|'')+)'|([^!:]+))!\$?([A-Z]+)\$?(\d+)(?::\$?([A-Z]+)\$?(\d+))?$")


def _v(d, key):
    """(value, number format) for a map cell. Prefer the raw number, so it stays a
    number and right-aligns, shown in the cell's own format from the model (a rate
    as a %, money with commas); else the text. Numbers are rounded so the map reads
    cleanly: 2 decimals, or 4 significant figures for small values such as rates."""
    v = d.get("raw")
    if v is None:
        return d[key], None
    if isinstance(v, float):
        v = round(v, 2) if abs(v) >= 1 else float(f"{v:.4g}")
        if v.is_integer():
            v = int(v)
    nf = d.get("numfmt") or "General"
    if nf == "General":
        nf = "#,##0" if isinstance(v, int) else ("#,##0.00" if abs(v) >= 1 else "0.00##")
    return v, nf


def cell_link(ref, sheets):
    """Link target for text such as Inputs!C7, 'P&L'!C5:N5, or None if it isn't a plain reference."""
    m = REF_SPLIT.match(str(ref).strip())
    if not m:
        return None
    sheet = (m.group(1) or m.group(2)).replace("''", "'")
    if sheet not in sheets:
        return None
    rng = f"{m.group(3)}{m.group(4)}" + (f":{m.group(5)}{m.group(6)}" if m.group(5) else "")
    return f"{PK.quote_sheet(sheet)}!{rng}"


def tab_link(name, sheets):
    return f"{PK.quote_sheet(name)}!A1" if name in sheets else None


TYPE_WORD = {"input": "Input", "calculation": "Calculation", "output": "Output", "control": "Checks / admin",
             "divider": "Divider"}


def norm_ref(ref):
    """'P&L'!$C$5 and P&L!C5 compare equal."""
    m = REF_SPLIT.match(str(ref).strip())
    if not m:
        return str(ref)
    sheet = (m.group(1) or m.group(2)).replace("''", "'")
    return f"{sheet}!{m.group(3)}{m.group(4)}" + (f":{m.group(5)}{m.group(6)}" if m.group(5) else "")


def build_map_rows(m, sheets, shapes=None, admin=(), types=None, story=None, objects_switched=False,
                   lookup=None):
    """Rows for the Model map tab, from map_workbook.py's map.json. Shortest useful first:
    Start here, the flow map, where to change things, where the answers are, things to
    watch; the tab-by-tab table last.
    sheets: tab names in the workbook (for links). shapes: the flow map layout, if drawn.
    admin: control tabs (Checks and the like), left out of the results. types: confirmed
    tab types. story: what Claude wrote (story.json): start_here, descriptions, key_inputs,
    headlines; Claude's lists replace the inferred ones. lookup(ref): (value, number format)."""
    story = story or {}
    start_here = story.get("start_here") or []
    descriptions = story.get("descriptions") or {}
    H, T = "header", "title"
    C = "#,##0"
    types = types or {}
    rows = [[("Model map", H)],
            [(f"How {m['file']} fits together. Generated {dt.date.today().strftime('%d %B %Y')}. "
              "Roles and labels are inferred from the layout, so check them. Underlined names and boxes on the "
              "map are links.", None)], []]
    n = 0

    def section(title):
        nonlocal n
        n += 1
        rows.append([(f"{n}. {title}", T)])

    def one_link(names):
        return tab_link(names[0], sheets) if len(names) == 1 else None

    if start_here:
        section("Start here")
        for line in list(start_here)[:3]:
            rows.append([(line, None)])
        rows.append([])

    if shapes:
        section("How the tabs fit together")
        more = shapes.get("hidden_links", 0)
        rows.append([("Each box opens its tab. Lines show which tab feeds which (thicker = more formulas"
                      + (f"; {more} smaller link{'s' if more != 1 else ''} not drawn" if more else "")
                      + "). The lines don't move if you drag a box.", None)])
        rows.append([(PICTURE, None)])
        rows.append([])

    if m["switches"]:
        section("Switches: scenario controls")
        rows.append([("Switch", H), ("Cell", H), ("Current", H), ("Options", H)])
        for d in m["switches"]:
            opts = str(d["options"]).strip('"').replace(",", ", ") or "-"
            rows.append([(d["label"] or "-", None), (d["cells"], None, None, cell_link(d["cells"], sheets)),
                         (d["current"] or "-", None), (opts, None)])
        rows.append([])

    section("Key inputs: change these to change the model")
    rows.append([("Input", H), ("Cell", H), ("Value", H), ("Formulas using it", H), ("Other tabs using it", H)])
    inferred = {norm_ref(d["cell"]): d for d in m["key_inputs"]}
    if story.get("key_inputs"):
        for item in story["key_inputs"][:15]:
            d = inferred.get(norm_ref(item["cell"]), {})
            v, nf = lookup(item["cell"]) if lookup else ("", None)
            rows.append([(item.get("label") or d.get("label") or "-", None),
                         (item["cell"], None, None, cell_link(item["cell"], sheets)), (v, None, nf),
                         (d.get("used_by", ""), None, C),
                         (", ".join(d.get("other_tabs", [])) or ("-" if d else ""), None, None,
                          one_link(d.get("other_tabs", [])) if d else None)])
    else:
        for d in m["key_inputs"][:12]:
            v, nf = _v(d, "value")
            rows.append([(d["label"] or "-", None), (d["cell"], None, None, cell_link(d["cell"], sheets)),
                         (v, None, nf), (d["used_by"], None, C),
                         (", ".join(d["other_tabs"]) or "-", None, None, one_link(d["other_tabs"]))])
    rows.append([])

    section("Headline results: where the answers are")
    rows.append([("Result", H), ("Cell", H), ("Latest value", H), ("Tab", H)])
    if story.get("headlines"):
        for item in story["headlines"][:12]:
            v, nf = lookup(item["cell"]) if lookup else ("", None)
            tab = norm_ref(item["cell"]).rsplit("!", 1)[0]
            rows.append([(item.get("label") or "-", None), (item["cell"], None, None, cell_link(item["cell"], sheets)),
                         (v, None, nf), (tab, None, None, tab_link(tab, sheets))])
    else:
        heads, seen = [], set()
        for e in m["end_results"]:
            if not e["headline"] or e["tab"] in admin or (e["label"], e["last_value"]) in seen:
                continue
            seen.add((e["label"], e["last_value"]))
            heads.append(e)
        heads = heads[:12]
        if not heads:      # nothing labelled like a headline: show what other tabs pick up instead
            heads = [dict(d, cells=d["cell"], last_value=d["value"], tab=d["cell"].rsplit("!", 1)[0].strip("'"))
                     for d in m["outputs_picked_up"][:8]]
        for d in heads:
            v, nf = _v(d, "last_value")
            ref = d.get("cell") or d["cells"]
            rows.append([(d["label"] or "-", None), (ref, None, None, cell_link(ref, sheets)),
                         (v, None, nf), (d["tab"], None, None, tab_link(d["tab"], sheets))])
    rows.append([])

    section("Things to watch")
    rows.append([("Issue", H), ("Detail", H)])
    for r in m["risks"] or [{"what": "Nothing obvious", "detail": "No structural red flags found."}]:
        detail = r["detail"]
        if objects_switched and r["what"] == "Pictures and shapes hidden":
            detail += " This decoded copy has it switched back on so the map shows; your original still hides them."
        rows.append([(r["what"], None), (detail, None)])
    rows.append([])

    section("Every tab, in the order data flows")
    rows.append([("Tab", H), ("Step", H), ("Type", H), ("Reads from", H), ("Feeds", H), ("What it holds", H)])
    tabs = [t for t in m["tabs"] if t["role"] != "divider" and types.get(t["name"]) != "divider"]
    dividers = [t["name"] for t in m["tabs"] if t["role"] == "divider" or types.get(t["name"]) == "divider"]
    for t in sorted(tabs, key=lambda t: (t["name"] in admin, t["layer"])):
        name = t["name"] + (" (hidden)" if t["state"] != "visible" else "")
        what = descriptions.get(t["name"]) or t["title"] or "; ".join(t["row_labels"][:4])
        kind = TYPE_WORD.get(types.get(t["name"]), t["role"].capitalize())
        rows.append([(name, None, None, tab_link(t["name"], sheets)),
                     ("-" if t["name"] in admin else t["layer"] + 1, None, "0"), (kind, None),
                     (", ".join(t["reads_from"]) or "-", None, None, one_link(t["reads_from"])),
                     (", ".join(t["feeds"]) or "-", None, None, one_link(t["feeds"])),
                     (what or "-", None)])
    if dividers:
        rows.append([("Section divider tabs: " + ", ".join(dividers) + ".", None)])
    return rows


FIX_WIDTHS = [2.5, 6, 9, 24, 14, 52, 52, 16, 30]   # A spacer, B:I (I holds the spec, hidden)
FIX_LIMIT = 10
FIX_HOW = {"auto": "Automatic", "claude": "Claude, by hand", "you": "You"}


def build_fixes_rows(fixes, sheets, total=None):
    """Rows for the Suggested fixes tab, from suggest_fixes.py's fixes.json (already ranked)."""
    H = "header"
    total = total or len(fixes)
    lead = ("Changes that would make this model easier to read and safer to use, most useful first. "
            "Nothing has been changed yet.")
    if total > len(fixes):
        lead += f" These are the top {len(fixes)} of {total}; ask Claude for the full list."
    rows = [[("Suggested fixes", H)],
            [(lead, None)],
            [("To adopt fixes: pick Yes or No in the Adopt? column, save, upload the file to Claude "
              "and ask it to apply your suggested fixes. Anything left blank is skipped.", None)], []]
    # one ranked table, most useful first: easier to read than groups, and the IDs stay in order
    rows.append([("ID", H), ("Adopt?", H), ("Where", H), ("Type", H), ("What's wrong", H),
                 ("Suggested fix", H), ("Applied by", H), ("Spec (used by the skill)", H)])
    first_data = len(rows) + 2
    for f in fixes:
        first_ref = re.split(r" and \d+ more", f["where"])[0]
        where_link = cell_link(first_ref, sheets) or tab_link(first_ref, sheets)
        rows.append([(f["id"], None), (f.get("adopt", ""), "hardcoded"), (f["where"], None, None, where_link),
                     (f["type_label"], None), (f["problem"], None), (f["fix"], None),
                     (FIX_HOW.get(f["how"], f["how"]), None),
                     (json.dumps(dict(f["spec"], type=f["type"], how=f["how"], key=f.get("key"))), None)])
    return rows, first_data


def make_lookup(src):
    """lookup(ref) -> (value, number format) from the saved results, for cells Claude lists in
    story.json. A range shows its first cell."""
    import openpyxl
    wb = openpyxl.load_workbook(src, data_only=True, read_only=True)

    def lookup(ref):
        m = REF_SPLIT.match(str(ref).strip())
        if not m:
            return "", None
        sheet = (m.group(1) or m.group(2)).replace("''", "'")
        if sheet not in wb.sheetnames:
            return "", None
        cell = wb[sheet][f"{m.group(3)}{m.group(4)}"]
        v = cell.value
        if isinstance(v, bool) or v is None:
            return ("" if v is None else str(v)), None
        if isinstance(v, (int, float)):
            return _v({"raw": v, "numfmt": cell.number_format}, "raw")
        if hasattr(v, "strftime"):
            return v.strftime("%d %b %Y"), None
        return str(v), None
    return lookup


def main(src, analysis, out, map_json=None, map_only=False, notes_json=None, fixes_json=None,
         diagram=True, types_json=None, overrides_json=None, story_json=None, change_log=False,
         fixes_limit=FIX_LIMIT):
    work = Path(tempfile.mkdtemp())
    with zipfile.ZipFile(src) as z:
        order = [i.filename for i in z.infolist()]
        z.extractall(work)
    already = PK.decoder_tabs(work)
    if already:
        shutil.rmtree(work)
        sys.exit(f"This workbook already has tabs from this skill ({', '.join(already)}). "
                 "Run fix.py --strip-only on it first, then analyse and map the stripped copy.")
    styles = Styles(work / "xl/styles.xml")
    extra, result = [], {"output": out}
    a, types = None, {}
    if not map_only or types_json:
        types = json.load(open(types_json)) if types_json else {}
    if not map_only:
        a = PK.load_analysis(analysis, types_json, overrides_json)
        types = a["tab_types"]
        missing = [n for n, t in a["tab_types"].items() if t not in TAB]
        if missing:
            sys.exit(f"Set tab types for: {missing}")
        a["has_external_links"] = any(n.startswith("xl/externalLinks/") for n in order)
        cats = finalise_categories(a)
        paths = sheet_paths(work)
        for name in a["sheet_order"]:
            repaint_sheet(paths[name], cats[name], styles, a["sheets"][name]["merged"],
                          TAB[a["tab_types"][name]])
        legend_part, result["legend_tab"] = write_legend_sheet(work, styles)
        extra.append(legend_part)
    sheets = [n for n, *_ in PK.sheet_list(work)]
    pos = 1 if not map_only else 0
    if map_json:
        m = json.load(open(map_json))
        lay = None
        if diagram:
            import diagram as DG
            lay = DG.layout(m, types)
            if PK.show_objects(work):          # Ctrl+6 would hide the map (and the user's own charts)
                result["objects_switched_on"] = True
        admin = {n for n, t in types.items() if t == "control"}
        story = json.load(open(story_json)) if story_json else {}
        lookup = make_lookup(src) if story.get("key_inputs") or story.get("headlines") else None
        part, result["map_tab"] = write_rows_sheet(
            work, build_map_rows(m, sheets, lay, admin, types, story, result.get("objects_switched_on", False),
                                 lookup),
            styles, "Model map", MAP_WIDTHS, position=pos if not map_only else None, first=map_only,
            table_width=MAP_TABLE_WIDTH, shapes=lay)
        extra.append(part)
        pos += 1
    if fixes_json:
        fixes = json.load(open(fixes_json))
        shown = fixes[:fixes_limit] if fixes_limit else fixes
        if shown:
            frows, first = build_fixes_rows(shown, sheets, len(fixes))
            last = first + len(frows) + 2
            part, result["fixes_tab"] = write_rows_sheet(
                work, frows, styles, "Suggested fixes", FIX_WIDTHS, position=pos,
                table_width=len(FIX_WIDTHS) - 1, validations=[(f"C{first}:C{last}", "Yes,No")],
                hidden_cols=(9,), wrap_cols=(4, 6, 7))
            extra.append(part)
            result["fixes"] = f"{len(shown)} shown of {len(fixes)}"
    if not map_only and change_log:
        rows = build_log(a, cats, Path(src).name)
        log_part, result["log_tab"] = write_log_sheet(work, rows, styles)
        extra.append(log_part)
    if not map_only:
        result["counts"] = {n: dict(Counter(c.values())) for n, c in cats.items()}
    if notes_json:
        notes = json.load(open(notes_json))
        by_sheet = defaultdict(list)
        for key, text in notes.items():
            m_ = REF_SPLIT.match(key)
            if not m_:
                continue
            sheet = (m_.group(1) or m_.group(2)).replace("''", "'")
            by_sheet[sheet].append((f"{m_.group(3)}{m_.group(4)}", text))
        result["notes"], result["notes_skipped"] = 0, []
        for sheet, lst in by_sheet.items():
            if sheet not in sheets:
                result["notes_skipped"].append(f"{sheet}: no such tab")
                continue
            part = PK.sheet_part(work, sheet)
            if PK.has_notes(work, part):
                result["notes_skipped"].append(f"{sheet}: tab already has notes, left alone")
                continue
            PK.add_notes(work, part, lst, PK.next_vml_idmap(work))
            result["notes"] += len(lst)
    styles.save()
    # write every part now in the package: originals in their first order, then new ones
    now = sorted(str(p.relative_to(work)).replace("\\", "/") for p in work.rglob("*") if p.is_file())
    names = [n for n in order if n in now] + [n for n in now if n not in order]
    with zipfile.ZipFile(out, "w", zipfile.ZIP_DEFLATED) as z:
        for n in names:
            z.write(work / n, n)
    shutil.rmtree(work)
    print(json.dumps(result, indent=1))


if __name__ == "__main__":
    import argparse
    ap = argparse.ArgumentParser(description="Repaint a copy of a workbook to the conventions.")
    ap.add_argument("src")
    ap.add_argument("analysis", nargs="?", help="analysis.json from analyse.py (not needed with --map-only)")
    ap.add_argument("out")
    ap.add_argument("--map", dest="map_json", help="map.json from map_workbook.py: adds a Model map tab")
    ap.add_argument("--map-only", action="store_true",
                    help="add only the Model map tab (first tab); no repaint, Legend or Change log")
    ap.add_argument("--notes", dest="notes_json",
                    help='notes.json: {"Sheet!C7": "plain-English explanation"} added as Excel notes')
    ap.add_argument("--fixes", dest="fixes_json", help="fixes.json from suggest_fixes.py: adds a Suggested fixes tab")
    ap.add_argument("--no-diagram", action="store_true", help="leave the flow map off the Model map")
    ap.add_argument("--types", dest="types_json", help="types.json: tab types, if not set in analysis.json")
    ap.add_argument("--overrides", dest="overrides_json", help="overrides.json: category overrides")
    ap.add_argument("--story", dest="story_json",
                    help="story.json, what Claude writes for the Model map: start_here (up to three lines), "
                         "descriptions (one line per tab), key_inputs and headlines ([{cell, label}]), which "
                         "replace the inferred lists")
    ap.add_argument("--change-log", action="store_true", help="also add the Change log tab (off by default)")
    ap.add_argument("--fixes-limit", type=int, default=FIX_LIMIT,
                    help=f"how many suggested fixes to show (default {FIX_LIMIT}; 0 = all)")
    ns = ap.parse_args()
    if ns.map_only and not ns.map_json:
        sys.exit("--map-only needs --map <map.json>")
    if not ns.map_only and not ns.analysis:
        sys.exit("analysis.json is required unless --map-only is used")
    main(ns.src, ns.analysis, ns.out, ns.map_json, ns.map_only, ns.notes_json, ns.fixes_json,
         not ns.no_diagram, ns.types_json, ns.overrides_json, ns.story_json, ns.change_log, ns.fixes_limit)
