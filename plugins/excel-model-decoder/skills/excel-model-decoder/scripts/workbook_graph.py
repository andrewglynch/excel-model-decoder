#!/usr/bin/env python3
"""
Shared engine for map_workbook.py and trace.py: reads a workbook once and
builds the reference graph (which cells and tabs feed which).

Read-only. Nothing here changes the workbook.
"""
import re
import zipfile
from collections import Counter, defaultdict

import openpyxl
from openpyxl.formula.tokenizer import Tokenizer
from openpyxl.utils import column_index_from_string, get_column_letter
from openpyxl.worksheet.formula import ArrayFormula, DataTableFormula

REF_RE = re.compile(
    r"^(?:(?P<sheet>'(?:[^']|'')+'|[^'!:]+)!)?"
    r"(?P<ref>\$?[A-Z]{1,3}\$?\d+(?::\$?[A-Z]{1,3}\$?\d+)?"
    r"|\$?[A-Z]{1,3}:\$?[A-Z]{1,3}|\$?\d+:\$?\d+)$")
NAME_RE = re.compile(r"^(?:(?P<sheet>'(?:[^']|'')+'|[^'!:]+)!)?(?P<name>[A-Za-z_\\][\w.\\]*)$")

VOLATILE = {"INDIRECT", "OFFSET", "NOW", "TODAY", "RAND", "RANDBETWEEN", "RANDARRAY", "CELL", "INFO"}
BLIND = {"INDIRECT", "OFFSET"}          # references built from text or offsets: can't be traced statically
LOOKUPS = {"VLOOKUP", "HLOOKUP", "XLOOKUP", "LOOKUP", "INDEX", "MATCH", "XMATCH", "SUMIFS",
           "SUMIF", "COUNTIFS", "COUNTIF", "AVERAGEIFS", "GETPIVOTDATA", "FILTER"}
SMALL_RANGE = 60                         # ranges up to this many cells are expanded cell by cell
TABLE_RANGE = 5000                       # ...and table-shaped ranges (lookup tables, SUM blocks) up to this
ERRORS = ("#REF!", "#DIV/0!", "#N/A", "#VALUE!", "#NAME?", "#NUM!", "#NULL!", "#SPILL!", "#CALC!")


def formula_text(v):
    if isinstance(v, ArrayFormula):
        return v.text
    if isinstance(v, DataTableFormula):
        return None
    if isinstance(v, str) and v.startswith("=") and len(v) > 1:
        return v
    return None


def unquote(sheet):
    if sheet is None:
        return None
    return sheet[1:-1].replace("''", "'") if sheet.startswith("'") else sheet


def box(ref):
    """(min_row, min_col, max_row, max_col) for A1, A1:B5, A:A or 1:1."""
    parts = ref.replace("$", "").split(":")
    rows, cols = [], []
    for p in parts:
        m = re.fullmatch(r"([A-Z]{1,3})?(\d+)?", p)
        cl, rn = m.groups()
        cols.append(column_index_from_string(cl) if cl else None)
        rows.append(int(rn) if rn else None)
    r = [x for x in rows if x is not None]
    c = [x for x in cols if x is not None]
    return (min(r) if r else 1, min(c) if c else 1,
            max(r) if r else 1048576, max(c) if c else 16384)


def a1(r, c):
    return f"{get_column_letter(c)}{r}"


def box_a1(b):
    r1, c1, r2, c2 = b
    if (r1, c1) == (r2, c2):
        return a1(r1, c1)
    if r1 == 1 and r2 == 1048576:
        return f"{get_column_letter(c1)}:{get_column_letter(c2)}"
    return f"{a1(r1, c1)}:{a1(r2, c2)}"


def qs(sheet):
    """Sheet name quoted for display if it needs it."""
    return f"'{sheet}'" if re.search(r"[^A-Za-z0-9_]", sheet) else sheet


def is_number(v):
    return isinstance(v, (int, float)) and not isinstance(v, bool)


class Ref:
    __slots__ = ("sheet", "box", "external", "name")

    def __init__(self, sheet, bx, external=None, name=None):
        self.sheet, self.box, self.external, self.name = sheet, bx, external, name

    @property
    def single(self):
        return self.box[0] == self.box[2] and self.box[1] == self.box[3]

    @property
    def size(self):
        return (self.box[2] - self.box[0] + 1) * (self.box[3] - self.box[1] + 1)

    def contains(self, sheet, r, c):
        return sheet == self.sheet and self.box[0] <= r <= self.box[2] and self.box[1] <= c <= self.box[3]

    def __str__(self):
        if self.external:
            return f"[{self.external}]{self.sheet or ''}!{box_a1(self.box) if self.box else ''}"
        return f"{qs(self.sheet)}!{box_a1(self.box)}"


class Workbook:
    """Everything the map and trace scripts need, read once."""

    def __init__(self, path):
        self.path = path
        self.wb = openpyxl.load_workbook(path)                    # formulas
        try:
            self.vals = openpyxl.load_workbook(path, data_only=True)  # cached results
        except Exception:
            self.vals = None
        self.sheets = self.wb.sheetnames
        self.cells = {}        # sheet -> {(r, c): cell}
        self.formulas = {}     # (sheet, r, c) -> formula text
        self.refs = {}         # (sheet, r, c) -> [Ref]
        self.funcs = {}        # (sheet, r, c) -> set of function names
        self.names = {}        # defined name -> [Ref] (lower-case key)
        self.name_text = {}    # defined name -> raw destination text
        self.name_used = Counter()
        self.ext_files = {}    # "1" -> file name for [1] style external refs
        self._read_package()
        self._read_names()
        self._read_cells()
        # cells pointed at directly by at least one formula (typed values in this set are
        # inputs, never column headers)
        self.single_refd = {(x.sheet, x.box[0], x.box[1]) for refs in self.refs.values()
                            for x in refs if x.box and not x.external and x.single}

    # ---- package-level facts -------------------------------------------------
    def _read_package(self):
        with zipfile.ZipFile(self.path) as z:
            names = z.namelist()
            self.has_vba = any(n.lower().endswith("vbaproject.bin") for n in names)
            self.pivot_count = sum(1 for n in names if re.match(r"xl/pivotTables/pivotTable\d+\.xml$", n))
            self.chart_count = sum(1 for n in names if re.match(r"xl/charts/chart\d+\.xml$", n))
            self.table_count = sum(1 for n in names if re.match(r"xl/tables/table\d+\.xml$", n))
            wbxml = z.read("xl/workbook.xml").decode("utf8", "ignore")
            self.iterative_calc = bool(re.search(r"<calcPr[^>]*iterate=\"(1|true)\"", wbxml))
            m = re.search(r"<calcPr[^>]*calcMode=\"(\w+)\"", wbxml)
            self.calc_mode = m.group(1) if m else "auto"
            m = re.search(r"<workbookPr[^>]*showObjects=\"(\w+)\"", wbxml)
            self.show_objects = m.group(1) if m else "all"
            # external link files: xl/externalLinks/_rels/externalLinkN.xml.rels
            for n in names:
                m = re.match(r"xl/externalLinks/_rels/externalLink(\d+)\.xml\.rels$", n)
                if m:
                    t = re.search(r'Target="([^"]+)"', z.read(n).decode("utf8", "ignore"))
                    if t:
                        from urllib.parse import unquote as _uq
                        self.ext_files[m.group(1)] = _uq(t.group(1).replace("file:///", ""))

    def _parse_dest(self, text, default_sheet=None):
        out = []
        for part in re.split(r",(?=(?:[^']*'[^']*')*[^']*$)", text or ""):
            part = part.strip().lstrip("=")
            m = REF_RE.match(part)
            if m:
                sh = unquote(m.group("sheet")) or default_sheet
                if sh and sh.startswith("["):
                    continue
                if sh in self.sheets:
                    out.append(Ref(sh, box(m.group("ref"))))
        return out

    def _read_names(self):
        try:
            items = list(self.wb.defined_names.items())
        except AttributeError:  # older openpyxl
            items = [(d.name, d) for d in self.wb.defined_names.definedName]
        for n, d in items:
            if n.startswith("_xlnm.") or n.startswith("_xl"):
                continue
            self.name_text[n] = d.attr_text
            self.names[n.lower()] = self._parse_dest(d.attr_text)
        for ws in self.wb.worksheets:
            for n, d in getattr(ws, "defined_names", {}).items():
                if n.startswith("_xlnm."):
                    continue
                key = f"{ws.title}!{n}"
                self.name_text[key] = d.attr_text
                self.names[n.lower()] = self.names.get(n.lower()) or self._parse_dest(d.attr_text, ws.title)

    # ---- cells and formulas ----------------------------------------------------
    def _read_cells(self):
        for ws in self.wb.worksheets:
            name = ws.title
            cells = {}
            for row in ws.iter_rows():
                for c in row:
                    v = c.value
                    if v is None or (isinstance(v, str) and not v.strip()):
                        continue
                    cells[(c.row, c.column)] = c
                    f = formula_text(v)
                    if f:
                        key = (name, c.row, c.column)
                        self.formulas[key] = f
                        self.refs[key], self.funcs[key] = self._parse(f, name)
            self.cells[name] = cells

    def _parse(self, f, home):
        refs, funcs = [], set()
        try:
            toks = Tokenizer(f).items
        except Exception:
            return refs, funcs
        for t in toks:
            if t.type == "FUNC" and t.subtype == "OPEN":
                funcs.add(t.value.rstrip("(").upper().replace("_XLFN.", "").replace("_XLWS.", ""))
            if t.type != "OPERAND" or t.subtype != "RANGE":
                continue
            v = t.value
            m = REF_RE.match(v)
            if m:
                sh = unquote(m.group("sheet"))
                if sh and sh.startswith("["):
                    em = re.match(r"\[(\d+)\](.*)", sh)
                    ext = self.ext_files.get(em.group(1), sh) if em else sh
                    refs.append(Ref(em.group(2) if em else None, None, external=ext))
                    continue
                refs.append(Ref(sh or home, box(m.group("ref"))))
                continue
            nm = NAME_RE.match(v)
            if nm:
                key = nm.group("name").lower()
                if key in self.names:
                    self.name_used[key] += 1
                    for r in self.names[key]:
                        refs.append(Ref(r.sheet, r.box, name=nm.group("name")))
        return refs, funcs

    # ---- values and labels -----------------------------------------------------
    def value(self, sheet, r, c):
        if self.vals is None:
            return None
        return self.vals[sheet].cell(r, c).value

    def raw(self, sheet, r, c):
        cell = self.cells.get(sheet, {}).get((r, c))
        return None if cell is None else cell.value

    def row_label(self, sheet, r, c, same_table=False):
        """Nearest text to the left on the same row (the row label). With same_table, stop at
        a gap of two or more empty columns: text beyond it belongs to another table."""
        cells = self.cells.get(sheet, {})
        gap = 0
        for cc in range(c - 1, 0, -1):
            cell = cells.get((r, cc))
            if cell is None or cell.value is None:
                gap += 1
                if same_table and gap >= 2:
                    return ""
                continue
            gap = 0
            if isinstance(cell.value, str) and not formula_text(cell.value):
                return cell.value.strip()
        return ""

    def _header_ish(self, sheet, cell):
        v = cell.value
        if not formula_text(v) and (sheet, cell.row, cell.column) in self.single_refd:
            return False
        if isinstance(v, str) and not formula_text(v):
            return True
        if cell.is_date or (isinstance(v, int) and not isinstance(v, bool) and 1990 <= v <= 2100):
            return True
        return bool(formula_text(v)) and self.date_formula(sheet, cell.row, cell.column)

    DATE_FUNCS = {"EOMONTH", "EDATE", "DATE", "WORKDAY", "WORKDAY.INTL", "DATEVALUE"}

    def date_formula(self, sheet, r, c):
        """A formula producing a date: cached value is a date, it uses a date function,
        or it links straight to a typed date (e.g. =Inputs!$C$11)."""
        key = (sheet, r, c)
        if key not in self.formulas:
            return False
        if hasattr(self.value(sheet, r, c), "strftime") or self.funcs.get(key, set()) & self.DATE_FUNCS:
            return True
        refs = self.refs.get(key, [])
        if len(refs) == 1 and refs[0].box and refs[0].single:
            t = self.cells.get(refs[0].sheet, {}).get((refs[0].box[0], refs[0].box[1]))
            return bool(t is not None and t.is_date)
        return False

    def date_value(self, sheet, r, c):
        v = self.value(sheet, r, c)
        if is_number(v) and self.date_formula(sheet, r, c):
            from openpyxl.utils.datetime import from_excel
            try:
                return from_excel(v)
            except Exception:
                return v
        return v

    def _header_row(self, sheet, r):
        """A row of 2+ cells that are all text, years or dates and not used as inputs."""
        cells = self.cells.get(sheet, {})
        row = [cells[k] for k in cells if k[0] == r]
        return len(row) >= 2 and all(self._header_ish(sheet, x) for x in row)

    def col_label(self, sheet, r, c):
        """The column header above this cell: the nearest cell above that sits in a header row."""
        cells = self.cells.get(sheet, {})
        empty = 0
        for rr in range(r - 1, max(0, r - 120), -1):
            cell = cells.get((rr, c))
            if cell is None or cell.value is None:
                empty += 1
                if empty >= 3:          # three blank rows: anything above is another block
                    return ""
                continue
            empty = 0
            if not self._header_row(sheet, rr):
                continue
            v = self.date_value(sheet, rr, c) if formula_text(cell.value) else cell.value
            if hasattr(v, "strftime"):
                return v.strftime("%b %Y")
            return str(v).strip()
        return ""

    def label(self, sheet, r, c):
        """Row label / column header. A header cell is labelled by the header above it only
        (never "FY28-29 / FY26-27"); a row label from another table (across a gap of empty
        columns) gives way to the column header."""
        cl = self.col_label(sheet, r, c)
        if self._header_row(sheet, r):
            return cl
        rl = self.row_label(sheet, r, c, same_table=True)
        if not rl and not cl:
            rl = self.row_label(sheet, r, c)
        return " / ".join(x for x in (rl, cl) if x)

    # ---- graph -------------------------------------------------------------------
    def tab_edges(self):
        """Counter[(from_tab, to_tab)] = number of formulas on to_tab reading from_tab."""
        e = Counter()
        for (sh, r, c), refs in self.refs.items():
            for src in {x.sheet for x in refs if not x.external and x.sheet}:
                if src != sh:
                    e[(src, sh)] += 1
        return e

    def dependents_count(self):
        """Counter[(sheet, r, c)] of formulas reading each cell. Ranges up to SMALL_RANGE cells
        are expanded cell by cell, and so are table-shaped ranges up to TABLE_RANGE cells
        (a lookup table, a block a SUM reads), so a rate in a VLOOKUP table counts as used.
        Whole columns and very large ranges are not expanded."""
        cnt, from_tabs = Counter(), defaultdict(set)
        boxes, box_tabs = Counter(), defaultdict(set)
        for key, refs in self.refs.items():
            for x in refs:
                if x.external or not x.box:
                    continue
                boxes[(x.sheet, x.box)] += 1
                if key[0] != x.sheet:
                    box_tabs[(x.sheet, x.box)].add(key[0])
        for (sheet, box), k in boxes.items():
            rows, cols = box[2] - box[0] + 1, box[3] - box[1] + 1
            size = rows * cols
            if size > SMALL_RANGE and not (size <= TABLE_RANGE and rows <= 500 and cols <= 40):
                continue
            tabs = box_tabs.get((sheet, box), ())
            for rr in range(box[0], box[2] + 1):
                for cc in range(box[1], box[3] + 1):
                    cnt[(sheet, rr, cc)] += k
                    if tabs:
                        from_tabs[(sheet, rr, cc)] |= tabs
        return cnt, from_tabs

    def dependents_of(self, sheet, r, c):
        return [k for k, refs in self.refs.items() if any(x.contains(sheet, r, c) for x in refs if x.box)]
