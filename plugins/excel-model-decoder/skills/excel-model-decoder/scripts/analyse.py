#!/usr/bin/env python3
"""
Classify every cell in a workbook against the modelling conventions.

Usage:
    python analyse.py <workbook.xlsx> <analysis.json>

Writes a JSON file that apply.py consumes. Claude reviews it between the two
steps (tab types, output candidates) and can edit the "tab_types" and
"overrides" sections before applying.

Cell categories (highest priority first):
    inconsistent  formula (or typed value) that breaks the pattern of its neighbours
    buried        formula containing a hard-coded number that is not a structural argument
    header        row/column label or typed year/date header
    hardcoded     typed number / date / boolean / text data value
    formula       any other formula (incl. formula-driven date headers)
    link          direct link to one cell (=A1, =+A1, =-A1, =Sheet!A1) or a lookup
    output        result of a tab that other tabs pick up (judgement; applied later)
    final         final display output (formula/link cells on Output tabs nothing else uses)
    note          free text: no fill, black font
    blank         empty cell: fill and border wiped
"""
import json
import re
import sys
from collections import defaultdict, Counter
from difflib import SequenceMatcher

import openpyxl
from openpyxl.formula.tokenizer import Tokenizer
from openpyxl.utils import column_index_from_string, get_column_letter, range_boundaries
from openpyxl.worksheet.formula import ArrayFormula, DataTableFormula

LOOKUP_FUNCS = {"VLOOKUP", "HLOOKUP", "XLOOKUP", "LOOKUP", "INDEX", "INDIRECT",
                "OFFSET", "GETPIVOTDATA"}

# Zero-based argument positions whose numbers are structural, not assumptions
STRUCTURAL = {
    "ROUND": {1}, "ROUNDUP": {1}, "ROUNDDOWN": {1}, "TRUNC": {1},
    "EOMONTH": {1}, "EDATE": {1},
    "VLOOKUP": {2, 3}, "HLOOKUP": {2, 3}, "MATCH": {2}, "XMATCH": {2, 3},
    "XLOOKUP": {3, 4, 5}, "INDEX": {1, 2, 3}, "OFFSET": {1, 2, 3, 4},
    "LEFT": {1}, "RIGHT": {1}, "MID": {1, 2}, "FIND": {2}, "SEARCH": {2},
    "SUBSTITUTE": {3}, "REPLACE": {1, 2}, "DATE": {0, 1, 2}, "TIME": {0, 1, 2},
    "YEARFRAC": {2}, "WEEKDAY": {1}, "WEEKNUM": {1}, "SUBTOTAL": {0},
    "AGGREGATE": {0, 1}, "LARGE": {1}, "SMALL": {1}, "RANK": {2}, "RANK.EQ": {2},
    "CHOOSE": {0}, "INDIRECT": {1}, "ADDRESS": {0, 1, 2, 3}, "LOG": {1},
    "PERCENTILE": {1}, "QUARTILE": {1}, "SEQUENCE": {0, 1, 2, 3},
    "TEXTJOIN": {1}, "DAYS360": {2}, "NETWORKDAYS.INTL": {2}, "WORKDAY.INTL": {2},
}
ALWAYS_OK_NUMBERS = {0.0, 1.0}

REF_RE = re.compile(
    r"^(?:(?P<sheet>'(?:[^']|'')+'|[^'!:]+)!)?"
    r"(?P<ref>\$?[A-Z]{1,3}\$?\d+(?::\$?[A-Z]{1,3}\$?\d+)?"
    r"|\$?[A-Z]{1,3}:\$?[A-Z]{1,3}|\$?\d+:\$?\d+)$")
PART_RE = re.compile(r"(\$?)([A-Z]{1,3})?(\$?)(\d+)?")


def fname(tok_value):
    return tok_value.rstrip("(").upper().replace("_XLFN.", "").replace("_XLWS.", "")


def formula_text(v):
    if isinstance(v, ArrayFormula):
        return v.text
    if isinstance(v, DataTableFormula):
        return None
    if isinstance(v, str) and v.startswith("=") and len(v) > 1:
        return v
    return None


def tokens(f):
    try:
        return Tokenizer(f).items
    except Exception:
        return None


def split_sheet(sheet):
    if sheet is None:
        return None, False
    s = sheet[1:-1].replace("''", "'") if sheet.startswith("'") else sheet
    external = s.startswith("[")
    return s, external


def to_r1c1(ref, row, col):
    out = []
    for part in ref.split(":"):
        m = PART_RE.fullmatch(part)
        if not m:
            return ref
        cabs, cl, rabs, rn = m.groups()
        s = ""
        if rn:
            s += f"R{rn}" if rabs else f"R[{int(rn) - row}]"
        if cl:
            ci = column_index_from_string(cl)
            s += f"C{ci}" if cabs else f"C[{ci - col}]"
        out.append(s)
    return ":".join(out)


def ref_box(ref):
    """Return (min_row, min_col, max_row, max_col) for a ref string."""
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


def strip_wrappers(s):
    s = s.strip()
    changed = True
    while changed:
        changed = False
        for pre in ("+", "-"):
            if s.startswith(pre):
                s, changed = s[1:].strip(), True
        for suf in ("*-1", "*1", "/1", "*(-1)"):
            if s.endswith(suf):
                s, changed = s[: -len(suf)].strip(), True
        if s.startswith("(") and matching_close(s, 0) == len(s) - 1:
            s, changed = s[1:-1].strip(), True
        m = re.match(r"^(?:_xlfn\.)?(IFERROR|IFNA)\(", s, re.I)
        if m and matching_close(s, m.end() - 1) == len(s) - 1:
            inner = s[m.end():-1]
            depth, cut = 0, None
            for i, ch in enumerate(inner):
                if ch in "([{":
                    depth += 1
                elif ch in ")]}":
                    depth -= 1
                elif ch == "," and depth == 0:
                    cut = i
            if cut is not None:
                s, changed = inner[:cut].strip(), True
    return s


def matching_close(s, i):
    depth, q = 0, False
    for j in range(i, len(s)):
        ch = s[j]
        if ch == '"':
            q = not q
        if q:
            continue
        if ch == "(":
            depth += 1
        elif ch == ")":
            depth -= 1
            if depth == 0:
                return j
    return -1


def is_link_or_lookup(f, toks):
    core = [t for t in toks if not (t.type == "WHITE-SPACE")]
    # =A1, =+A1, =-A1, =Sheet!A1
    body = [t for t in core if not (t.type == "OPERATOR-PREFIX")]
    if len(body) == 1 and body[0].type == "OPERAND" and body[0].subtype == "RANGE":
        m = REF_RE.match(body[0].value)
        if m and ":" not in m.group("ref"):
            return True
    s = strip_wrappers(f[1:])
    m = re.match(r"^(?:_xlfn\.)?([A-Z][A-Z0-9.]*)\(", s, re.I)
    if m and m.group(1).upper() in LOOKUP_FUNCS and matching_close(s, m.end() - 1) == len(s) - 1:
        return True
    return False


def buried_numbers(toks):
    return [t.value for t in buried_tokens(toks)]


def buried_tokens(toks):
    """The NUMBER tokens in a formula that are assumptions typed inline (not structural
    arguments such as ROUND's digits or a lookup's column index)."""
    found, stack = [], []
    for t in toks:
        if t.type == "FUNC" and t.subtype == "OPEN":
            stack.append([fname(t.value), 0])
        elif t.type == "PAREN" and t.subtype == "OPEN":
            stack.append([None, 0])
        elif t.type in ("FUNC", "PAREN") and t.subtype == "CLOSE":
            if stack:
                stack.pop()
        elif t.type == "SEP" and t.subtype == "ARG":
            if stack:
                stack[-1][1] += 1
        elif t.type == "OPERAND" and t.subtype == "NUMBER":
            try:
                v = float(t.value)
            except ValueError:
                continue
            if v in ALWAYS_OK_NUMBERS:
                continue
            ctx = next((s for s in reversed(stack) if s[0] is not None), None)
            top = stack[-1] if stack else None
            if top and top[0] and top[1] in STRUCTURAL.get(top[0], ()):
                continue
            found.append(t)
    return found


def normalise(toks, row, col):
    out = []
    for t in toks:
        if t.type == "OPERAND" and t.subtype == "RANGE":
            m = REF_RE.match(t.value)
            if m:
                sh = m.group("sheet")
                out.append((sh + "!" if sh else "") + to_r1c1(m.group("ref"), row, col))
                continue
        out.append(t.value)
    return "".join(out)


def signature(toks):
    """Formula shape: references collapsed to REF (sheet kept), numbers and functions kept."""
    out = []
    for t in toks:
        if t.type == "OPERAND" and t.subtype == "RANGE":
            m = REF_RE.match(t.value)
            if m:
                out.append((m.group("sheet") + "!" if m.group("sheet") else "") + "REF")
                continue
        if t.type == "WHITE-SPACE":
            continue
        out.append(t.value)
    return " ".join(out)


def signature_kinds(toks):
    """Token kinds for the shape check: ('REF', sheet), ('NUM', value) or ('TOK', value)."""
    out = []
    for t in toks:
        if t.type == "WHITE-SPACE":
            continue
        if t.type == "OPERAND" and t.subtype == "RANGE":
            m = REF_RE.match(t.value)
            if m:
                out.append(("REF", m.group("sheet") or ""))
                continue
        if t.type == "OPERAND" and t.subtype == "NUMBER":
            out.append(("NUM", t.value))
            continue
        out.append(("TOK", t.value))
    return out


def reference_swapped_for_number(kx, ky):
    """True when x is neighbour y's formula with one or more references typed over as numbers.

    The classic rogue: =E5+3 in a row of =D5+Inputs!$C$5. The string-similarity
    test misses these because short formulas look very different as text.
    """
    if not kx or not ky:
        return False
    ops = [op for op in SequenceMatcher(None, kx, ky, autojunk=False).get_opcodes() if op[0] != "equal"]
    if not ops:
        return False
    for tag, i1, i2, j1, j2 in ops:
        if tag != "replace":
            return False
        xs, ys = kx[i1:i2], ky[j1:j2]
        if not all(k == "NUM" for k, _ in xs):
            return False
        # neighbour side: references, optionally with the operators/brackets around them
        if not any(k == "REF" for k, _ in ys):
            return False
        if not all(k == "REF" or (k == "TOK" and v in "()+-*/^&,") for k, v in ys):
            return False
    return True


def is_year_or_date(cell):
    v = cell.value
    if cell.is_date:
        return True
    return isinstance(v, int) and not isinstance(v, bool) and 1990 <= v <= 2100


def analyse(path):
    wb = openpyxl.load_workbook(path)  # formulas
    result = {"source": path, "sheets": {}, "sheet_order": wb.sheetnames}
    refs_single = defaultdict(Counter)      # (sheet) -> Counter(coord) from OTHER sheets
    ref_boxes = defaultdict(list)           # sheet -> boxes referenced anywhere
    direct_refs = defaultdict(set)          # sheet -> single cells any formula points at
    per_sheet = {}

    for ws in wb.worksheets:
        name = ws.title
        cells = {}
        for row in ws.iter_rows():
            for c in row:
                if c.value is None or (isinstance(c.value, str) and c.value.strip() == ""):
                    continue
                cells[(c.row, c.column)] = c
        info = {}
        # formula pass
        norms = {}
        sigs = {}
        kinds = {}
        for (r, col), c in cells.items():
            f = formula_text(c.value)
            if not f:
                continue
            toks = tokens(f)
            if toks is None:
                info[(r, col)] = {"cat": "formula", "f": f}
                continue
            norms[(r, col)] = normalise(toks, r, col)
            sigs[(r, col)] = signature(toks)
            kinds[(r, col)] = signature_kinds(toks)
            nums = buried_numbers(toks)
            cat = "link" if is_link_or_lookup(f, toks) else "formula"
            d = {"cat": cat, "f": f, "shape": norms[(r, col)]}
            if nums:
                d["cat"], d["nums"] = "buried", nums
            info[(r, col)] = d
            for t in toks:
                if t.type == "OPERAND" and t.subtype == "RANGE":
                    m = REF_RE.match(t.value)
                    if not m:
                        continue
                    sh, ext = split_sheet(m.group("sheet"))
                    if ext:
                        info[(r, col)]["external"] = True
                        continue
                    target = sh or name
                    ref_boxes[target].append(ref_box(m.group("ref")))
                    if ":" not in m.group("ref"):
                        direct_refs[target].add(m.group("ref").replace("$", ""))
                    if sh and sh != name and ":" not in m.group("ref"):
                        refs_single[target][m.group("ref").replace("$", "")] += 1
        per_sheet[name] = (ws, cells, info, norms, sigs, kinds)

    for name, (ws, cells, info, norms, sigs, kinds) in per_sheet.items():
        by_row = defaultdict(list)
        by_col = defaultdict(list)
        for (r, c) in cells:
            by_row[r].append(c)
            by_col[c].append(r)
        for r in by_row:
            by_row[r].sort()
        row_norm_counts = defaultdict(Counter)
        col_norm_counts = defaultdict(Counter)
        for (r, c), n in norms.items():
            row_norm_counts[r][n] += 1
            col_norm_counts[c][n] += 1

        def rogue(x, y):
            """x differs from neighbour y in shape (not just which cells it points at)."""
            sx, sy = sigs.get(x), sigs.get(y)
            if not sx or not sy or sx == sy:
                return False
            if reference_swapped_for_number(kinds.get(x), kinds.get(y)):
                return True
            return SequenceMatcher(None, sx, sy).ratio() >= 0.6

        # inconsistency pass. Record which neighbour the cell was measured against and in
        # which direction, so a suggested fix copies the right pattern.
        def same(a, b):
            return norms.get(a) is not None and norms.get(a) == norms.get(b)

        for (r, c), cell in cells.items():
            n = norms.get((r, c))
            reason, ref, axis = None, None, None
            for (a, b, counts, ax) in (((r, c - 1), (r, c + 1), row_norm_counts[r], "row"),
                                       ((r - 1, c), (r + 1, c), col_norm_counts[c], "column")):
                # a cell that agrees with its neighbours the other way is part of that pattern
                other = ((r - 1, c), (r + 1, c)) if ax == "row" else ((r, c - 1), (r, c + 1))
                if n and any(norms.get(o) == n for o in other):
                    continue
                na, nb = norms.get(a), norms.get(b)
                if na and nb and na == nb:
                    if n is None and isinstance(cell.value, (int, float)) and not isinstance(cell.value, bool):
                        reason = f"typed value in a block of formulas like {cells[a].value}"
                    elif n and n != na and counts[n] == 1 and rogue((r, c), a):
                        reason = f"neighbours read {cells[a].value}"
                    if reason:
                        ref, axis = a, ax
                        break
            if reason is None and n:
                # end of a row: previous two match each other, nothing to the right. A total
                # of the row (SUM/SUBTOTAL) or a cell that agrees with the cells above or
                # below is not a rogue.
                p1, p2 = norms.get((r, c - 1)), norms.get((r, c - 2))
                total = re.match(r"^=\s*\+?(SUM|SUBTOTAL)\(", str(cell.value), re.I)
                col_ok = norms.get((r - 1, c)) == n or norms.get((r + 1, c)) == n
                if p1 and p1 == p2 and n != p1 and (r, c + 1) not in norms and not total and not col_ok \
                        and row_norm_counts[r][n] == 1 and rogue((r, c), (r, c - 1)):
                    reason = f"end of row; neighbours read {cells[(r, c - 1)].value}"
                    ref, axis = (r, c - 1), "end of row"
            if reason:
                d = info.setdefault((r, c), {"f": str(cell.value), "shape": f"value@{c}"})
                d["cat"], d["why"] = "inconsistent", reason
                d["ref_cell"], d["axis"] = f"{get_column_letter(ref[1])}{ref[0]}", axis

        # typed text that formulas point at directly, or that sits behind a dropdown,
        # is a driver (e.g. a scenario switch), not a label
        dropdown = set()
        for dv in ws.data_validations.dataValidation:
            for rng in str(dv.sqref).split():
                c1, r1, c2, r2 = range_boundaries(rng)
                dropdown |= {(rr, cc) for rr in range(r1, r2 + 1) for cc in range(c1, c2 + 1)}

        # constants pass
        for (r, c), cell in cells.items():
            if (r, c) in info:
                continue
            v = cell.value
            if isinstance(v, str) and ((r, c) in dropdown or
                                       f"{get_column_letter(c)}{r}" in direct_refs.get(name, ())):
                info[(r, c)] = {"cat": "hardcoded", "via": "driver"}
                continue
            row_cells = [cells[(r, x)] for x in by_row[r]]
            row_num = [x for x in row_cells if formula_text(x.value) or
                       (isinstance(x.value, (int, float)) and not isinstance(x.value, bool)) or x.is_date]
            if not isinstance(v, str):
                if is_year_or_date(cell):
                    others = [x for x in row_cells if x is not cell]
                    if all(isinstance(x.value, str) or is_year_or_date(x) for x in others) \
                            and sum(1 for x in row_cells if is_year_or_date(x)) >= 2:
                        info[(r, c)] = {"cat": "header"}
                        continue
                info[(r, c)] = {"cat": "hardcoded"}
                continue
            text = v.strip()
            if len(text) > 50:
                info[(r, c)] = {"cat": "note"}
                continue
            # work within the contiguous run of cells this one sits in, so
            # side-by-side blocks on the same row are treated separately
            cols_in_row = by_row[r]
            lo = hi = c
            while lo - 1 in cols_in_row:
                lo -= 1
            while hi + 1 in cols_in_row:
                hi += 1
            num_cols = [x.column for x in row_num if lo <= x.column <= hi]
            if num_cols and c > max(num_cols):
                # a column header at the end of a header row (e.g. "Total") has
                # numbers or formulas beneath it; otherwise it is a note
                below = [cells.get((r + k, c)) for k in (1, 2, 3)]
                numeric_below = any(b is not None and (formula_text(b.value) or b.is_date or
                                    (isinstance(b.value, (int, float)) and not isinstance(b.value, bool)))
                                    for b in below)
                info[(r, c)] = {"cat": "header" if numeric_below and len(text) <= 40 else "note"}
                continue
            if num_cols and c < min(num_cols):
                info[(r, c)] = {"cat": "header", "via": "rowlabel"}
                continue
            if num_cols:
                info[(r, c)] = {"cat": "hardcoded"}
                continue
            # text-only row
            if len(row_cells) == 1:
                below = any((r + k, c2) in cells for k in (1, 2) for c2 in range(c, c + 6))
                info[(r, c)] = {"cat": "header" if len(text) <= 40 and below else "note"}
                continue

            def header_like(rr):
                rc = [cells[(rr, x)] for x in by_row.get(rr, [])]
                return len(rc) >= 2 and all(isinstance(x.value, str) or is_year_or_date(x) for x in rc) \
                    and any(len(by_row.get(rr + k, [])) >= 2 for k in (1, 2, 3))
            def data_below(rr):
                mycols = by_row.get(rr, [])
                hits = 0
                for x in mycols:
                    for k in (1, 2, 3):
                        b = cells.get((rr + k, x))
                        if b is not None and (formula_text(b.value) or b.is_date or
                                              (isinstance(b.value, (int, float)) and not isinstance(b.value, bool))):
                            hits += 1
                            break
                return mycols and hits / len(mycols) >= 0.5

            if header_like(r) and (not header_like(r - 1) or data_below(r)):
                info[(r, c)] = {"cat": "header"}
            elif c == by_row[r][0]:
                info[(r, c)] = {"cat": "header"}
            else:
                info[(r, c)] = {"cat": "hardcoded"}

        # smoothing: a "row label" sitting in a column of text data (e.g. a
        # table row with a gap before it) is really data, not a label
        for (r, c), d in list(info.items()):
            if d.get("via") != "rowlabel":
                continue
            lo = hi = r
            while (lo - 1, c) in cells and isinstance(cells[(lo - 1, c)].value, str):
                lo -= 1
            while (hi + 1, c) in cells and isinstance(cells[(hi + 1, c)].value, str):
                hi += 1
            run = [info.get((x, c), {}).get("cat") for x in range(lo, hi + 1) if x != r]
            if run and sum(1 for k in run if k == "hardcoded") / len(run) > 0.6:
                d["cat"] = "hardcoded"

        # output candidates: picked up from another tab by a single-cell ref
        picked = refs_single.get(name, Counter())
        for coord in picked:
            m = re.match(r"([A-Z]+)(\d+)", coord)
            key = (int(m.group(2)), column_index_from_string(m.group(1)))
            d = info.get(key)
            if not d or d["cat"] not in ("formula", "link"):
                continue
            f = d.get("f", "")
            label = ""
            if by_row.get(key[0]):
                first = cells[(key[0], by_row[key[0]][0])].value
                label = first if isinstance(first, str) else ""
            totalish = bool(re.match(r"^=\+?(SUM|SUBTOTAL)\(", f, re.I)) or "total" in label.lower()
            d["picked_up"] = picked[coord]
            d["output_candidate"] = "strong" if totalish and d["cat"] == "formula" else "weak"

        result["sheets"][name] = {
            "state": ws.sheet_state,
            "max_row": ws.max_row, "max_col": ws.max_column,
            "merged": [str(m) for m in ws.merged_cells.ranges],
            "conditional_formats": len(ws.conditional_formatting),
            "cells": {f"{get_column_letter(c)}{r}": d for (r, c), d in info.items()},
            "counts": dict(Counter(d["cat"] for d in info.values())),
        }

    result["ref_boxes"] = {k: v for k, v in ref_boxes.items()}
    result["tab_types"] = {n: None for n in wb.sheetnames}  # Claude fills in
    result["overrides"] = {}                                 # {"Sheet!A1": "category"}
    return result


if __name__ == "__main__":
    src, out = sys.argv[1], sys.argv[2]
    res = analyse(src)
    with open(out, "w") as fh:
        json.dump(res, fh)
    for n, s in res["sheets"].items():
        cands = sum(1 for d in s["cells"].values() if d.get("output_candidate") == "strong")
        print(f"{n!r:40} {s['state']:7} {s['counts']}  strong-output-candidates={cands}")
