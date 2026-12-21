#!/usr/bin/env python3
"""
The Legend tab: one place that tells the reader what every colour means.

Two ways in:
  * apply.py imports LEGEND_ROWS and writes the tab into a repainted copy
    (raw XML, so nothing else in the workbook is touched).
  * For new workbooks built with openpyxl, call add_legend(wb) once the
    workbook is otherwise finished:

        import sys; sys.path.insert(0, "<skill>/scripts")
        from legend import add_legend
        add_legend(wb)          # inserts "Legend" as the first tab

The content lives here only, so both routes always show the same key.
"""

TITLE = "Legend"
SUBTITLE = "What the colours in this workbook mean"

# (category used for the swatch, sample text, what it is, what to do with it)
CELL_ROWS = [
    ("header", "Header", "Header or row label", "Titles, column headers and row labels."),
    ("hardcoded", "1,000", "Input (hard-coded value)", "A typed value. Change these to change the model."),
    ("formula", "1,000", "Formula", "Calculated from other cells. Don't type over it."),
    ("link", "1,000", "Direct link or lookup", "Picks up a value from elsewhere without changing it."),
    ("output", "1,000", "Output", "A result of this tab that other tabs use."),
    ("final", "1,000", "Final output", "A figure for display or summary."),
    ("note", "Note", "Note", "Free text and commentary. No fill."),
    ("buried", "1,000", "Warning: number inside a formula",
     "A hard-coded number sits inside the formula. It should be moved to an input cell."),
    ("inconsistent", "1,000", "Warning: inconsistent formula",
     "Differs from the formulas around it. Check it before relying on the result."),
]

# (tab type, white text on swatch?, label, meaning); colours come from palette.py
_TAB_TEXT = [
    ("input", False, "Input tab", "Assumptions and data entered by hand."),
    ("calculation", False, "Calculation tab", "Workings. Mostly formulas."),
    ("output", False, "Output tab", "Results and summaries for the reader."),
    ("divider", True, "Section divider", "Marks the start of a new section of tabs."),
    ("control", True, "Control tab", "Legend, Model map, Suggested fixes, checks and other admin."),
]

FOOTNOTES = [
    "In these conventions, figures shown in thousands or millions are scaled by number format only:",
    "formulas work in the underlying units, and the unit is shown in the column header.",
]

COLUMN_WIDTHS = {"A": 2.5, "B": 18, "C": 34, "D": 70}

# Cell styling comes from palette.py, the single source of the colours.
import os as _os, sys as _sys
_sys.path.insert(0, _os.path.dirname(_os.path.abspath(__file__)))
import palette as _P  # noqa: E402

_FILL = {k: v for k, v in _P.FILL.items() if k != "blank"}
_WHITE = _P.WHITE_TEXT
_DASHED = _P.DASHED


def _tab_rows():
    return [(t, _P.TAB[t], w, lab, m) for t, w, lab, m in _TAB_TEXT]


def legend_layout():
    """Rows for the Legend, starting at row 2, column B.

    Returns a list of (row_number, [(column_letter, text, style), ...]).
    style is a cell category name, ("tab", hex, white) for a tab swatch,
    "subheader" for a section header, or None for plain text.
    """
    out, r = [], 2
    out.append((r, [("B", TITLE, "header"), ("C", "", "header"), ("D", "", "header")])); r += 1
    out.append((r, [("B", SUBTITLE, None)])); r += 2
    out.append((r, [("B", "Cell colour", "header"), ("C", "What it is", "header"),
                    ("D", "What it means for you", "header")])); r += 1
    for cat, sample, label, meaning in CELL_ROWS:
        out.append((r, [("B", sample, cat), ("C", label, None), ("D", meaning, None)])); r += 1
    r += 1
    out.append((r, [("B", "Tab colour", "header"), ("C", "Tab type", "header"),
                    ("D", "What it holds", "header")])); r += 1
    for _, hexcode, white, label, meaning in _tab_rows():
        out.append((r, [("B", "", ("tab", hexcode, white)), ("C", label, None), ("D", meaning, None)])); r += 1
    r += 1
    for note in FOOTNOTES:
        out.append((r, [("B", note, None)])); r += 1
    return out


def add_legend(wb, name=TITLE):
    """Insert a Legend tab at the front of an openpyxl workbook and make it the open tab."""
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side

    base = name
    i = 2
    while name in wb.sheetnames:
        name, i = f"{base} {i}", i + 1
    ws = wb.create_sheet(name, 0)
    ws.sheet_properties.tabColor = _P.TAB["control"]
    ws.sheet_view.showGridLines = False
    ws.page_setup.orientation = "landscape"
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_setup.fitToWidth, ws.page_setup.fitToHeight = 1, 0
    for col, w in COLUMN_WIDTHS.items():
        ws.column_dimensions[col].width = w

    dash = Side(style="dashed", color="595959")
    for row, cells in legend_layout():
        for col, text, style in cells:
            c = ws[f"{col}{row}"]
            c.value = text if text != "" else None
            c.alignment = Alignment(horizontal="left", vertical="center")
            if style is None:
                continue
            if isinstance(style, tuple):
                _, hexcode, white = style
                c.fill = PatternFill("solid", fgColor=hexcode)
                c.font = Font(name=c.font.name, sz=c.font.sz, color="FFFFFF" if white else "000000")
                continue
            if _FILL.get(style):
                c.fill = PatternFill("solid", fgColor=_FILL[style])
            c.font = Font(name=c.font.name, sz=c.font.sz, color="FFFFFF" if style in _WHITE else "000000",
                          bold=(style == "header"))
            if style in _DASHED:
                c.border = Border(left=dash, right=dash, top=dash, bottom=dash)
            if style in ("hardcoded", "formula", "link", "output", "final", "buried", "inconsistent"):
                c.alignment = Alignment(horizontal="right", vertical="center")

    # open on the Legend, and make sure only one tab is selected (else Excel groups them)
    for other in wb.worksheets:
        other.sheet_view.tabSelected = other is ws
    wb.active = 0
    return ws
