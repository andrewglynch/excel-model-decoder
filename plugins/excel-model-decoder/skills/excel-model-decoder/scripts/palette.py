"""
The colour palette for the conventions, in ONE place.

Change a hex code here and the repaint (apply.py), the Legend tab (legend.py)
and new builds all follow. Hex codes are RRGGBB without the '#'.

The defaults are neutral Office-style tints, so a repainted workbook looks
sensible anywhere. To make the conventions match your own brand, the usual
change is HEADER_FILL (for example your primary brand colour), keeping white
bold text on it, so pick a colour dark enough for white text to read.
"""

HEADER_FILL = "1F3864"   # dark navy: headers and row labels, white bold text

# Cell category -> fill (None = no fill)
FILL = {
    "hardcoded": "DAE9F8",     # light blue: typed inputs
    "formula": "F7C7AC",       # light orange: calculations
    "link": "D9D9D9",          # grey: direct links and lookups
    "output": "C1F0C8",        # light green: results other tabs pick up
    "final": "FFFFFF",         # white: final display figures
    "header": HEADER_FILL,
    "buried": "E06666",        # pink: number hidden inside a formula
    "inconsistent": "C00000",  # dark red: formula out of step with neighbours
    "note": None,
    "blank": None,
}

# Categories drawn with white text (everything else is black)
WHITE_TEXT = {"header", "buried", "inconsistent"}

# Categories that get a thin dashed border
DASHED = {"hardcoded", "formula"}
BORDER_COLOUR = "595959"

# Tab type -> tab colour
TAB = {
    "input": "DAE9F8",
    "calculation": "F7C7AC",
    "output": "C1F0C8",
    "divider": "A02B93",
    "control": "000000",
}
