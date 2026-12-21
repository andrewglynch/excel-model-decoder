# Excel model decoder (a Claude skill)

Inherited a spreadsheet with no documentation? Give it to Claude with this skill and it will:

- **Map it**: which tabs feed which, in the order data flows, as a diagram.
- **Find what matters**: the key inputs and scenario switches, and where the answers are.
- **Trace any number** back to the typed inputs it comes from, in plain English.
- **Flag the risks**: numbers typed inside formulas, formulas out of step with their neighbours, hidden tabs, external links, INDIRECT/OFFSET, error values, macros.
- **Make it readable**: repaint a copy to a simple colour code (inputs, formulas, links, outputs, warnings), with a Legend tab and a Model map tab so the documentation lives inside the file.

The original file is never changed.

## Install

Add the `excel-model-decoder` folder as a skill in Claude (Settings, Capabilities, Skills), or copy it into your Claude Code skills folder. Then upload a workbook and ask something like "how does this model work?" or "where does the profit figure come from?".

Needs Python 3 with `openpyxl` and `lxml` (both available in Claude's environment). LibreOffice is optional.

## Make it yours

All colours live in `scripts/palette.py`. Change `HEADER_FILL` to your brand colour (dark enough for white text) and the repaint, Legend and any new builds follow.

## Files

| File | What it does |
|---|---|
| `SKILL.md` | Instructions Claude follows |
| `scripts/map_workbook.py` | Maps tabs, flow, inputs, switches, outputs and risks |
| `scripts/trace.py` | Traces how a cell is built, or what it feeds |
| `scripts/analyse.py` | Classifies every cell and flags buried hard-codes and inconsistent formulas |
| `scripts/apply.py` | Repaints a copy and adds the Legend, Model map and Change log tabs |
| `scripts/legend.py` | The Legend tab content, shared by repaints and new builds |
| `scripts/palette.py` | The colours, in one place |
| `scripts/workbook_graph.py` | Shared engine that reads the workbook and its references |

Output is an automated first pass. Check it before relying on it.
