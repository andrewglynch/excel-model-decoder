# Excel model decoder

**A Claude skill for picking up a spreadsheet someone else built and understanding it fast, even with no documentation.**

Upload a workbook and ask "how does this model work?" or "where does the profit figure come from?". Claude will:

- **Map it**: which tabs feed which, in the order data flows, drawn as a diagram.
- **Find what matters**: the key inputs and scenario switches, and where the answers are.
- **Trace any number** back to the typed inputs it comes from, in plain English.
- **Flag the risks**: numbers typed inside formulas, formulas out of step with their neighbours, hidden tabs, external links, INDIRECT/OFFSET, error values, macros, manual calculation.
- **Make it readable**: repaint a copy to a simple colour code, with a **Legend** tab and a **Model map** tab, so the documentation lives inside the file from then on.

Your original file is never changed. Everything is written to a new copy.

![A repainted calculation tab: inputs blue, formulas orange, links grey, outputs green, a number hidden inside a formula in pink and a rogue formula in dark red](docs/images/repainted-calc.png)

*Above: a repainted calculation tab. The dark red cell is a formula that differs from its neighbours (someone added `+500`). The pink rows have numbers typed inside the formula (a 10% cost assumption and a `/12`) rather than in an input cell.*

## What you get

| | |
|---|---|
| **A briefing in the chat** | What the model is for, how it flows, where to change things, where the answers are, how the headline number is built, and what to watch out for. |
| **Model map tab** | The same map, inside the workbook: tabs in flow order, key inputs, switches, results and risks. |
| **Legend tab** | What every cell and tab colour means, at the front of the workbook. |
| **Change log tab** | Every flagged cell, for checking (delete it before sharing if you like). |

![The Model map tab](docs/images/model-map.png)

See [`examples/`](examples) for a test model before and after, and the full map Claude produced for it.

## Install

**In the Claude app (web or desktop):**
1. Download `excel-model-decoder-skill.zip` from the [latest release](../../releases/latest).
2. Go to the **Plugins** page, select **Add**, then **Upload plugin**, and choose the zip.

Or, to receive updates, select **Add marketplace** on the same page and give it this repository: `YOUR-GITHUB-USERNAME/excel-model-decoder`.

On Team and Enterprise plans, your organisation's admin settings decide whether you can add skills and marketplaces.

**In Claude Code:**
```bash
claude plugin marketplace add YOUR-GITHUB-USERNAME/excel-model-decoder
claude plugin install excel-model-decoder@excel-model-decoder-marketplace
```
(Or from inside a session, `/plugin marketplace add YOUR-GITHUB-USERNAME/excel-model-decoder`.)

**Requirements:** Python 3 with `openpyxl` and `lxml`, which Claude's own environment already has. LibreOffice is optional, for recalculating files and rendering previews.

## Using it

Upload an `.xlsx` or `.xlsm` file and ask things like:

- "I've inherited this model. How does it work?"
- "Where does the profit after tax on the Summary tab come from?"
- "What does the growth rate input affect?"
- "Check this model for hard-codes and rogue formulas."
- "Colour-code this to the conventions and add a model map."
- "Add a model map tab but don't change the formatting."

## The colour code

| Colour | Means |
|---|---|
| Light blue, dashed border | A typed input. Change these to change the model. |
| Light orange, dashed border | A formula. Don't type over it. |
| Grey | A direct link or lookup from elsewhere. |
| Light green | An output other tabs pick up. |
| Dark navy, white text | Headers and row labels. |
| Pink | Warning: a number typed inside a formula. |
| Dark red | Warning: a formula that differs from those around it. |

Tab colours follow the same idea: blue for inputs, orange for calculations, green for outputs, purple for section dividers, black for admin tabs (Legend, Model map, Change log).

**Make it your own:** all colours live in one file, [`scripts/palette.py`](plugins/excel-model-decoder/skills/excel-model-decoder/scripts/palette.py). Change `HEADER_FILL` to your brand colour (dark enough for white text) and everything follows.

## Limits worth knowing

- It reads formulas, not intentions. Tab roles, labels and "headline" results are inferred from layout and wording, so check them.
- INDIRECT and OFFSET build references at run time, so they are flagged rather than followed.
- VBA, Power Query, the Data Model and data held in linked external files are not analysed (their presence is flagged).
- Values come from the results saved in the file. If it was saved in manual calculation mode, they may be out of date.

It is an automated first pass. Check what it tells you before relying on it.

## Privacy

The workbook is processed inside your Claude session, like any file you upload to Claude. Follow your organisation's rules on what data you share with AI tools, especially client or personal data.

## Repository layout

```
.claude-plugin/marketplace.json          marketplace listing
plugins/excel-model-decoder/
  .claude-plugin/plugin.json             plugin manifest
  skills/excel-model-decoder/
    SKILL.md                             the instructions Claude follows
    scripts/map_workbook.py              maps tabs, flow, inputs, switches, outputs, risks
    scripts/trace.py                     traces how a cell is built, or what it feeds
    scripts/analyse.py                   classifies cells, flags hard-codes and rogue formulas
    scripts/apply.py                     repaints a copy, adds Legend, Model map, Change log
    scripts/legend.py                    Legend tab content
    scripts/palette.py                   the colours, in one place
    scripts/workbook_graph.py            shared engine that reads the workbook's references
examples/                                a test model, before and after
```

## Licence

MIT. See [LICENSE](LICENSE).
