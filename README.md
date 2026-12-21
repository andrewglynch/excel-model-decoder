# Excel model decoder

**A Claude skill for picking up a spreadsheet someone else built and understanding it fast, even with no documentation.**

Upload a workbook and ask "how does this model work?" or "where does the profit figure come from?". Claude will:

- **Map it**: which tabs feed which, in the order data flows, drawn as a diagram.
- **Find what matters**: the key inputs and scenario switches, and where the answers are.
- **Trace any number** back to the typed inputs it comes from, in plain English.
- **Flag the risks**: numbers typed inside formulas, formulas out of step with their neighbours, hidden tabs, external links, INDIRECT/OFFSET, error values, macros, manual calculation.
- **Make it readable**: repaint a copy to a simple colour code, with a **Legend** tab and a **Model map** tab (a three-line "Start here", a clickable map of the tabs, where to change things and where the answers are), and notes on the headline numbers explaining how each is built, so the documentation lives inside the file from then on.
- **Suggest fixes you can pick from**: a **Suggested fixes** tab lists the ten changes that would help most, each with an Adopt? dropdown. Mark Yes or No, upload it again, and Claude applies the ones you chose.

It adds three tabs to your copy and nothing more. The aim is to make picking up someone else's model easier, not to bury you in output.

Your original file is never changed. Everything is written to a new copy.

![A repainted calculation tab: inputs blue, formulas orange, links grey, outputs green, a number hidden inside a formula in pink and a rogue formula in dark red](docs/images/repainted-calc.png)

*Above: a repainted calculation tab. The dark red cell is a formula that differs from its neighbours (someone added `+500`). The pink rows have numbers typed inside the formula (a 10% cost assumption and a `/12`) rather than in an input cell.*

## Before and after

Everything below comes from the test model in [`examples/`](examples), run through the skill as it is.

**Tabs coloured by job.** Inputs blue, calculations orange, outputs green, section dividers purple. The Legend, Model map and Suggested fixes go at the front, in black.

![Tab bar before and after: plain white tabs become blue, orange, green and purple, with black Legend, Model map and Suggested fixes tabs](docs/images/tabs-before-after.png)

*Tab bar drawn from the tab names and colours saved in each file. The hidden Lookups tab gets coloured too, but Excel doesn't show hidden tabs in the bar.*

**A map you can click through.** The Model map starts with three lines saying what the model does, where to change it and where the answer is. Then comes a map of the tabs, built from real Excel shapes: one box per tab in its tab colour, in columns by step. Click a box to jump to that tab; hover to see what it reads and feeds. Files the model links to sit in a dashed column on the left, hidden tabs are dashed, and tabs nothing reads sit underneath. Thicker lines mean more formulas. Every cell reference in the tables below is a link too.

![Start here and the flow map on a larger test model: another file feeding Costs, four input tabs feeding Payroll, Recovery and the P&L, and Cover, a hidden Old tab and a checks area in a row underneath as not part of the flow](docs/images/flow-map.png)

*The top of the Model map on the larger test model in [`examples/`](examples). The dashed box on the left is another file: Costs reads that file's copy of Payroll instead of this file's own Payroll tab, a classic copy-between-files mistake. The hidden "Old" tab feeds nothing, so it sits with the tabs outside the flow.*

Claude writes the Start here lines, a one-line description of each tab, and the key inputs and headline results it judges matter most. The lists the skill works out for itself are only a starting point, because on a large real-world model a human eye picks better.

**The headline numbers explain themselves.** Each headline result gets an Excel note (hover over the red corner) tracing how it's built, back to the input cells that drive it.

![An Excel note on Profit after tax explaining it is the 12-month total from Calc, revenue less staff and other costs less tax at the 25% rate, with the input cells named](docs/images/note.png)

**Inputs in blue.** Every typed value the model runs on gets a light blue fill and a dashed border, so you can see straight away what you're allowed to change. That includes the Scenario dropdown, because twelve formulas read it.

![Inputs tab before and after: typed assumptions turn light blue with dashed borders, labels navy](docs/images/inputs-before-after.png)

**Calculations, links and warnings.** Formulas go orange, straight links and lookups grey, and totals picked up by other tabs green. Problems stand out: pink for numbers typed inside formulas (the `/12` in staff costs and the 10% in other costs), dark red for a formula out of step with its row (someone added `+500` in September).

![Calculation tab before and after](docs/images/calc-before-after.png)

**Summary tabs stay clean.** On output tabs, figures nothing else reads are left white for display, and links back to the workings go grey.

![Summary tab before and after](docs/images/summary-before-after.png)

## Suggested fixes: you choose, Claude applies

The decoded copy includes a **Suggested fixes** tab with the ten fixes that would help most, ranked: what's wrong, what the fix is, and whether it's applied automatically, by Claude by hand, or needs you. Each row has an **Adopt?** dropdown, coloured blue like every other input. If there are more than ten, the tab says so and Claude will show you the full list if you ask.

![The Suggested fixes tab as one ranked table: a rogue formula, a 10% typed into twelve formulas, three checks to add, an INDIRECT to replace, a hidden tab and the months-in-a-year constant, each with an Adopt? dropdown](docs/images/suggested-fixes.png)

*Ranked by how much each fix helps. Calendar constants such as the `12` in months-in-a-year come last as one low-priority fix: usually right, but worth a labelled cell if someone might change them.*

Pick Yes or No, save, upload the file again and say "apply my suggested fixes". Claude then:

- **moves numbers typed inside formulas** into labelled input cells on your inputs tab, and points the formulas at them. One fix covers an assumption however many rows it's copied down, however the formula is written, and across parallel tabs.
- **realigns rogue formulas** with the cells around them
- **repoints formulas** that read another file's copy of a tab back to this file's own tab, but only when the values Excel saved from the other file show the two tabs line up. If they don't, it says so and leaves the change to Claude, by hand.
- **swaps unit conversions** such as `/1000` for a thousands number format
- **unhides hidden tabs**
- **adds checks** on a new Checks tab (no error values anywhere, each scenario switch set to a valid option, plus model-specific tie-outs such as totals agreeing across tabs) with an overall pass/fail line
- does the **judgement calls** you adopted by hand, such as replacing an INDIRECT, or explains why it shouldn't
- **decodes the result again**, so you get a fresh Model map and a shorter Suggested fixes list. Anything you said No to comes back already marked No.

The edits are made directly in the file, so your charts, images and notes survive.

![After the fixes: the two numbers now sit as labelled inputs on the Inputs tab, a new Checks tab shows all checks passing, and the calculation tab has no pink or dark red left](docs/images/fixes-applied.png)

*After adopting every fix except the INDIRECT on the test model. Removing the rogue `+500` takes revenue down by exactly 500 (766,870 to 766,370) and profit after tax from (28,363) to (28,701); every check passes.*

## What you get

| | |
|---|---|
| **A briefing in the chat** | What the model is for, how it flows, where to change things, where the answers are, how the headline number is built, and what to watch out for. |
| **Legend tab** | What every cell and tab colour means, at the front of the workbook. |
| **Model map tab** | Start here, the clickable flow map, switches, key inputs, headline results, things to watch, and every tab in flow order. |
| **Suggested fixes tab** | The ten most useful fixes, with an Adopt? dropdown. Claude applies the ones you choose. |
| **Notes on the headline numbers** | A plain-English explanation on each headline result, naming the inputs behind it. |

![The Model map tab: Start here, the flow map, switches, key inputs, headline results, things to watch and every tab](docs/images/model-map.png)

*The Model map on the Widget test model. The Start here lines, tab descriptions, key inputs and headline results are Claude's picks; values show in the model's own number formats: the tax rate as 25%, money with thousands separators, losses in brackets.*

See [`examples/`](examples) for:

- **The Widget test model at every stage:** the original, the decoded copy, the decoded copy with fixes picked (all Yes except the INDIRECT), the decoded copy after the fixes were applied, and the full map Claude produced.
- **A larger headcount-and-P&L test model**, original and decoded, that recreates problems found in real models: a tab reading another file's copy of itself (`Old Forecast.xlsx`), a hidden tab nothing reads, the same assumption typed into formulas on parallel tabs, and pictures switched off.

## Install

**In the Claude app (web or desktop):**
1. Download `excel-model-decoder-skill.zip` from the [latest release](../../releases/latest).
2. Go to the **Plugins** page, select **Add**, then **Upload plugin**, and choose the zip.

Or, to receive updates, select **Add marketplace** on the same page and give it this repository: `andrewglynch/excel-model-decoder`.

On Team and Enterprise plans, your organisation's admin settings decide whether you can add skills and marketplaces.

**In Claude Code:**
```bash
claude plugin marketplace add andrewglynch/excel-model-decoder
claude plugin install excel-model-decoder@excel-model-decoder-marketplace
```
(Or from inside a session, `/plugin marketplace add andrewglynch/excel-model-decoder`.)

**Requirements:** Python 3 with `openpyxl` and `lxml`, which Claude's own environment already has. LibreOffice is optional; it's used to refresh the numbers after fixes are applied and to render previews.

## Using it

Upload an `.xlsx` or `.xlsm` file and ask things like:

- "I've inherited this model. How does it work?"
- "Where does the profit after tax on the Summary tab come from?"
- "What does the growth rate input affect?"
- "Check this model for hard-codes and rogue formulas."
- "Colour-code this to the conventions and add a model map."
- "Add a model map tab but don't change the formatting."
- "Apply my suggested fixes." (with the decoded file, Adopt? column filled in)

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

Tab colours follow the same idea: blue for inputs, orange for calculations, green for outputs, purple for section dividers, black for admin tabs (Legend, Model map, Suggested fixes, Checks).

Every repainted workbook opens on this Legend tab:

![The Legend tab](docs/images/legend.png)

**Make it your own:** all colours live in one file, [`scripts/palette.py`](plugins/excel-model-decoder/skills/excel-model-decoder/scripts/palette.py). Change `HEADER_FILL` to your brand colour (dark enough for white text) and everything follows.

## Limits worth knowing

- It reads formulas, not intentions. Tab roles and labels are inferred from layout and wording, and Claude picks the key inputs and headline results, so check them.
- INDIRECT and OFFSET build references at run time, so they are flagged rather than followed.
- VBA, Power Query, the Data Model and data held in linked external files are not analysed (their presence is flagged).
- Values come from the results saved in the file. If it was saved in manual calculation mode, they may be out of date.
- After fixes, LibreOffice refreshes the numbers but can't calculate newer functions such as XLOOKUP and LET in older versions. Those cells keep Excel's last result, and any check that reads them says "Recalculate in Excel" until you open the file in Excel.
- Suggested fixes are suggestions. A formula that differs from its neighbours may be a deliberate override or one-off adjustment: say No to that fix and give it its own labelled row instead.
- Open the decoded copy in desktop Excel. Previews in other apps may not show the map's shapes or links properly.

It is an automated first pass. Check what it tells you before relying on it.

## Privacy

The workbook is processed inside your Claude session, like any file you upload to Claude. Follow your organisation's rules on what data you share with AI tools, especially client or personal data.

The Model map and notes are built from labels in your workbook, so they can repeat names or figures from it. Claude checks them before handing the file back, but look before you share the decoded copy outside your team.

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
    scripts/apply.py                     repaints a copy, adds Legend, Model map, Suggested fixes and notes
    scripts/diagram.py                   lays out the flow map (drawn as Excel shapes)
    scripts/suggest_fixes.py             lists fixes worth making, for the Suggested fixes tab
    scripts/fix.py                       applies the fixes a user adopted; strips the skill's tabs
    scripts/recalc.py                    refreshes saved results with LibreOffice after formulas change
    scripts/package.py                   low-level file helpers: links, pictures, notes, tabs
    scripts/legend.py                    Legend tab content
    scripts/palette.py                   the colours, in one place
    scripts/workbook_graph.py            shared engine that reads the workbook's references
examples/                                test models: the Widget plan at every stage, and a larger plan, decoded
tests/                                   builds the larger test model; checks a decoded file's structure
```

## Licence

MIT. See [LICENSE](LICENSE).
