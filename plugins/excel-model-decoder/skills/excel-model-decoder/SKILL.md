---
name: excel-model-decoder
description: Pick up an Excel workbook someone else built and understand it fast, with no documentation. Maps how the tabs fit together and where data flows, finds the key inputs, scenario switches and headline outputs, traces how any number is built, flags risks (buried hard-codes, inconsistent formulas, hidden tabs, external links, INDIRECT/OFFSET, errors), and can repaint the workbook to a clear colour-coding convention with a Legend, a Model map (a short Start here, a clickable flow map, inputs and answers), notes on the headline numbers and a Suggested fixes tab the user picks from, then apply the fixes they adopt. Use whenever the user uploads a .xlsx/.xlsm and asks what it does, how it works, how it fits together, where a number comes from, to explain, map, document, review or audit a model, check for hard-codes or rogue formulas, colour-code / tidy it to a standard, or apply their suggested fixes, even if they don't use those words. Also use when building a new Excel model to these conventions.
---

# Excel model decoder

For the moment someone hands you a workbook and says "can you pick this up?". Five jobs, usually in this order:

1. **Understand it**: map the workbook and brief the user on how it fits together (`map_workbook.py`).
2. **Trace a number**: show exactly how any cell is built, back to the typed inputs (`trace.py`), or what a cell feeds.
3. **Make it readable**: repaint a copy to the colour conventions below, with a Legend tab, a Model map tab (Start here, a clickable flow map of the tabs, where to change things, where the answers are), plain-English notes on the headline results, and a Suggested fixes tab with the ten most useful fixes (`analyse.py`, `suggest_fixes.py`, `apply.py`).
4. **Apply the fixes the user adopts** on the Suggested fixes tab, then decode the result again (`fix.py`).
5. **Build new models** that follow the same conventions from the start.

Everything is read-only on the original. Outputs are always new files.

**Keep it simple for the user.** The point is to make someone's life easier. The decoded copy adds three tabs (Legend, Model map, Suggested fixes) and no more; the briefing is short; the fix list shows the ten that matter most. Say less, well.

Requirements: Python 3 with `openpyxl` and `lxml`. LibreOffice (`soffice`) for refreshing saved results after fixes (`recalc.py`) and for previews; optional.

> **Minimum path** (details in sections 1 to 4):
> 1. `map_workbook.py` the workbook, look at its tabs, brief the user.
> 2. `analyse.py`, then write **types.json** (every tab's type) and, if needed, **overrides.json**.
> 3. Write **story.json** (Start here, tab descriptions, key inputs, headline results) and **notes.json** (a plain-English trace per headline result).
> 4. `suggest_fixes.py`, then review the top 10 in fixes.json.
> 5. `apply.py` with `--types --map --story --notes --fixes`, privacy check, deliver.
> 6. When the user comes back with fixes picked: `fix.py`, `recalc.py`, then decode the fixed copy again.

**Before starting:** workbooks often hold confidential or client data. If the file looks like it might, check the user is comfortable sharing it before going further.

---

## 1. Understand a workbook

### Step 1: map it

```bash
python scripts/map_workbook.py "<workbook.xlsx>" /home/claude/map
```

Writes `map.md` (read this first), `map.json` (structured, used for the Model map tab) and `flow.mmd` (Mermaid diagram of tab-to-tab flow). It works out:

- **Tabs in flow order**, each with an inferred role (input, calculation, output, standalone, or divider for an almost-empty section-break tab such as `INPUTS >`), what it reads from and feeds, its title, column headers and row labels.
- **Flow diagram**: which tabs feed which, with the number of formulas on each link, hidden tabs dashed, external files shown. A tab named like Checks or Controls watches the model rather than being part of it, so it's kept out of the flow.
- **Key inputs**: typed values that formulas actually use: typed numbers on output tabs first (targets, budgets), then by how widely they're used (other tabs first). A list of records (one row per person or item, in a table of several input columns) is one entry per column, labelled by its header.
- **Switches**: dropdowns (data validation lists) and CHOOSE/INDEX selectors, which are usually scenario controls.
- **Results**: values handed from one tab to another, and the end results on the final tabs, with headline-looking rows marked: visible output tabs first, hidden scratch tabs last, error rows never headlined, and side-by-side blocks (a base case and an alternative on the same rows) kept apart, base first.
- **Named ranges** and how often each is used.
- **Things to watch**: formulas reading another file's copy of a tab this workbook also has (a classic copy-between-files mistake: changes here don't reach them), external links, pictures and shapes hidden by Excel's Ctrl+6 setting, hidden tabs, error values, INDIRECT/OFFSET, tabs that feed each other both ways, iterative calculation, manual calc mode, macros, broken or unused names, very long formulas, and counts of buried hard-codes and inconsistent formulas.

Values come from the results saved in the file. If they are missing or stale (the file was generated by code, or `fix.py` just changed formulas), refresh them first:
```bash
python scripts/recalc.py "<file>" "<file, or a new name>"
```
It recalculates with LibreOffice and writes the fresh results back into the file; formulas, formatting and everything else are left as they were. Plain `soffice --convert-to` is not enough: LibreOffice keeps Excel's saved results unless every one is cleared, which `recalc.py` does. Older LibreOffice versions can't calculate XLOOKUP, LET, LAMBDA and dynamic arrays: where LibreOffice gives an error but Excel had saved a result, the saved result is kept, and the script says so. Pass that warning on.

For very large workbooks, add `--no-checks` to skip the formula-quality checks if the run is slow.

### Step 2: look before you explain

The map is inferred. Before briefing the user, open the workbook with openpyxl and look at the top of each important tab (titles, headers, first column of labels, any notes or instructions) so the explanation reflects what the tabs are actually for. Correct any role the script got wrong (a "standalone" tab might be a cover sheet or a checks tab; an "input" tab might be a pasted data extract).

### Step 3: brief the user

Write for someone competent in Excel who has never seen this file. Plain English, short, in this order:

1. **What it's for**: two or three sentences on what the model does, labelled as your reading of it.
2. **How it fits together**: the flow (draw it inline if the interface supports it, otherwise one line per tab in flow order).
3. **Where to change things**: the handful of inputs and switches that matter most, with cell addresses.
4. **Where the answers are**: the headline results and where they sit, with current values.
5. **How the headline number is built**: trace the main result (step 2 below) and walk it back to its inputs in a few sentences.
6. **Things to watch**: the risks, most important first, saying why each matters.
7. **Next steps**: offer to trace any other number, and to produce a decoded copy: repainted to the conventions, with a Model map (Start here, a clickable flow map, inputs and answers), notes on the headline results, and a short list of suggested fixes they can pick from.

Don't paste map.md wholesale. Pick what matters for this model.

---

## 2. Trace a number

```bash
python scripts/trace.py "<workbook.xlsx>" "Summary!D12"              # how is this built?
python scripts/trace.py "<workbook.xlsx>" "'P&L'!F40" --depth 3      # quote names with spaces/symbols
python scripts/trace.py "<workbook.xlsx>" "Inputs!C5" --dependents   # what does this input drive?
```

Prints a tree of cells, each with its label (row label / column header), cached value and formula, down to the typed inputs. Ranges are summarised (how many formulas vs typed values, with a sample formula) and the trace follows one representative cell inside. Named ranges are resolved. Default depth is 5; trace a deeper cell to go further. Dependents are grouped so a whole row of similar formulas reads as one line.

When explaining a trace, turn it into a sentence chain: "Profit after tax is the 12-month total of monthly profit, which is revenue less staff and other costs, less tax at the TaxRate input (25%). Revenue is customers times price per customer (Inputs!C7)..." Point out anything odd on the way (a typed number inside a formula, a cell that differs from its neighbours).

---

## 3. Repaint a copy to the conventions

### The conventions

Cells (if a cell qualifies for more than one, the higher row wins):

| Category | Fill | Font | Border |
|---|---|---|---|
| Formula inconsistent with its neighbours (incl. a typed value sitting in a block of formulas) | #C00000 | white | none |
| Formula with a hard-coded number inside (e.g. `=B4*1.2`, `/12`, `+50000`) | #E06666 | white | none |
| Header / row label, incl. typed years or dates used as column headers | #1F3864 (header colour, see "Make it yours") | white, bold | none |
| Hard-coded value (numbers, dates, %, text data in tables, and text a formula reads or a dropdown sets, e.g. a scenario switch) | #DAE9F8 | black | thin dashed, dark grey #595959 |
| Formula (incl. formula-driven date headers such as EOMONTH) | #F7C7AC | black | thin dashed, dark grey |
| Direct link (`=A1`, `=+A1`, `=-A1`, `=Sheet!A1`) or lookup | #D9D9D9 | black | none |
| Output: the result of a tab that other tabs pick up, usually totals at the top, bottom or side of a block. Judgement, use sparingly | #C1F0C8 | black | none |
| Final output for display / summary | #FFFFFF | black | none |
| Notes and other free text | no fill | black | none |

Numbers that are structural arguments are NOT buried hard-codes: 0 and 1 anywhere, the digits in `ROUND(x,2)`, the months in `EOMONTH(A3,1)`, lookup column indices and match modes, `DATE` parts and similar (full list in `scripts/analyse.py`, `STRUCTURAL`).

Tabs: Input #DAE9F8 · Calculation #F7C7AC · Output #C1F0C8 · Section divider #A02B93 · Control #000000.

Workbook: gridlines off on every tab.

**Legend tab.** Every workbook this skill repaints or creates gets a black **Legend** control tab as the FIRST tab, and the workbook opens on it. It shows a swatch and plain-English meaning for every cell colour, every tab colour, and a note that thousands/millions are scaled by number format only. It follows the conventions itself. The content is defined once in `scripts/legend.py`. If a tab called Legend already exists, the new one is named "Legend 2".

**Make it yours.** All colours live in `scripts/palette.py`. Change a hex code there and the repaint, the Legend and new builds all follow. The usual change is `HEADER_FILL` to a brand colour dark enough for white text.

### Layout and alignment

- **Start every tab in B2.** Column A and row 1 stay empty on every tab (column A about 2.5 wide).
- **Exception: system import tabs.** A tab built to be saved as CSV and imported into another system (for example an accounting journal import) starts in A1, because the import expects headers in row 1, column 1. Say so when delivering.
- **Row headers and row labels: left-aligned.**
- **Column headers: aligned to match the data beneath them.** Right over numbers, currency, percentages and dates; left over text.
- **Data cells:** text left; numbers and dates right; TRUE/FALSE, "OK" and similar check results left.
- **Vertical alignment: centre for every populated cell.**

### Steps

1. Analyse:
   ```bash
   python scripts/analyse.py "<input.xlsx>" /home/claude/analysis.json
   ```
   Prints per-tab counts. analysis.json can be large on a big model; read it with a short script rather than loading it into the conversation.

2. Make the judgement calls (the part a script can't do), in two small files rather than by editing analysis.json:
   - **`/home/claude/types.json`**: every tab's type, `{"Inputs": "input", "Calc": "calculation", ...}`, one of `input`, `calculation`, `output`, `divider` or `control`. Look at what each tab does, not its name. The map's inferred roles are a good starting point, but an input data tab that contains formulas (a staff list, a planned-hires sheet) is still `input`. Hidden tabs get typed too: a hidden tab nothing reads is `calculation` (old working or an unused output), so it's treated as an archive candidate rather than reviewed fix by fix. A Checks tab is `control`.
   - **`/home/claude/overrides.json`** (if needed): `{"Calc!C7": "formula"}` to change a cell's category. Use it to veto an output painted green that isn't a genuine headline result, and to clear obvious false positives in the red (inconsistent) and pink (buried) flags. Overrides change the colour *and* the suggested fixes.
   - Cells marked `output_candidate: "strong"` (a SUM-type total at the edge of a block, picked up by another tab) are painted green by default; `weak` candidates stay orange or grey. On output tabs, formula and link cells that nothing else references become white (final display).
   - **Sanity-check flags.** Genuine inconsistencies look like an extra `+1`, a `*1.05` in one cell, a reference to an external file where neighbours use an internal tab, or a typed number in a block of formulas. Each flag records which neighbour it was measured against (`ref_cell`) and which way (`axis`: row, column or end of row).

3. Write the words only you can write (recommended; on a large or messy model, essential):
   - **`/home/claude/story.json`**: what the Model map says, in your words. The inferred lists are a starting point; on a real model they need a human eye, and yours replace them.
     ```json
     {"start_here": ["A one-year headcount plan: ...", "To change it: the revenue targets on P&L (C5:D5) and ...", "The answer: EBITDA on P&L (E19), base case; the stretch case is on ..."],
      "descriptions": {"Payroll": "Monthly payroll cost per person", "Inputs": "Rates and assumptions"},
      "key_inputs": [{"cell": "'P&L'!C5", "label": "Revenue target, Retail"}],
      "headlines": [{"cell": "'P&L'!E19", "label": "EBITDA, base case (total)"}]}
     ```
     `start_here`: three short lines, what the model does, where to change it, where the answer is. It's the first thing the user reads, so make it count. `descriptions`: one line per tab for "What it holds" (the inferred one is just the first text on the tab). `key_inputs` and `headlines`: the cells that really matter, five to ten of each, as single cells, each with a label that describes that exact cell (its column too: "Gross margin, Retail", not "Gross margin" against a total). Values are read from the file. Start from map.json's lists, but check each one: the inferred labels and values can be wrong on side-by-side blocks, monthly rows and gappy layouts.
   - **`/home/claude/notes.json`**: a plain-English trace for each headline result (the headline `end_results` in map.json, usually 3 to 6 cells), e.g. `{"Summary!C7": "Profit after tax for year one: the 12-month total from Calc!O12. Revenue (customers x price, Inputs!C7) less staff and other costs, less tax at 25% (Inputs!C10)."}`. One to three sentences each, naming the input cells that drive it, as in "When explaining a trace" above. They become Excel notes on those cells (hover to read). Tabs that already have notes are skipped and reported, so the user's own notes are never touched.

4. Suggest fixes (recommended):
   ```bash
   python scripts/suggest_fixes.py "<input.xlsx>" /home/claude/analysis.json /home/claude/map/map.json \
       /home/claude/fixes.json --types /home/claude/types.json [--overrides /home/claude/overrides.json] [--target "Inputs"]
   ```
   Ranks every fix by impact (F01 is the most useful) and prints the tab that numbers moved out of formulas will go to: an input tab named like "Inputs" or "Assumptions", else the first input tab. Use `--target` if that's wrong, and say which tab in your report. What it looks for:
   - formulas reading another file's copy of a tab this workbook also has, one fix per file and tab. The script compares the values Excel saved from the other file with this file's tab: if they line up (80%+ match at the same cells) it offers an automatic repoint, with the match rate in the text; if not, it says how badly they differ (and any row shift it found) and hands it to "Claude, by hand". Never repoint one that doesn't line up.
   - formulas out of step with their neighbours, fixed by copying the pattern from the neighbour they were measured against; the same fix on several cells, or on parallel tabs (a Stretch copy), is one fix. Anything without a clean pattern goes to "Claude, by hand"; a fix that would change nothing, or a "pattern" with no cell references (`=1-1`), is never offered
   - numbers typed inside formulas: one fix per assumption, across formula variants (`x*0.96` and `0.96*x`) and across parallel tabs. Calendar and time constants (12, 365, 220 working days, 8 hours) are one low-priority fix for the whole model.
   - unit conversions (`/1000`, `/1000000`), fixed with a number format, not an input cell
   - hidden tabs the model reads (unhide) and hidden tabs nothing reads (a single "delete or archive" suggestion; their own formulas aren't reviewed)
   - checks: no error values (it says how many there are now, so the user isn't surprised when it fails), each dropdown switch holding a valid option
   - INDIRECT/OFFSET, very long formulas, external links

   Then review fixes.json, **starting with the top 10, which is what the user sees**:
   - **Rename every number's `label`** in `spec.numbers` to plain English ("Employer NI rate"), at least in the top 10. Defaults come from a column header or a neutral "0.15 (Staff list, column O)", never from one row's label, which can be a person's name; any default left in is safe to land in the file, but a real name reads better.
   - **Check each rogue-formula fix**: read the flagged cell and the pattern it would get. A typed number in a block of formulas is often a deliberate actual or override; leave the fix in (the text tells the user to say No if so), but drop anything you can see is a different calculation.
   - **Repoint fixes are checked by the script** against the saved values. For the "Claude, by hand" ones it couldn't confirm, look at the row and column labels around the cells the formulas read before doing anything; a row shift means the formulas need rewriting, not repointing.
   - **Add model-specific checks** the script can't see, as `add_check` entries: totals that should tie across tabs, a balance sheet that should balance. Each is a name and a formula that should come to 0, e.g. `{"type": "add_check", "how": "auto", "where": "Checks", "problem": "...", "fix": "...", "score": 90, "spec": {"name": "Summary total costs = staff + other costs", "formula": "Summary!$C$6-(Calc!$O$8+Calc!$O$9)"}}`. Use absolute references, and check it really is 0 now.
   - **Add readability suggestions** only you can see, as `manual` entries with `"how": "claude"` or `"you"`: units missing from headers, an unlabelled row, a tab doing two jobs. Few and concrete.
   - **Drop** anything not worth the user's time. Then re-sort by `score`, renumber F01, F02, ... and set `group`, `type_label` and `key` on added entries to match the others. A `move_hardcode` spec is `{"target": "Inputs", "numbers": [{"number": "0.15", "label": "...", "places": [{"sheet": "...", "cells": [...]}]}]}`.

5. Apply to a copy:
   ```bash
   python scripts/apply.py "<input.xlsx>" /home/claude/analysis.json "/mnt/user-data/outputs/<name> - decoded.xlsx" \
       --types /home/claude/types.json --map /home/claude/map/map.json --story /home/claude/story.json \
       --notes /home/claude/notes.json --fixes /home/claude/fixes.json
   ```
   Adds three black tabs:
   - **Legend** (first, and the workbook opens on it).
   - **Model map**, in the order a newcomer needs it: Start here; the flow map; switches; key inputs; headline results; things to watch; then every tab in flow order. Your story.json lists replace the inferred ones; where you give none, the inferred lists show (key inputs ranked with typed targets on output tabs first, lists of records and monthly rows as one line each, hidden tabs nothing reads left out; headline results labelled by the cell whose value is shown, preferring a total column). The flow map is built from Excel shapes: one box per tab in its tab colour, in columns by step (linked files in a dashed column on the left, tabs nothing reads in a row underneath), each box a link to its tab with a tooltip saying what it reads and feeds. Lines show the main links only (thicker = more formulas, no labels), run between boxes, and go round the top when they skip a step. Every cell reference and tab name in the tables is a link too (underlined black, because blue means "input" here). Values keep the model's own number formats.
   - **Suggested fixes**: the top 10 fixes as one ranked table, with what's wrong, the fix, who applies it (Automatic, Claude by hand, or You) and an **Adopt?** dropdown painted as an input. If there are more, a line says so and invites the user to ask for the full list (`--fixes-limit 0` shows all). A hidden column holds each fix's spec for `fix.py`.

   If the workbook hides pictures and shapes (Excel's Ctrl+6 setting, which would hide the map), the decoded copy switches it back on; the output says `objects_switched_on` and Things to watch explains. Mention it: their own charts may reappear too.

   `--change-log` adds the old Change log tab (every flagged cell, for an auditor); it's off by default. `--no-diagram` leaves the flow map off.

   To add only the Model map, with no repaint, Legend or fixes (for a user who wants the formatting left alone):
   ```bash
   python scripts/apply.py "<input.xlsx>" "/mnt/user-data/outputs/<name> - mapped.xlsx" --map /home/claude/map/map.json \
       --types /home/claude/types.json --story /home/claude/story.json --map-only
   ```

   The script edits only formatting XML and adds tabs, notes and the map. Formulas, values, cached results, external links, images, comments and names are untouched (tab-position numbers on tab-specific names and print areas are shifted so they still point at the same tab). Never round-trip the file through openpyxl `save()` instead, as it drops images and external-link caches.

6. Verify: formulas identical to the original (load both with openpyxl and compare `.value`), Legend is the first tab and the only selected tab, tab-specific named ranges and print areas still on the right tabs, and the file opens (`soffice --headless --convert-to xlsx`). For a visual check, render to PDF/PNG. LibreOffice shows links blue and ignores Excel's hide-objects setting, so a LibreOffice render is not proof of how it looks in Excel: tell the user to open it in desktop Excel.

7. **Privacy check before delivery.** The Model map, Start here and notes are built from labels in the workbook, and row labels are sometimes people's names, salaries or client names. Read the key inputs, results and notes before delivering; replace anything personal with a neutral description. The Model map is meant to stay with the model when it's shared.

8. Report back briefly: what the model is (one line), the tab types chosen (invite corrections), the three tabs added, where the numbers moved out of formulas would go, and how to use Suggested fixes: pick Yes or No, save, upload, ask you to apply them. If there were more than ten, ask whether they'd like the full list. Remind the user it's an automated first pass to be checked.

If the uploaded workbook already has this skill's tabs, `apply.py` stops. Strip them first, then analyse, map and apply the stripped copy:
```bash
python scripts/fix.py "<decoded.xlsx>" "/home/claude/<name>.xlsx" --strip-only
```

---

## 4. Apply the fixes the user adopted

When the user uploads a decoded workbook with Yes/No picked on the Suggested fixes tab (or tells you in chat which to adopt):

1. Check the adopted "Claude, by hand" fixes first. A repoint is applied mechanically, so confirm the internal tab lines up with the other file's copy; if it doesn't, decline it. A unit conversion takes out `/1000` and adds a thousands number format; check the column header says thousands. Then apply them all to a copy:
   ```bash
   python scripts/fix.py "<decoded.xlsx>" "/home/claude/<name> - fixed.xlsx" --decisions /home/claude/decisions.json \
       [--adopt F01,F05] [--decline F02] [--formula "Summary!C8" "=Calc!N6"]
   ```
   `--adopt` and `--decline` override the tab (use them when the user tells you in chat, or for testing). `--formula` sets formulas you've decided by hand, through the same safe path.

   Automatic fixes marked Yes are applied directly in the file's XML, so charts, images and the user's notes survive:
   - numbers move into a "Moved out of formulas" block under the last row of the target tab. Each has its own label and a number format set from the value (a percentage below 1, otherwise whole numbers or two decimals; never inherited from the column). The formulas then point at them. Several numbers in the same formulas, or several fixes on the same cells, stack.
   - rogue formulas take their neighbours' pattern, external copies are repointed, unit conversions become number formats, hidden tabs are unhidden, and checks go on a **Checks** tab at the end (Check, Difference, Status, and an Overall line), created or extended.

   Shared formulas are written out cell by cell where they're touched. Every moved number is verified afterwards by counting the formulas that point at it; any mismatch is listed under `problems`, so report it rather than saying it worked. This skill's tabs and notes are removed, ready to decode again; the Checks tab stays, because it's part of the model now.
2. The output lists `for_claude_or_user`: adopted fixes that need judgement and weren't applied (rogue formulas without a clean pattern, INDIRECT/OFFSET, long formulas, anything for the user). For each "claude" one, work out the replacement (read the formulas, trace them, check your version gives the same value) and set it with `--formula` in a re-run from the decoded file. If a fix is too risky to do safely, don't force it: explain what you'd do and why you stopped. "You" fixes go back to the user as clear instructions.
3. Refresh the saved results: `python scripts/recalc.py "/home/claude/<name> - fixed.xlsx" "/home/claude/<name> - fixed.xlsx"`. Then check the effect: headline results should move only where a fix meant them to (removing a rogue `+500` should move revenue by 500 and nothing else unexpectedly), and every check on the Checks tab should say OK. If one doesn't, say so before going on: the check may have found a real problem. A check showing "Recalculate in Excel" reads cells LibreOffice couldn't calculate (XLOOKUP and similar on older versions); tell the user to open the file in Excel to see its real result, rather than reporting it as a failure.
4. Decode the fixed copy again, as in section 3: map it, analyse it, update types.json (Checks is `control`), rewrite Start here and the notes if the fixes changed what they say, then suggest fixes with `--previous /home/claude/decisions.json` so fixes the user said No to come back pre-marked No (and adopted ones are gone, because they're fixed), and apply to `/mnt/user-data/outputs/<name> - fixed - decoded.xlsx`.
5. Report: what was applied (from the output), the effect on the headline numbers, check results, anything you did by hand or declined, and what's left on the new Suggested fixes tab.

The fixed workbook is also set to recalculate fully when Excel opens it, so the numbers are right in Excel even without LibreOffice. Without LibreOffice, skip step 3's refresh and tell the user the Model map's values are from before the fixes.

---

## 5. Build new files to the conventions

When asked to build an Excel model to these conventions (openpyxl):
- Fill every input, formula, link, header and output cell per the table (colours from `scripts/palette.py`), with dashed dark grey borders on inputs and formulas only.
- Pull assumptions into input cells rather than burying numbers in formulas, so pink never appears in your own work.
- Colour every tab by type and set `ws.sheet_view.showGridLines = False` on every sheet.
- These conventions replace the blue/black/green font colour scheme some modelling guides use.
- **Add the Legend tab last**, once every other tab is built and before the final save:
  ```python
  import sys; sys.path.insert(0, "<path to this skill>/scripts")
  from legend import add_legend
  add_legend(wb)   # inserts "Legend" first, black tab, opens on it
  ```
  Skip it only for a pure system-import file, where an extra tab would break the import; say so.
- Apply the layout and alignment rules to every cell: start at B2 (except system import tabs), horizontal alignment by content type and header position, vertical centre.
- Simplest reliable method: build the tab, then a final pass that (1) sets alignment on every populated cell and (2) if you built from A1, shifts content to B2 while updating every formula reference, including from other tabs. Recalculate and re-run all checks afterwards.
- **Never convert units in a formula.** No `/1000`, `/1000000`, `*100` for percentages. Formulas work in underlying units; display scale comes from number format only, e.g. thousands `#,##0,;(#,##0,);"-"`, millions `#,##0.0,,;(#,##0.0,,);"-"`, percentages `0.0%` on fractions. Put the unit in the header (e.g. "Revenue (thousands)").
- Codes kept as text (e.g. "001", "006") behave differently in Excel and LibreOffice with SUMIFS/COUNTIFS criteria such as `"<>006"`: Excel treats the criterion as the number 6. Use exact-match criteria or subtraction instead.

---

## What the scripts are (for maintainers)

- `map_workbook.py`, `trace.py`, `analyse.py`, `suggest_fixes.py`, `apply.py`, `fix.py`, `recalc.py`: the steps above.
- `workbook_graph.py`: reads a workbook once (formulas, references, labels, dependents) for map and trace.
- `diagram.py`: lays out the flow map; `package.py` writes it as Excel shapes, and holds the other low-level file edits (relationships, links, notes, removing tabs, the external-link cache).
- `legend.py` and `palette.py`: the Legend tab and the colours, in one place each.
- The repository's `tests/` folder builds a test model that recreates problems seen on real models, and checks a decoded file's structure.

## Known limits

Mapping and tracing:
- INDIRECT and OFFSET build references at run time, so the map and trace can't see what they point at. They are flagged, not followed.
- Key-input counts expand ranges of up to 60 cells; bigger ranges (whole data tables, full columns) are summarised rather than counted cell by cell, so an input used only inside a big SUMIFS range may rank lower than it should.
- Roles, labels and "headline" results are inferred from layout and wording. Side-by-side tables and gappy layouts can mislabel.
- Not seen: VBA logic, Power Query, the Data Model / Power Pivot, pivot table source logic, and data that only exists in external files. The map says when macros, pivots or external links are present.
- Values are cached results from the last save. If the file was saved in manual calc mode, they may be stale.

Repainting:
- The Legend (and Model map) go in at the front, so tab positions shift. Position-based references in the workbook are updated, but VBA in .xlsm files that refers to tabs by number, such as `Sheets(1)`, will now point at the Legend. Flag this when repainting a macro-enabled workbook.
- Decoding an already decoded file: strip this skill's tabs first with `fix.py --strip-only` (`apply.py` stops and says so).
- The flow map's lines are drawn paths, so they don't follow a box someone drags. It shows the 12 biggest links between tabs and 8 from other files; the tab table lists the rest. Very deep models (more than about 8 steps) give a wide map.
- The repaint changes fills, fonts, borders, tab colours and alignment only. Merged cells keep their horizontal alignment; wrap, indent and rotation are kept.
- It does NOT move content to B2, because shifting someone else's model risks breaking external links and named ranges. Mention it if content doesn't start in B2 and offer to fix it separately.
- The inconsistency check compares formula *shape* with immediate neighbours, across the row and down the column. A cell that agrees with its neighbours one way isn't flagged for differing the other way, and a SUM total at the end of a row isn't a rogue. It won't catch a formula with the right shape pointing at the wrong row, or a rogue at the start of a row. A reference typed over as a number (`=E5+3` in a row of `=D5+Inputs!$C$5`) is always flagged.
- Header vs data vs note for text is heuristic.
- Conditional formatting is left in place and can visually override fills.
- Unit conversions such as `/1000` are flagged pink like any other buried number; the suggested fix replaces them with a number format.

Notes and fixes:
- Notes are added only to tabs with no notes of their own, and removed again only if every note on the tab is this skill's (author "Model decoder").
- Moving a number out of formulas replaces every buried occurrence of that number in the listed cells, and never structural numbers (ROUND digits, lookup columns and so on). The new input block goes under the last row of the target tab, and its label column is widened if a label wouldn't fit.
- A rogue formula is replaced with its neighbour's pattern. If the difference was deliberate, the user should say No; the fix text tells them so.
- The error check covers each model tab's used range (from A1) when the fix was suggested; rows added later beyond it aren't covered. Hidden tabs nothing reads are left out.
- Repointing an external copy assumes the two tabs are laid out the same; Claude checks before suggesting it, but say so if unsure.
- Without LibreOffice, edited cells and everything downstream keep their old saved values until Excel recalculates on open, so the Model map and previews show pre-fix numbers.
