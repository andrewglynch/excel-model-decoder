#!/usr/bin/env python3
"""
Trace how one number is built (precedents) or what it feeds (dependents).

Usage:
    python trace.py <workbook.xlsx> "<Sheet>!<Cell>" [--depth 5] [--dependents]

Examples:
    python trace.py model.xlsx "Summary!D12"
    python trace.py model.xlsx "'P&L'!F40" --depth 3
    python trace.py model.xlsx "Inputs!C5" --dependents

Prints an indented tree: cell, label, cached value and formula, ending at the
typed inputs. Ranges are summarised (how many formulas vs inputs, a sample
formula) rather than expanded cell by cell. Read-only.
"""
import re
import sys
from collections import defaultdict
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))
from openpyxl.utils import column_index_from_string  # noqa: E402
from workbook_graph import Workbook, a1, box_a1, formula_text, is_number, qs, unquote  # noqa: E402
from map_workbook import fmt  # noqa: E402


def parse_target(t, W):
    m = re.match(r"^(?P<sheet>'(?:[^']|'')+'|[^!]+)!\$?(?P<col>[A-Z]{1,3})\$?(?P<row>\d+)$", t.strip())
    if not m:
        sys.exit(f"Can't read {t!r}. Use Sheet!A1 (quote sheet names with spaces: 'My tab'!A1).")
    sh = unquote(m.group("sheet")) if m.group("sheet").startswith("'") else m.group("sheet")
    if sh not in W.sheets:
        close = [s for s in W.sheets if s.lower() == sh.lower()]
        if not close:
            sys.exit(f"No tab called {sh!r}. Tabs: {', '.join(W.sheets)}")
        sh = close[0]
    return sh, int(m.group("row")), column_index_from_string(m.group("col"))


def describe(W, sh, r, c):
    f = W.formulas.get((sh, r, c))
    v = W.value(sh, r, c) if f else W.raw(sh, r, c)
    lab = W.label(sh, r, c)
    kind = "formula" if f else ("INPUT" if W.raw(sh, r, c) is not None else "empty")
    s = f"{qs(sh)}!{a1(r, c)}"
    if lab:
        s += f"  \"{lab}\""
    s += f"  = {fmt(v)}" if v is not None else ""
    if f:
        s += f"    {f if len(f) <= 140 else f[:137] + '...'}"
    else:
        s += f"    [{kind}]"
    return s


def range_summary(W, ref):
    r1, c1, r2, c2 = ref.box
    cells = W.cells.get(ref.sheet, {})
    n_f = n_i = 0
    sample = None
    if ref.size > 20000:
        return f"{ref}: large range ({ref.size:,} cells), not expanded", None
    for (r, c) in cells:
        if r1 <= r <= r2 and c1 <= c <= c2:
            if (ref.sheet, r, c) in W.formulas:
                n_f += 1
                sample = sample or (ref.sheet, r, c)
            elif is_number(cells[(r, c)].value) or cells[(r, c)].is_date:
                n_i += 1
    lab = W.row_label(ref.sheet, r1, c1) if r1 == r2 else W.col_label(ref.sheet, r1, c1)
    name = f" (named range {ref.name})" if ref.name else ""
    s = f"{ref}{name}"
    if lab:
        s += f"  \"{lab}\""
    s += f": {n_f} formulas, {n_i} typed values"
    if sample:
        s += f"; e.g. {a1(sample[1], sample[2])} {W.formulas[sample]}"
    return s, sample


def precedents(W, sh, r, c, depth, seen, pre="", out=None):
    out = out if out is not None else []
    refs = W.refs.get((sh, r, c), [])
    blind = {"INDIRECT", "OFFSET"} & W.funcs.get((sh, r, c), set())
    items = []
    if blind:
        items.append(("note", f"uses {', '.join(sorted(blind))}: the cells it reads are decided at run time"))
    done = set()
    for x in refs:
        key = (x.external, x.sheet, x.box)
        if key in done:
            continue
        done.add(key)
        items.append(("ref", x))
    for i, (kind, x) in enumerate(items):
        last = i == len(items) - 1
        branch, cont = ("└─ ", "   ") if last else ("├─ ", "│  ")
        if kind == "note":
            out.append(pre + branch + x)
            continue
        if x.external:
            out.append(pre + branch + f"EXTERNAL {x}")
            continue
        if x.single:
            rr, cc = x.box[0], x.box[1]
            line = describe(W, x.sheet, rr, cc)
            if x.name:
                line += f"   (named range {x.name})"
            out.append(pre + branch + line)
            node = (x.sheet, rr, cc)
            if node in W.formulas:
                if node in seen:
                    out.append(pre + cont + "└─ (already traced above)")
                elif depth > 1:
                    seen.add(node)
                    precedents(W, x.sheet, rr, cc, depth - 1, seen, pre + cont, out)
                else:
                    out.append(pre + cont + "└─ ... (depth limit, trace this cell to go further)")
        else:
            line, sample = range_summary(W, x)
            out.append(pre + branch + line)
            if sample and depth > 1 and sample not in seen:
                seen.add(sample)
                out.append(pre + cont + f"└─ inside the range, {describe(W, *sample)}")
                precedents(W, *sample, depth - 1, seen, pre + cont + "   ", out)
    return out


def dependents(W, sh, r, c, depth, seen, pre="", out=None):
    out = out if out is not None else []
    deps = [k for k in W.dependents_of(sh, r, c) if k not in seen]
    # group by tab and formula shape so a whole row reads as one line
    groups = defaultdict(list)
    for k in deps:
        shape = re.sub(r"\$?[A-Z]{1,3}\$?\d+", "REF", W.formulas[k])
        groups[(k[0], k[1], shape)].append(k)
    keys = sorted(groups, key=lambda g: (W.sheets.index(g[0]), g[1]))
    for i, g in enumerate(keys):
        cells = sorted(groups[g], key=lambda k: k[2])
        last = i == len(keys) - 1
        branch, cont = ("└─ ", "   ") if last else ("├─ ", "│  ")
        first = cells[0]
        if len(cells) == 1:
            out.append(pre + branch + describe(W, *first))
        else:
            span = box_a1((first[1], first[2], cells[-1][1], cells[-1][2]))
            lab = W.row_label(first[0], first[1], first[2])
            out.append(pre + branch + f"{len(cells)} cells in {qs(first[0])}!{span}  \"{lab}\"  like {W.formulas[first]}")
        seen.update(cells)
        if depth > 1:
            dependents(W, *first, depth - 1, seen, pre + cont, out)
    return out


def main():
    args = sys.argv[1:]
    depth = 5
    if "--depth" in args:
        i = args.index("--depth")
        depth = int(args[i + 1])
        del args[i:i + 2]
    down = "--dependents" in args
    args = [a for a in args if not a.startswith("--")]
    if len(args) != 2:
        sys.exit(__doc__)
    W = Workbook(args[0])
    sh, r, c = parse_target(args[1], W)
    print(describe(W, sh, r, c))
    if down:
        lines = dependents(W, sh, r, c, depth, {(sh, r, c)})
        print("\n".join(lines) if lines else "   (nothing in this workbook reads this cell)")
    else:
        if (sh, r, c) not in W.formulas:
            print("   (a typed value: this is where the chain starts)")
            return
        print("\n".join(precedents(W, sh, r, c, depth, {(sh, r, c)})))


if __name__ == "__main__":
    main()
