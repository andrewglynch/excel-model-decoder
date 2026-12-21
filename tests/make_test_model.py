"""
Build "Plan test.xlsx": a synthetic headcount and P&L plan that recreates problems
found when testing on real models: a column-oriented table with a typed override,
assumptions copied down a column, several numbers in one formula, a /1000 unit
conversion, formulas reading another file's copy of a tab, side-by-side base and
alternative blocks, a list of staff records, a hidden tab nothing reads, an error in
column A, an XLOOKUP, two input tabs (scenario first), and Excel's hide-objects
setting switched on.

Usage: python tests/make_test_model.py <output folder>     (needs LibreOffice)
"""
import zipfile, shutil, subprocess, re, sys
from pathlib import Path
import openpyxl
from openpyxl.worksheet.datavalidation import DataValidation

D = Path(sys.argv[1] if len(sys.argv) > 1 else ".").resolve()
D.mkdir(exist_ok=True)
import tempfile
T = Path(tempfile.mkdtemp())       # intermediate files

# the external "other file", with a tab of the same name as one in the plan
ext = openpyxl.Workbook()
ws = ext.active
ws.title = "Payroll"
for r in range(5, 15):
    ws.cell(r, 6, 1000 + r)
ext.save(D / "Old Forecast.xlsx")

wb = openpyxl.Workbook()
wb.remove(wb.active)

cover = wb.create_sheet("Cover")
cover["B2"] = "Headcount and P&L plan"

stretch = wb.create_sheet("Stretch")          # an input tab that comes first (M5)
stretch["B2"] = "Stretch scenario"
stretch["B4"], stretch["C4"] = "Stretch uplift", 0.1

assum = wb.create_sheet("Assumptions")        # the real inputs tab (M5)
assum["B2"] = "Assumptions"
assum["B4"], assum["C4"] = "Month", None
assum["B5"] = None
import datetime as dt
for i in range(3):                               # date headers in column B, to provoke M1
    c = assum.cell(4 + i, 2, dt.date(2027, 4 + i, 1))
    c.number_format = "mmm-yy"
assum["B8"], assum["C8"] = "Selected month", "Apr-27"
assum["B9"], assum["C9"] = "Revenue growth", 0.05
assum.column_dimensions["B"].width = 12

staff = wb.create_sheet("Staff")              # per-record inputs (M2)
staff["B2"] = "Staff list"
for j, h in enumerate(["Name", "Grade", "FTE", "Salary"]):
    staff.cell(4, 2 + j, h)
for i in range(30):
    r = 5 + i
    staff.cell(r, 2, f"Person {i+1:02d}")
    staff.cell(r, 3, ["A", "B", "C"][i % 3])
    staff.cell(r, 4, 1)
    staff.cell(r, 5, 30000 + 1000 * i)

rates = wb.create_sheet("Rates")
rates["B2"] = "Grade rates"
for j, h in enumerate(["Grade", "Day rate", "Utilisation"]):
    rates.cell(4, 2 + j, h)
for i, (g, dr, u) in enumerate([("A", 500, 0.8), ("B", 700, 0.75), ("C", 900, 0.6)]):
    rates.cell(5 + i, 2, g); rates.cell(5 + i, 3, dr); rates.cell(5 + i, 4, u)

calc = wb.create_sheet("Recovery")            # column-oriented table (H1)
calc["B2"] = "Recovery by person"
for j, h in enumerate(["Name", "Day rate", "Utilisation", "Annual recovery"]):
    calc.cell(4, 2 + j, h)
for i in range(30):
    r = 5 + i
    calc.cell(r, 2, f"=Staff!B{r}")
    calc.cell(r, 3, f"=VLOOKUP(Staff!C{r},Rates!$B$5:$D$7,2,FALSE)")
    calc.cell(r, 4, f"=VLOOKUP(Staff!C{r},Rates!$B$5:$D$7,3,FALSE)")
    calc.cell(r, 5, f"=C{r}*D{r}*220*Staff!D{r}")
calc["C10"] = 650                               # typed rate override in a column of lookups (H1)
calc["B36"], calc["E36"] = "Total", "=SUM(E5:E34)"

pay = wb.create_sheet("Payroll")              # same assumption down a column (M4), two numbers (H4)
pay["B2"] = "Payroll"
for j, h in enumerate(["Name", "Salary", "Monthly", "Employer NI", "Thousands"]):
    pay.cell(4, 2 + j, h)
for i in range(30):
    r = 5 + i
    pay.cell(r, 2, f"=Staff!B{r}")
    pay.cell(r, 3, f"=Staff!E{r}*Staff!D{r}")
    pay.cell(r, 4, f"=C{r}/12")
    pay.cell(r, 5, f"=IF(D{r}>0,0.15*((D{r}*0.96)-416),0)")
    pay.cell(r, 6, f"=D{r}/1000")              # unit conversion (L3)
pay["B36"], pay["D36"], pay["E36"] = "Total", "=SUM(D5:D34)", "=SUM(E5:E34)"

xref = wb.create_sheet("Costs")               # reads a same-named tab in another file (M6, H2)
xref["B2"] = "Costs"
for j, h in enumerate(["Item", "Jan", "Feb", "Mar", "Apr"]):
    xref.cell(4, 2 + j, h)
for i in range(6):
    r = 5 + i
    xref.cell(r, 2, f"Cost line {i+1}")
    for c in range(3, 7):
        xref.cell(r, c, f"=Payroll!$E${5+i}*{c-2}")
for c in range(3, 7):                            # row 8 reads the external copy throughout
    xref.cell(8, c, f"='[Old Forecast.xlsx]Payroll'!$F${5+c}")
xref["B12"] = "Other overheads"
xref["C12"] = "=5.8-2-0.1-0.1"                   # several numbers in one formula (M4)

pl = wb.create_sheet("P&L")                   # side-by-side blocks, typed targets (M3, M2)
pl["B2"] = "P&L by business unit"
pl["C3"], pl["K3"] = "Base", "Increased headcount"
for j, h in enumerate(["Retail", "Networks", "Total"]):
    pl.cell(4, 3 + j, h); pl.cell(4, 11 + j, h)
pl["B5"], pl["C5"], pl["D5"] = "Revenue target", 900000, 1200000
pl["E5"] = "=C5+D5"
pl["K5"], pl["L5"], pl["M5"] = "=C5*(1+Stretch!$C$4)", "=D5*(1+Stretch!$C$4)", "=K5+L5"
pl["B6"], pl["C6"], pl["D6"] = "Staff costs", "=Payroll!$D$36*6", "=Payroll!$D$36*6"
pl["E6"], pl["K6"], pl["L6"], pl["M6"] = "=C6+D6", "=C6*1.1", "=D6*1.1", "=K6+L6"
pl["B7"], pl["C7"], pl["D7"] = "Other costs", "=SUM(Costs!C5:F11)/2", "=SUM(Costs!C5:F11)/2"
pl["E7"], pl["K7"], pl["L7"], pl["M7"] = "=C7+D7", "=C7", "=D7", "=K7+L7"
for col in "CDEKLM":
    pl[f"{col}8"] = f"={col}5-{col}6-{col}7"
pl["B8"] = "EBITDA"
pl["B9"], pl["C9"] = "Selected month revenue", "=_xlfn.XLOOKUP(Assumptions!$C$8,{\"Apr-27\",\"May-27\"},{1,2})*C5/12"

old = wb.create_sheet("Old")                  # hidden scratch tab nothing reads (M4, L1)
old["B2"] = "old working"
for r in range(4, 20):
    old.cell(r, 2, f"=Recovery!E{r}*1.07")
old.sheet_state = "hidden"
err = wb.create_sheet("Checks area")
err["A3"] = "=1/0"                               # error in column A (L2)
err["B2"] = "scratch"

dv = DataValidation(type="list", formula1='"Apr-27,May-27"')
assum.add_data_validation(dv); dv.add("C8")
wb.save(T / "raw.xlsx")

# let LibreOffice write cached values and real externalLink parts
shutil.copy(T / "raw.xlsx", T / "tmp.xlsx")
subprocess.run(["soffice", "--headless", "--convert-to", "xlsx", "--outdir", str(T / "lo"), str(T / "tmp.xlsx")],
               check=True, capture_output=True)
# give the external link a cached copy of the other file's values, as Excel would
sys.path.insert(0, str(Path(__file__).resolve().parents[1] / "plugins/excel-model-decoder/skills/excel-model-decoder/scripts"))
src = T / "lo" / "tmp.xlsx"
cache = ('<externalBook xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" r:id="rId1">'
         '<sheetNames><sheetName val="Payroll"/></sheetNames><sheetDataSet><sheetData sheetId="0">'
         + "".join(f'<row r="{r}"><cell r="F{r}"><v>{1000 + r}</v></cell></row>' for r in range(5, 15))
         + '</sheetData></sheetDataSet></externalBook>')
mid = T / "mid.xlsx"
with zipfile.ZipFile(src) as z, zipfile.ZipFile(mid, "w", zipfile.ZIP_DEFLATED) as o:
    for i in z.infolist():
        data = z.read(i.filename)
        if i.filename == "xl/externalLinks/externalLink1.xml":
            t = data.decode()
            t = re.sub(r"<externalBook.*</externalBook>", cache, t, flags=re.S)
            data = t.encode()
        o.writestr(i, data)
import recalc
recalc.recalc(mid, T / "mid2.xlsx")
# switch objects off (Ctrl+6) as in the BFY model (M10), and give XLOOKUP the result Excel would have saved
out = D / "Plan test.xlsx"
with zipfile.ZipFile(T / "mid2.xlsx") as z, zipfile.ZipFile(out, "w", zipfile.ZIP_DEFLATED) as o:
    for i in z.infolist():
        data = z.read(i.filename)
        if i.filename == "xl/workbook.xml":
            t = data.decode()
            t = re.sub(r'showObjects="[a-z]+"', 'showObjects="none"', t) if "showObjects=" in t else \
                re.sub(r"<workbookPr", '<workbookPr showObjects="none"', t, count=1)
            data = t.encode()
        if i.filename.startswith("xl/worksheets/"):
            t = data.decode()
            t = re.sub(r"_xlfn\.xlookup", "_xlfn.XLOOKUP", t)
            t = re.sub(r'<c r="C9"([^>]*?) t="e">(<f[^>]*>_xlfn\.XLOOKUP[^<]*</f>)<v>[^<]*</v>', r'<c r="C9"\1>\2<v>75000</v>', t)
            data = t.encode()
        o.writestr(i, data)
print(out)
