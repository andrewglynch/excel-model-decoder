"""Structural checks on a decoded .xlsx: content types, relationships, element order,
sorted rows and cells, exactly one selected tab. Usage: python tests/check_package.py <file.xlsx> ..."""
import sys, zipfile, re
from lxml import etree
from pathlib import Path as _P
sys.path.insert(0, str(_P(__file__).resolve().parents[1] / "plugins/excel-model-decoder/skills/excel-model-decoder/scripts"))
from package import WS_ORDER
from pathlib import PurePosixPath
def check(path):
    z=zipfile.ZipFile(path); names=set(z.namelist()); errs=[]
    ct=etree.fromstring(z.read("[Content_Types].xml"))
    defaults={d.get("Extension").lower() for d in ct if d.tag.endswith("Default")}
    overrides={o.get("PartName").lstrip("/") for o in ct if o.tag.endswith("Override")}
    for o in overrides:
        if o not in names: errs.append(f"override for missing part {o}")
    for n in names:
        if n.endswith("/") : continue
        ext=n.rsplit(".",1)[-1].lower()
        if n not in overrides and ext not in defaults: errs.append(f"no content type: {n}")
        if n.endswith(".rels"):
            base=PurePosixPath(n).parent.parent
            for r in etree.fromstring(z.read(n)):
                if r.get("TargetMode")=="External": continue
                t=r.get("Target")
                p=t.lstrip("/") if t.startswith("/") else str(base/ t)
                parts=[]
                for s in p.split("/"):
                    if s=="..": parts.pop()
                    elif s not in (".",""): parts.append(s)
                if "/".join(parts) not in names: errs.append(f"{n}: broken target {t}")
        if re.match(r"xl/worksheets/sheet\d+\.xml$",n):
            ws=etree.fromstring(z.read(n)); last=-1
            for ch in ws:
                ln=etree.QName(ch).localname
                i=WS_ORDER.index(ln)
                if i<last: errs.append(f"{n}: {ln} out of order")
                last=i
            rows=[int(r.get("r")) for r in ws.iter("{*}row")]
            if rows!=sorted(rows) or len(rows)!=len(set(rows)): errs.append(f"{n}: rows unsorted/duplicated")
            for r in ws.iter("{*}row"):
                cols=[c.get("r") for c in r]
                def ci(x):
                    s=re.match(r"[A-Z]+",x).group(); v=0
                    for ch in s: v=v*26+ord(ch)-64
                    return v
                if [ci(c) for c in cols]!=sorted(ci(c) for c in cols): errs.append(f"{n}: cells unsorted in row {r.get('r')}")
    wb=etree.fromstring(z.read("xl/workbook.xml"))
    sel=0
    for n in names:
        if re.match(r"xl/worksheets/sheet\d+\.xml$",n):
            sel+=len(etree.fromstring(z.read(n)).xpath("//*[local-name()='sheetView'][@tabSelected='1']"))
    if sel!=1: errs.append(f"{sel} tabs selected")
    print(path, "OK" if not errs else errs)
for p in sys.argv[1:]: check(p)
