"""
Low-level helpers for editing an unzipped .xlsx package in place.

Shared by apply.py and fix.py. Everything works on the extracted folder, so
nothing in the workbook is touched except what a helper is asked to change:
charts, images, comments and the rest survive.
"""
import re
from pathlib import Path, PurePosixPath

from lxml import etree

NS = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
RNS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
PNS = "http://schemas.openxmlformats.org/package/2006/relationships"
CTNS = "http://schemas.openxmlformats.org/package/2006/content-types"
N = "{%s}" % NS
REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/"

# Tabs this skill adds, by base name and the title it writes in B2. Used to find
# and remove them when a decoded workbook is decoded again.
DECODER_TABS = {"Legend": "Legend", "Model map": "Model map",
                "Change log": "Model conventions change log", "Suggested fixes": "Suggested fixes"}
NOTE_AUTHOR = "Model decoder"

# CT_Worksheet child order: elements must appear in this order or Excel repairs the file
WS_ORDER = ["sheetPr", "dimension", "sheetViews", "sheetFormatPr", "cols", "sheetData", "sheetCalcPr",
            "sheetProtection", "protectedRanges", "scenarios", "autoFilter", "sortState", "dataConsolidate",
            "customSheetViews", "mergeCells", "phoneticPr", "conditionalFormatting", "dataValidations",
            "hyperlinks", "printOptions", "pageMargins", "pageSetup", "headerFooter", "rowBreaks", "colBreaks",
            "customProperties", "cellWatches", "ignoredErrors", "smartTags", "drawing", "legacyDrawing",
            "legacyDrawingHF", "drawingHF", "picture", "oleObjects", "controls", "webPublishItems",
            "tableParts", "extLst"]


def parse(p):
    return etree.parse(str(p), etree.XMLParser(remove_blank_text=False, huge_tree=True))


def write(tree, p):
    tree.write(str(p), xml_declaration=True, encoding="UTF-8", standalone=True)


def insert_ws_child(ws, el):
    """Insert a child into a <worksheet> at its schema position."""
    name = etree.QName(el).localname
    rank = WS_ORDER.index(name)
    for i, ch in enumerate(ws):
        ln = etree.QName(ch).localname if isinstance(ch.tag, str) else None
        if ln in WS_ORDER and WS_ORDER.index(ln) > rank:
            ch.addprevious(el)
            return el
    ws.append(el)
    return el


def quote_sheet(name):
    return name if re.fullmatch(r"[A-Za-z_][A-Za-z0-9_.]*", name) else "'" + name.replace("'", "''") + "'"


# ---- parts and relationships -------------------------------------------------
def rels_path(root, part):
    p = PurePosixPath(part)
    return Path(root) / p.parent / "_rels" / (p.name + ".rels")


def read_rels(root, part):
    rp = rels_path(root, part)
    if rp.exists():
        return parse(rp)
    rp.parent.mkdir(parents=True, exist_ok=True)
    return etree.ElementTree(etree.Element("{%s}Relationships" % PNS, nsmap={None: PNS}))


def add_rel(root, part, rtype, target):
    """Add a relationship from part (e.g. 'xl/worksheets/sheet3.xml'); returns its rId."""
    t = read_rels(root, part)
    ids = {r.get("Id") for r in t.getroot()}
    k = 1
    while f"rId{k}" in ids:
        k += 1
    etree.SubElement(t.getroot(), "{%s}Relationship" % PNS, Id=f"rId{k}", Type=REL + rtype, Target=target)
    write(t, rels_path(root, part))
    return f"rId{k}"


def rel_targets(root, part, rtype=None):
    """[(rId, type suffix, absolute part path)] for a part's relationships."""
    rp = rels_path(root, part)
    if not rp.exists():
        return []
    out = []
    for r in parse(rp).getroot():
        if r.get("TargetMode") == "External":
            continue
        typ = r.get("Type").rsplit("/", 1)[-1]
        if rtype and typ != rtype:
            continue
        tgt = r.get("Target")
        if tgt.startswith("/"):
            abs_ = tgt.lstrip("/")
        else:
            abs_ = str(PurePosixPath(part).parent / tgt)
            parts = []
            for seg in abs_.split("/"):
                if seg == "..":
                    parts.pop()
                elif seg != ".":
                    parts.append(seg)
            abs_ = "/".join(parts)
        out.append((r.get("Id"), typ, abs_))
    return out


def new_part(root, folder, stem, ext):
    """Next free part name such as xl/drawings/drawing3.xml."""
    d = Path(root) / folder
    d.mkdir(parents=True, exist_ok=True)
    n = 1
    while (d / f"{stem}{n}.{ext}").exists():
        n += 1
    return f"{folder}/{stem}{n}.{ext}"


def content_default(root, ext, ctype):
    p = Path(root) / "[Content_Types].xml"
    t = parse(p)
    if not any(d.get("Extension", "").lower() == ext for d in t.getroot() if etree.QName(d).localname == "Default"):
        el = etree.Element("{%s}Default" % CTNS, Extension=ext, ContentType=ctype)
        t.getroot().insert(0, el)
        write(t, p)


def content_override(root, part, ctype=None, remove=False):
    p = Path(root) / "[Content_Types].xml"
    t = parse(p)
    for o in list(t.getroot()):
        if o.get("PartName") == "/" + part:
            t.getroot().remove(o)
    if not remove:
        etree.SubElement(t.getroot(), "{%s}Override" % CTNS, PartName="/" + part, ContentType=ctype)
    write(t, p)


# ---- sheets --------------------------------------------------------------------
def sheet_list(root):
    """[(name, part, state, sheet element)] in tab order."""
    wb = parse(Path(root) / "xl/workbook.xml")
    rmap = {rid: p for rid, _, p in rel_targets(root, "xl/workbook.xml")}
    out = []
    for s in wb.getroot().find(N + "sheets"):
        out.append((s.get("name"), rmap.get(s.get("{%s}id" % RNS)), s.get("state", "visible"), s))
    return out


def sheet_part(root, name):
    for n, p, _, _ in sheet_list(root):
        if n == name:
            return p
    raise KeyError(name)


def cell_text(root, part, ref):
    """Text of one cell (inline or shared string), or None."""
    ws = parse(Path(root) / part).getroot()
    for c in ws.iter(N + "c"):
        if c.get("r") == ref:
            if c.get("t") == "inlineStr":
                return "".join(t.text or "" for t in c.iter(N + "t"))
            v = c.find(N + "v")
            if v is None:
                return None
            if c.get("t") == "s":
                sst = parse(Path(root) / "xl/sharedStrings.xml").getroot()
                si = sst.findall(N + "si")[int(v.text)]
                return "".join(t.text or "" for t in si.iter(N + "t"))
            return v.text
    return None


def decoder_tabs(root):
    """Names of tabs this skill added (matched on base name and the B2 title)."""
    out = []
    for name, part, _, _ in sheet_list(root):
        base = re.sub(r" \d+$", "", name)
        if base in DECODER_TABS and part and cell_text(root, part, "B2") == DECODER_TABS[base]:
            out.append(name)
    return out


def remove_sheet(root, name):
    """Delete a tab and the parts only it uses (its drawings, comments, notes)."""
    root = Path(root)
    wb_p = root / "xl/workbook.xml"
    wb = parse(wb_p)
    sheets = wb.getroot().find(N + "sheets")
    idx = next(i for i, s in enumerate(sheets) if s.get("name") == name)
    el = sheets[idx]
    rid = el.get("{%s}id" % RNS)
    part = {r: p for r, _, p in rel_targets(root, "xl/workbook.xml")}[rid]
    sheets.remove(el)
    dn = wb.getroot().find(N + "definedNames")
    if dn is not None:
        for d in list(dn):
            lsid = d.get("localSheetId")
            if lsid is None:
                continue
            if int(lsid) == idx:
                dn.remove(d)
            elif int(lsid) > idx:
                d.set("localSheetId", str(int(lsid) - 1))
        if not len(dn):
            wb.getroot().remove(dn)
    bv = wb.getroot().find(N + "bookViews")
    n_left = len(sheets)
    if bv is not None:
        for wv in bv:
            for att in ("activeTab", "firstSheet"):
                v = wv.get(att)
                if v is not None and int(v) > idx:
                    wv.set(att, str(int(v) - 1))
                elif v is not None and int(v) >= n_left:
                    wv.set(att, str(max(0, n_left - 1)))
    write(wb, wb_p)

    # workbook relationship and content type
    rp = rels_path(root, "xl/workbook.xml")
    rt = parse(rp)
    for r in list(rt.getroot()):
        if r.get("Id") == rid:
            rt.getroot().remove(r)
    write(rt, rp)
    content_override(root, part, remove=True)

    # parts used only by this sheet: drawings (and their images), comments, notes
    for _, typ, target in rel_targets(root, part):
        if typ in ("drawing", "comments", "vmlDrawing"):
            for _, t2, sub in rel_targets(root, target):
                if t2 == "image" and (root / sub).exists():
                    (root / sub).unlink()
            for p in (root / target, rels_path(root, target)):
                if p.exists():
                    p.unlink()
            content_override(root, target, remove=True)
    for p in (root / part, rels_path(root, part)):
        if p.exists():
            p.unlink()
    ensure_selected(root)


def ensure_selected(root):
    """Exactly one tab selected, matching activeTab (else Excel opens with grouped tabs)."""
    wb = parse(Path(root) / "xl/workbook.xml")
    bv = wb.getroot().find(N + "bookViews")
    active = int(bv[0].get("activeTab", "0")) if bv is not None and len(bv) else 0
    lst = sheet_list(root)
    if active >= len(lst) or lst[active][2] != "visible":
        active = next((i for i, s in enumerate(lst) if s[2] == "visible"), 0)
        if bv is not None and len(bv):
            bv[0].set("activeTab", str(active))
            write(wb, Path(root) / "xl/workbook.xml")
    for i, (_, part, _, _) in enumerate(lst):
        p = Path(root) / part
        t = parse(p)
        changed = False
        for sv in t.getroot().iter(N + "sheetView"):
            want = i == active
            if want and sv.get("tabSelected") != "1":
                sv.set("tabSelected", "1")
                changed = True
            elif not want and sv.get("tabSelected") is not None:
                del sv.attrib["tabSelected"]
                changed = True
        if changed:
            write(t, p)


# ---- hyperlinks and notes ---------------------------------------------------
def add_hyperlinks(ws, links):
    """links: [(cell ref, location such as 'Inputs'!C7, tooltip)] - links inside the workbook."""
    if not links:
        return
    hl = ws.find(N + "hyperlinks")
    if hl is None:
        hl = insert_ws_child(ws, etree.Element(N + "hyperlinks"))
    for ref, loc, tip in links:
        e = etree.SubElement(hl, N + "hyperlink", ref=ref, location=loc, display=tip)
        e.set("tooltip", f"Go to {tip}")


VML_HEAD = """<xml xmlns:v="urn:schemas-microsoft-com:vml" xmlns:o="urn:schemas-microsoft-com:office:office" \
xmlns:x="urn:schemas-microsoft-com:office:excel">
 <o:shapelayout v:ext="edit"><o:idmap v:ext="edit" data="{idmap}"/></o:shapelayout>
 <v:shapetype id="_x0000_t202" coordsize="21600,21600" o:spt="202" path="m,l,21600r21600,l21600,xe">
  <v:stroke joinstyle="miter"/><v:path gradientshapeok="t" o:connecttype="rect"/>
 </v:shapetype>
"""
VML_SHAPE = """ <v:shape id="_x0000_s{sid}" type="#_x0000_t202" style="position:absolute;margin-left:80pt;\
margin-top:2pt;width:{w}pt;height:{h}pt;z-index:{z};visibility:hidden" fillcolor="#ffffe1" o:insetmode="auto">
  <v:fill color2="#ffffe1"/><v:shadow on="t" color="black" obscured="t"/><v:path o:connecttype="none"/>
  <v:textbox style="mso-direction-alt:auto"><div style="text-align:left"></div></v:textbox>
  <x:ClientData ObjectType="Note"><x:MoveWithCells/><x:SizeWithCells/>
   <x:Anchor>{anchor}</x:Anchor><x:AutoFill>False</x:AutoFill>
   <x:Row>{row}</x:Row><x:Column>{col}</x:Column></x:ClientData>
 </v:shape>
"""


def has_notes(root, sheet_part_name):
    return bool(rel_targets(root, sheet_part_name, "comments"))


def _grid(ws):
    """(column width in px for a 1-based column, row height in px for a 1-based row) for a sheet."""
    fmt = ws.find(N + "sheetFormatPr")
    dcw = float(fmt.get("defaultColWidth") or (float(fmt.get("baseColWidth", 8)) + 0.71)) if fmt is not None else 8.43
    drh = float(fmt.get("defaultRowHeight", 15)) if fmt is not None else 15.0
    widths = {}
    cols = ws.find(N + "cols")
    for c in (cols if cols is not None else []):
        for i in range(int(c.get("min")), int(c.get("max")) + 1):
            widths[i] = float(c.get("width", dcw))
    heights = {int(r.get("r")): float(r.get("ht")) for r in ws.iter(N + "row") if r.get("ht")}
    return (lambda col: int(widths.get(col, dcw) * 7 + 5)), (lambda row: int(heights.get(row, drh) * 4 / 3))


NOTE_W = 300   # px: about 45 characters of 9pt Tahoma per line


def _note_box(ws, row, col, text):
    """VML anchor numbers for a note box beside (row, col) (0-based) big enough for the text."""
    colw, rowh = _grid(ws)
    lines = 1 + sum(max(1, -(-len(p) // 44)) for p in text.split("\n"))
    need_h = lines * 15 + 12
    c1 = col + 1                      # starts one column to the right, 15px in
    w, c2, off = 0, c1, 15
    while True:                       # walk right until the box is NOTE_W wide
        span = colw(c2 + 1) - (off if c2 == c1 else 0)
        if w + span >= NOTE_W:
            right_off = (NOTE_W - w) + (off if c2 == c1 else 0)
            break
        w += span
        c2 += 1
    r1 = max(0, row - 1)
    h, r2 = 0, r1
    while True:
        span = rowh(r2 + 1) - (4 if r2 == r1 else 0)
        if h + span >= need_h:
            bottom_off = need_h - h + (4 if r2 == r1 else 0)
            break
        h += span
        r2 += 1
    return c1, off, r1, 4, c2, int(right_off), r2, int(bottom_off), lines


def add_notes(root, sheet_part_name, notes, idmap):
    """notes: [(cell ref, text)]. Adds Excel notes (legacy comments) to a sheet with none yet."""
    from openpyxl.utils import column_index_from_string
    root = Path(root)
    ws_grid = parse(root / sheet_part_name).getroot()
    comments = new_part(root, "xl", "comments", "xml")
    vml = new_part(root, "xl/drawings", "vmlDrawing", "vml")
    cm = etree.Element(N + "comments", nsmap={None: NS})
    etree.SubElement(etree.SubElement(cm, N + "authors"), N + "author").text = NOTE_AUTHOR
    cl = etree.SubElement(cm, N + "commentList")
    shapes = []
    for i, (ref, text) in enumerate(notes):
        c = etree.SubElement(cl, N + "comment", ref=ref, authorId="0")
        tx = etree.SubElement(c, N + "text")
        for bold, piece in ((True, NOTE_AUTHOR + ":"), (False, "\n" + text)):
            r = etree.SubElement(tx, N + "r")
            rpr = etree.SubElement(r, N + "rPr")
            if bold:
                etree.SubElement(rpr, N + "b")
            etree.SubElement(rpr, N + "sz", val="9")
            etree.SubElement(rpr, N + "rFont", val="Tahoma")
            t = etree.SubElement(r, N + "t")
            t.text = piece
            t.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
        col = column_index_from_string(re.match(r"[A-Z]+", ref).group()) - 1
        row = int(re.search(r"\d+", ref).group()) - 1
        c1, o1, r1, o2, c2, o3, r2, o4, lines = _note_box(ws_grid, row, col, text)
        shapes.append(VML_SHAPE.format(sid=idmap * 1024 + 1 + i, w=int(NOTE_W * 0.75), h=lines * 12 + 9,
                                       z=i + 1, anchor=f"{c1}, {o1}, {r1}, {o2}, {c2}, {o3}, {r2}, {o4}",
                                       row=row, col=col))
    etree.ElementTree(cm).write(str(root / comments), xml_declaration=True, encoding="UTF-8", standalone=True)
    (root / vml).write_text(VML_HEAD.format(idmap=idmap) + "".join(shapes) + "</xml>\n", encoding="utf-8")
    content_override(root, comments, "application/vnd.openxmlformats-officedocument.spreadsheetml.comments+xml")
    content_default(root, "vml", "application/vnd.openxmlformats-officedocument.vmlDrawing")
    rel_dir = "../" if not comments.startswith("xl/worksheets") else ""
    add_rel(root, sheet_part_name, "comments", rel_dir + PurePosixPath(comments).name)
    vrid = add_rel(root, sheet_part_name, "vmlDrawing", "../drawings/" + PurePosixPath(vml).name)
    ws_p = root / sheet_part_name
    t = parse(ws_p)
    ld = etree.Element(N + "legacyDrawing")
    ld.set("{%s}id" % RNS, vrid)
    insert_ws_child(t.getroot(), ld)
    write(t, ws_p)


def remove_decoder_notes(root):
    """Remove notes this skill added (all authored by NOTE_AUTHOR); others are left alone."""
    root = Path(root)
    for _, part, _, _ in sheet_list(root):
        for rid, _, cpart in rel_targets(root, part, "comments"):
            cm = parse(root / cpart).getroot()
            authors = [a.text for a in cm.find(N + "authors")]
            if authors != [NOTE_AUTHOR]:
                continue
            ws_p = root / part
            t = parse(ws_p)
            ws = t.getroot()
            vml_rids = [r for r, typ, _ in rel_targets(root, part, "vmlDrawing")]
            for ld in ws.findall(N + "legacyDrawing"):
                ws.remove(ld)
            write(t, ws_p)
            rp = rels_path(root, part)
            rt = parse(rp)
            for r in list(rt.getroot()):
                if r.get("Id") == rid or r.get("Id") in vml_rids:
                    for _, _, tgt in [x for x in rel_targets(root, part) if x[0] == r.get("Id")]:
                        if (root / tgt).exists():
                            (root / tgt).unlink()
                        content_override(root, tgt, remove=True)
                    rt.getroot().remove(r)
            write(rt, rp)


def next_vml_idmap(root):
    """A shape id block not used by any existing VML drawing."""
    used = set()
    for p in (Path(root) / "xl/drawings").glob("*.vml") if (Path(root) / "xl/drawings").exists() else []:
        for m in re.finditer(r'data="([\d,]+)"', p.read_text(errors="ignore")):
            used |= {int(x) for x in m.group(1).split(",") if x}
    n = 1
    while n in used:
        n += 1
    return n


# ---- judgement files --------------------------------------------------------------
def load_analysis(path, types=None, overrides=None):
    """analysis.json with the judgement calls merged in.

    types: tab_types as a small JSON file {"Tab": "input", ...}; overrides: {"Tab!C7":
    "formula", ...}. Keeping these in their own small files saves loading and
    rewriting a large analysis.json by hand. Either can also be set inside
    analysis.json itself; the small files win.
    """
    import json
    a = json.load(open(path))
    if types:
        a["tab_types"].update(json.load(open(types)))
    if overrides:
        a.setdefault("overrides", {}).update(json.load(open(overrides)))
    return a


def effective_cat(a, sheet, coord):
    """A cell's category after any override."""
    d = a["sheets"][sheet]["cells"].get(coord)
    o = a.get("overrides", {})
    for key in (f"{sheet}!{coord}", f"{quote_sheet(sheet)}!{coord}"):
        if key in o:
            return o[key]
    return d["cat"] if d else None


def external_files(xlsx):
    """{"1": "Old Forecast.xlsx", ...}: what each [n] in a formula points at."""
    import zipfile
    from urllib.parse import unquote
    out = {}
    with zipfile.ZipFile(xlsx) as z:
        names = set(z.namelist())
        wb = etree.fromstring(z.read("xl/workbook.xml"))
        rels = etree.fromstring(z.read("xl/_rels/workbook.xml.rels"))
        rmap = {r.get("Id"): r.get("Target") for r in rels}
        refs = wb.find(N + "externalReferences")
        for i, er in enumerate(refs if refs is not None else [], start=1):
            tgt = rmap.get(er.get("{%s}id" % RNS), "")
            part = tgt.lstrip("/") if tgt.startswith("/") else "xl/" + tgt
            rp = str(PurePosixPath(part).parent / "_rels" / (PurePosixPath(part).name + ".rels"))
            name = f"external file {i}"
            if rp in names:
                for r in etree.fromstring(z.read(rp)):
                    if r.get("Type", "").endswith("externalLinkPath"):
                        name = unquote(r.get("Target").replace("\\", "/").rsplit("/", 1)[-1])
            out[str(i)] = name
    return out


# ---- the flow map as native shapes ---------------------------------------------------
def add_shapes(root, sheet_part_name, ws, lay, x0_px, y0_px):
    """Draw diagram.layout() on a sheet as Excel shapes, top-left at (x0_px, y0_px).
    Boxes for tabs are links to the tab (hover shows the tooltip). ws is the parsed <worksheet>."""
    root = Path(root)
    XDR = "http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing"
    A = "http://schemas.openxmlformats.org/drawingml/2006/main"
    x = lambda t: "{%s}%s" % (XDR, t)  # noqa: E731
    a = lambda t: "{%s}%s" % (A, t)    # noqa: E731
    E = 9525                                                  # EMU per pixel
    drawing = new_part(root, "xl/drawings", "drawing", "xml")
    wsdr = etree.Element(x("wsDr"), nsmap={"xdr": XDR, "a": A, "r": RNS})
    ids = iter(range(2, 100000))

    def anchor(px, py, w, h):
        an = etree.SubElement(wsdr, x("absoluteAnchor"))
        etree.SubElement(an, x("pos"), x=str(int((x0_px + px) * E)), y=str(int((y0_px + py) * E)))
        etree.SubElement(an, x("ext"), cx=str(max(1, int(w * E))), cy=str(max(1, int(h * E))))
        return an

    def shape(an, name, link=None, tip=None):
        sp = etree.SubElement(an, x("sp"), macro="", textlink="")
        nv = etree.SubElement(sp, x("nvSpPr"))
        c = etree.SubElement(nv, x("cNvPr"), id=str(next(ids)), name=name)
        if link:
            rid = add_rel(root, drawing, "hyperlink", "#" + quote_sheet(link) + "!A1")
            # in-workbook link on a shape: Excel stores it as an "external" target starting with #
            _mark_external(root, drawing, rid)
            h = etree.SubElement(c, a("hlinkClick"))
            h.set("{%s}id" % RNS, rid)
            if tip:
                h.set("tooltip", tip)
        elif tip:
            c.set("descr", tip)
        etree.SubElement(nv, x("cNvSpPr"))
        return sp

    def line_props(sppr, colour, w_pt, dash, arrow=False, fill=None):
        if fill:
            etree.SubElement(etree.SubElement(sppr, a("solidFill")), a("srgbClr"), val=fill)
        else:
            etree.SubElement(sppr, a("noFill"))
        ln = etree.SubElement(sppr, a("ln"), w=str(int(w_pt * 12700)))
        if colour:
            etree.SubElement(etree.SubElement(ln, a("solidFill")), a("srgbClr"), val=colour)
            if dash:
                etree.SubElement(ln, a("prstDash"), val="dash")
        else:
            etree.SubElement(ln, a("noFill"))
        if arrow:
            etree.SubElement(ln, a("tailEnd"), type="triangle", w="med", len="med")

    def text(sp, paras, anchor_="ctr", algn="ctr"):
        tb = etree.SubElement(sp, x("txBody"))
        etree.SubElement(tb, a("bodyPr"), wrap="square", lIns="45720", tIns="18288", rIns="45720", bIns="18288",
                         anchor=anchor_, rtlCol="0")
        etree.SubElement(tb, a("lstStyle"))
        for t, size, bold, colour in paras:
            p = etree.SubElement(tb, a("p"))
            etree.SubElement(p, a("pPr"), algn=algn)
            r = etree.SubElement(p, a("r"))
            rp = etree.SubElement(r, a("rPr"), lang="en-GB", sz=str(size * 100), b="1" if bold else "0")
            etree.SubElement(etree.SubElement(rp, a("solidFill")), a("srgbClr"), val=colour)
            etree.SubElement(rp, a("latin"), typeface="+mn-lt")    # the workbook's own body font
            etree.SubElement(r, a("t")).text = t

    def xfrm(sppr, w, h):
        xf = etree.SubElement(sppr, a("xfrm"))
        etree.SubElement(xf, a("off"), x="0", y="0")
        etree.SubElement(xf, a("ext"), cx=str(max(1, int(w * E))), cy=str(max(1, int(h * E))))

    # lines first, so boxes sit on top
    for i, ln in enumerate(lay["lines"]):
        xs, ys = [p[0] for p in ln["pts"]], [p[1] for p in ln["pts"]]
        bx, by = min(xs), min(ys)
        w, h = max(xs) - bx, max(ys) - by
        an = anchor(bx, by, w, h)
        sp = shape(an, f"Link {i + 1}")
        sppr = etree.SubElement(sp, x("spPr"))
        xfrm(sppr, w, h)
        cg = etree.SubElement(sppr, a("custGeom"))
        for tag in ("avLst", "gdLst", "ahLst", "cxnLst"):
            etree.SubElement(cg, a(tag))
        etree.SubElement(cg, a("rect"), l="0", t="0", r="r", b="b")
        pl = etree.SubElement(cg, a("pathLst"))
        path = etree.SubElement(pl, a("path"), w=str(max(1, int(w * E))), h=str(max(1, int(h * E))), fill="none")
        for j, (px, py) in enumerate(ln["pts"]):
            step = etree.SubElement(path, a("moveTo" if j == 0 else "lnTo"))
            etree.SubElement(step, a("pt"), x=str(int((px - bx) * E)), y=str(int((py - by) * E)))
        line_props(sppr, "7F7F7F", ln["w"], ln["dash"], arrow=True)
        etree.SubElement(an, x("clientData"))

    from diagram import BOX_W, BOX_H
    for b in lay["boxes"]:
        an = anchor(b["x"], b["y"], BOX_W, BOX_H)
        sp = shape(an, b["name"], b["link"], b["tip"])
        sppr = etree.SubElement(sp, x("spPr"))
        xfrm(sppr, BOX_W, BOX_H)
        etree.SubElement(etree.SubElement(sppr, a("prstGeom"), prst="rect"), a("avLst"))
        line_props(sppr, "595959", 1.0, b["dash"], fill=b["fill"])
        col = "FFFFFF" if b["white"] else "000000"
        text(sp, [(b["name"], 10, True, col), (b["sub"], 8, False, col)])
        etree.SubElement(an, x("clientData"))

    for hx, hy, label in lay["heads"]:
        an = anchor(hx, hy, BOX_W, 20)
        sp = shape(an, label)
        sppr = etree.SubElement(sp, x("spPr"))
        xfrm(sppr, BOX_W, 20)
        etree.SubElement(etree.SubElement(sppr, a("prstGeom"), prst="rect"), a("avLst"))
        line_props(sppr, None, 0, False)
        text(sp, [(label, 9, True, "595959")], anchor_="b", algn="l")
        etree.SubElement(an, x("clientData"))

    etree.ElementTree(wsdr).write(str(root / drawing), xml_declaration=True, encoding="UTF-8", standalone=True)
    content_override(root, drawing, "application/vnd.openxmlformats-officedocument.drawing+xml")
    rid = add_rel(root, sheet_part_name, "drawing", "../drawings/" + PurePosixPath(drawing).name)
    d = etree.Element(N + "drawing")
    d.set("{%s}id" % RNS, rid)
    insert_ws_child(ws, d)


def _mark_external(root, part, rid):
    t = read_rels(root, part)
    for r in t.getroot():
        if r.get("Id") == rid:
            r.set("TargetMode", "External")
    write(t, rels_path(root, part))


def show_objects(root):
    """Switch off Excel's per-workbook 'hide all objects' setting (Ctrl+6). Returns True if it was on."""
    p = Path(root) / "xl/workbook.xml"
    t = parse(p)
    pr = t.getroot().find(N + "workbookPr")
    if pr is not None and pr.get("showObjects") in ("none", "placeholders"):
        del pr.attrib["showObjects"]
        write(t, p)
        return True
    return False


def external_cache(xlsx):
    """{"1": {"file": name, "sheets": {tab: {"A1": value, ...}}}}: the values Excel saved for
    each linked file, keyed by the [n] that formulas use. Values are floats or text."""
    import zipfile
    from urllib.parse import unquote
    out = {}
    with zipfile.ZipFile(xlsx) as z:
        names = set(z.namelist())
        wb = etree.fromstring(z.read("xl/workbook.xml"))
        rels = etree.fromstring(z.read("xl/_rels/workbook.xml.rels"))
        rmap = {r.get("Id"): r.get("Target") for r in rels}
        refs = wb.find(N + "externalReferences")
        for i, er in enumerate(refs if refs is not None else [], start=1):
            tgt = rmap.get(er.get("{%s}id" % RNS), "")
            part = tgt.lstrip("/") if tgt.startswith("/") else "xl/" + tgt
            if part not in names:
                continue
            x = etree.fromstring(z.read(part))
            sheets = [s.get("val") for s in x.iter(N + "sheetName")]
            data = {}
            for sd in x.iter(N + "sheetData"):
                k = int(sd.get("sheetId"))
                if k >= len(sheets):
                    continue
                cells = {}
                for c in sd.iter(N + "cell"):
                    v = c.find(N + "v")
                    if v is None or v.text is None:
                        continue
                    try:
                        cells[c.get("r")] = float(v.text) if c.get("t") not in ("s", "str", "e") else v.text
                    except ValueError:
                        cells[c.get("r")] = v.text
                data[sheets[k]] = cells
            rp = str(PurePosixPath(part).parent / "_rels" / (PurePosixPath(part).name + ".rels"))
            fname, path = f"external file {i}", ""
            if rp in names:
                for r in etree.fromstring(z.read(rp)):
                    if r.get("Type", "").endswith("externalLinkPath"):
                        path = unquote(r.get("Target"))
                        fname = path.replace("\\", "/").rsplit("/", 1)[-1]
            out[str(i)] = {"file": fname, "path": path, "sheets": data}
    return out


def layout_match(cache_cells, ws_values):
    """How well another file's cached copy of a tab lines up with this file's tab.
    Returns (cells compared, cells matching at the same address, best row shift, matches at
    that shift). Text and non-zero numbers are compared; zeros and blanks prove nothing."""
    import re as _re
    from openpyxl.utils import column_index_from_string
    pts = []
    for ref, v in cache_cells.items():
        if v in (0, 0.0, "", None):
            continue
        m = _re.match(r"([A-Z]+)(\d+)", ref)
        pts.append((int(m.group(2)), column_index_from_string(m.group(1)), v))
    if not pts:
        return 0, 0, 0, 0

    def same(a, b):
        if isinstance(a, float):
            return isinstance(b, (int, float)) and not isinstance(b, bool) and abs(b - a) <= max(1e-6, abs(a) * 1e-6)
        return isinstance(b, str) and b.strip() == str(a).strip()

    def score(off):
        return sum(1 for r, c, v in pts if r + off >= 1 and same(v, ws_values(r + off, c)))
    here = score(0)
    best, best_off = here, 0
    if here < 0.8 * len(pts):
        for off in range(-200, 201):
            if off:
                k = score(off)
                if k > best:
                    best, best_off = k, off
    return len(pts), here, best_off, best
