#!/usr/bin/env python3
"""Writes spreadsheet-editor-ooxml-kitchen-sink-test.xlsx, standard library only.

Every formula cell is written together with a value computed here in Python, so a reader or a
calculation engine can be checked against the cached values. Same bytes on every run.

Usage: python3 generate-xlsx.py [output.xlsx]
"""
import datetime as dt
import itertools
import math
import re
import statistics as st
import struct
import sys
import uuid
import zipfile
import zlib
from xml.sax.saxutils import escape

OUT = "spreadsheet-editor-ooxml-kitchen-sink-test.xlsx"
GENERATOR = "kitchen-sink test generator"
STAMP = "2026-01-02T10:00:00Z"

NS = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
PKG = "http://schemas.openxmlformats.org/package/2006"
A = "http://schemas.openxmlformats.org/drawingml/2006/main"
XDR = "http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing"
C = "http://schemas.openxmlformats.org/drawingml/2006/chart"
MC = "http://schemas.openxmlformats.org/markup-compatibility/2006"
X14 = "http://schemas.microsoft.com/office/spreadsheetml/2009/9/main"
XM = "http://schemas.microsoft.com/office/excel/2006/main"
HEAD = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
CT_SML = "application/vnd.openxmlformats-officedocument.spreadsheetml."
CT_DML = "application/vnd.openxmlformats-officedocument."


def guid(name):
    return "{" + str(uuid.uuid5(uuid.NAMESPACE_URL, "https://example.org/kitchen-sink/" + name)).upper() + "}"


def q(s):
    return escape(str(s), {'"': "&quot;", "\n": "&#10;"})


def att(**kw):
    """Attributes in the order given; None is skipped, a trailing underscore is dropped."""
    out = ""
    for k, v in kw.items():
        if v is None:
            continue
        if isinstance(v, bool):
            v = int(v)
        out += f' {k.rstrip("_").replace("__", ":")}="{q(v)}"'
    return out


def xstr(s):
    """Text content of an ST_Xstring: control characters and look-alikes become _xHHHH_."""
    s = re.sub(r"_(?=x[0-9A-Fa-f]{4}_)", "_x005F_", s)
    s = re.sub(r"[\x00-\x08\x0b\x0c\x0e-\x1f\r]", lambda m: f"_x{ord(m[0]):04X}_", s)
    keep = ' xml:space="preserve"' if s != s.strip() or "\n" in s or "\t" in s or "  " in s else ""
    return f"<t{keep}>{escape(s)}</t>"


def col(n):
    s = ""
    while n:
        n, r = divmod(n - 1, 26)
        s = chr(65 + r) + s
    return s


def rc(a1):
    m = re.fullmatch(r"\$?([A-Z]+)\$?(\d+)", a1)
    n = 0
    for ch in m[1]:
        n = n * 26 + ord(ch) - 64
    return int(m[2]), n


def a1(r, c):
    return f"{col(c)}{r}"


def cells(ref):
    a, _, b = ref.partition(":")
    (r1, c1), (r2, c2) = rc(a), rc(b or a)
    return [(r, c) for r in range(r1, r2 + 1) for c in range(c1, c2 + 1)]


# ---------------------------------------------------------------- package

FILES, TYPES, RELS = {}, {}, {}


def part(name, data, ctype=None):
    assert name not in FILES, name
    FILES[name] = data if isinstance(data, bytes) else (HEAD + data).encode()
    if ctype:
        TYPES[name] = ctype


def rel(src, kind, target, external=False):
    """Adds a relationship and returns its id. kind may be a full URI."""
    lst = RELS.setdefault(src, [])
    kind = kind if "://" in kind else R + "/" + kind
    entry = (kind, target, external)
    if entry not in lst:
        lst.append(entry)
    return f"rId{lst.index(entry) + 1}"


def write(path):
    for src, lst in RELS.items():
        d, _, f = src.rpartition("/")
        xml = f'<Relationships xmlns="{PKG}/relationships">'
        for i, (kind, target, ext) in enumerate(lst, 1):
            xml += (f'<Relationship Id="rId{i}" Type="{kind}" Target="{q(target)}"'
                    + (' TargetMode="External"' if ext else "") + "/>")
        part((d + "/" if d else "") + "_rels/" + f + ".rels", xml + "</Relationships>")
    ct = f'<Types xmlns="{PKG}/content-types">'
    for ext, t in (("png", "image/png"), ("svg", "image/svg+xml"), ("xml", "application/xml"),
                   ("rels", "application/vnd.openxmlformats-package.relationships+xml"),
                   ("vml", CT_DML + "vmlDrawing")):
        ct += f'<Default Extension="{ext}" ContentType="{t}"/>'
    for name in sorted(TYPES):
        ct += f'<Override PartName="/{name}" ContentType="{TYPES[name]}"/>'
    names = ["[Content_Types].xml", "_rels/.rels"] + sorted(n for n in FILES if n != "_rels/.rels")
    FILES["[Content_Types].xml"] = (HEAD + ct + "</Types>").encode()
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED, compresslevel=9) as z:
        for n in names:
            info = zipfile.ZipInfo(n, (2026, 1, 2, 10, 0, 0))
            info.compress_type = zipfile.ZIP_DEFLATED
            info.create_system = 0
            z.writestr(info, FILES[n], compresslevel=9)


# ---------------------------------------------------------------- styles


def color(c, tag="color"):
    """'1F4E79' is rgb, 4 is a theme index, (4, 0.4) a theme index with a tint, 'auto', 'i12' indexed."""
    if c == "auto":
        return f'<{tag} auto="1"/>'
    if isinstance(c, tuple):
        return f'<{tag} theme="{c[0]}" tint="{c[1]}"/>'
    if isinstance(c, int):
        return f'<{tag} theme="{c}"/>'
    if c.startswith("i"):
        return f'<{tag} indexed="{c[1:]}"/>'
    return f'<{tag} rgb="FF{c}"/>'


def font(name="Calibri", sz=11, c=1, b=0, i=0, strike=0, outline=0, shadow=0, u=None, va=None, scheme=None,
         tag="font", family=2, charset=None):
    x = "<b/>" * b + "<i/>" * i + "<strike/>" * strike + "<outline/>" * outline + "<shadow/>" * shadow
    if u:
        x += "<u/>" if u == "single" else f'<u val="{u}"/>'
    if va:
        x += f'<vertAlign val="{va}"/>'
    x += f'<sz val="{sz}"/>{color(c)}<{"rFont" if tag == "rPr" else "name"} val="{name}"/><family val="{family}"/>'
    if charset is not None:
        x += f'<charset val="{charset}"/>'
    if scheme:
        x += f'<scheme val="{scheme}"/>'
    return f"<{tag}>{x}</{tag}>"


def solid(c):
    return f'<fill><patternFill patternType="solid">{color(c, "fgColor")}<bgColor indexed="64"/></patternFill></fill>'


def pattern(p, fg, bg):
    return f'<fill><patternFill patternType="{p}">{color(fg, "fgColor")}{color(bg, "bgColor")}</patternFill></fill>'


def gradient(stops, **kw):
    x = "".join(f'<stop position="{p}">{color(c)}</stop>' for p, c in stops)
    return f"<fill><gradientFill{att(**kw)}>{x}</gradientFill></fill>"


def border(all_=None, c="auto", diag=None, up=0, down=0, **sides):
    x = ""
    for side in ("left", "right", "top", "bottom"):
        s = sides.get(side, all_)
        s, sc = s if isinstance(s, tuple) else (s, c)
        x += f'<{side} style="{s}">{color(sc)}</{side}>' if s else f"<{side}/>"
    x += f'<diagonal style="{diag}">{color(c)}</diagonal>' if diag else "<diagonal/>"
    return f'<border{att(diagonalUp=up or None, diagonalDown=down or None)}>{x}</border>'


class Styles:
    def __init__(self):
        self.fonts, self.fills, self.borders = [], [], []
        self.numfmts, self.xfs, self.cellxfs, self.named, self.dxfs = [], [], [], [], []
        self.pick(self.fonts, font(scheme="minor"))
        self.pick(self.fills, '<fill><patternFill patternType="none"/></fill>')
        self.pick(self.fills, '<fill><patternFill patternType="gray125"/></fill>')
        self.pick(self.borders, border())
        self.style("Normal", 0)
        self.xf()

    @staticmethod
    def pick(lst, item):
        if item not in lst:
            lst.append(item)
        return lst.index(item)

    def _xf(self, f, fill, b, num, align, prot, xfid=None):
        n = num if isinstance(num, int) else 164 + self.pick(self.numfmts, num)
        fi, fl, bo = (self.pick(self.fonts, f) if f else 0, self.pick(self.fills, fill) if fill else 0,
                      self.pick(self.borders, b) if b else 0)
        x = f'<xf numFmtId="{n}" fontId="{fi}" fillId="{fl}" borderId="{bo}"'
        if xfid is not None:
            x += f' xfId="{xfid}"'
        x += att(applyNumberFormat=1 if n else None, applyFont=1 if f else None, applyFill=1 if fill else None,
                 applyBorder=1 if b else None, applyAlignment=1 if align else None,
                 applyProtection=1 if prot else None)
        inner = (f"<alignment{att(**align)}/>" if align else "") + (f"<protection{att(**prot)}/>" if prot else "")
        return x + (f">{inner}</xf>" if inner else "/>")

    def style(self, name, builtin=None, f=None, fill=None, b=None, num=0, align=None, prot=None, **kw):
        """Named cell style; returns the xf index of a cell that uses it unchanged."""
        self.cellxfs.append(self._xf(f, fill, b, num, align, prot))
        xid = len(self.cellxfs) - 1
        self.named.append(f"<cellStyle{att(name=name, xfId=xid, builtinId=builtin, **kw)}/>")
        return self.xf(f, fill, b, num, align, prot, xid)

    def xf(self, f=None, fill=None, b=None, num=0, align=None, prot=None, style=0):
        return self.pick(self.xfs, self._xf(f, fill, b, num, align, prot, style))

    def dxf(self, x):
        return self.pick(self.dxfs, f"<dxf>{x}</dxf>")

    def xml(self, tables=""):
        def lst(tag, items):
            return f'<{tag} count="{len(items)}">{"".join(items)}</{tag}>'
        nf = [f'<numFmt numFmtId="{164 + i}" formatCode="{q(n)}"/>' for i, n in enumerate(self.numfmts)]
        return (f'<styleSheet xmlns="{NS}">' + lst("numFmts", nf) + lst("fonts", self.fonts)
                + lst("fills", self.fills) + lst("borders", self.borders) + lst("cellStyleXfs", self.cellxfs)
                + lst("cellXfs", self.xfs) + lst("cellStyles", self.named) + lst("dxfs", self.dxfs) + tables
                + '<colors><mruColors><color rgb="FF0B6E69"/><color rgb="FFC8553D"/></mruColors></colors></styleSheet>')


S = Styles()

# ---------------------------------------------------------------- shared strings and cell values

SST, SST_COUNT = {}, itertools.count()


class Err(str):
    """An error value such as #N/A."""


class Inline(str):
    """Stored as an inline string instead of in the shared string table."""


class Rich(str):
    """The XML inside <si>, built by rich()."""


def rich(*runs, tail=""):
    x = ""
    for run in runs:
        text, kw = run if isinstance(run, tuple) else (run, None)
        x += f"<r>{font(tag='rPr', **kw) if kw is not None else ''}{xstr(text)}</r>"
    return Rich(x + tail)


def sst(xml):
    next(SST_COUNT)
    return SST.setdefault(xml, len(SST))


FUTURE = """ACOT AGGREGATE ARABIC BASE BINOM.DIST BITAND BITLSHIFT BITOR BITXOR BITRSHIFT CEILING.MATH CHISQ.DIST.RT
CHOOSECOLS COMBINA CONCAT COT COVARIANCE.P COVARIANCE.S CSC DAYS DECIMAL ENCODEURL ERF.PRECISE EXPON.DIST F.DIST.RT FLOOR.MATH
FORECAST.LINEAR FORMULATEXT GAMMA GAUSS HSTACK HYPGEOM.DIST IFNA IFS ISFORMULA ISOWEEKNUM LAMBDA LET LOGNORM.DIST MAXIFS
MINIFS MODE.SNGL MUNIT NORM.DIST NORM.INV NORM.S.DIST NORM.S.INV NUMBERVALUE PDURATION PERCENTILE.EXC PERCENTILE.INC
PERCENTRANK.INC PERMUTATIONA PHI POISSON.DIST QUARTILE.INC RANK.AVG RANK.EQ RRI SEC SEQUENCE SHEET SHEETS SORTBY STDEV.P
STDEV.S SWITCH T.DIST TAKE TEXTAFTER TEXTBEFORE TEXTJOIN UNICHAR UNICODE UNIQUE VAR.P VAR.S VSTACK WEIBULL.DIST XLOOKUP
XOR ANCHORARRAY""".split()


def fx(f):
    """Formula as Excel stores it: functions newer than ECMA-376 get the prefix listed in MS-XLSX 2.2.2."""
    def sub(m):
        n = m[1]
        if n in ("SORT", "FILTER"):
            return "_xlfn._xlws." + n + "("
        return ("_xlfn." if n in FUTURE else "") + n + "("
    bits = re.split(r'("[^"]*")', f)
    return "".join(b if b.startswith('"') else re.sub(r"(?<![\w.])([A-Z][A-Z0-9.]*)\(", sub, b) for b in bits)


# ---------------------------------------------------------------- sheets

SHEETS, NAMES = [], []
TITLE = S.style("Title", 15, f=font("Cambria", 18, 3, b=1, scheme="major", family=1))
GREY = S.xf(f=font("Calibri", 9, "7F7F7F", i=1), align=dict(vertical="top", wrapText=1))
HDR = S.xf(f=font("Calibri", 11, 0, b=1), fill=solid(4), b=border("thin", 4), align=dict(vertical="center", wrapText=1))
SUB = S.xf(f=font("Calibri", 12, 4, b=1), b=border(bottom=("medium", (4, 0.4))))
NOTE = S.xf(f=font("Calibri", 10, "595959", i=1), align=dict(horizontal="left", indent=1))
WRAP = S.xf(align=dict(vertical="top", wrapText=1))
MONO = S.xf(f=font("Courier New", 10, 1, family=3), num=49, align=dict(horizontal="left", indent=1))
TOP = S.xf(align=dict(vertical="top"))
BOLD = S.xf(f=font("Calibri", 11, 1, b=1))


class Sheet:
    def __init__(self, name, title=None, covers=(), widths=(), span=None, state=None, tab=None, kind="worksheet"):
        self.name, self.title, self.covers, self.state, self.tab = name, title, list(covers), state, tab
        self.kind = kind
        SHEETS.append(self)
        self.n = len(SHEETS)
        self.path = f"xl/{kind}s/sheet{self.n}.xml"
        self.cells, self.rows, self.cols, self.merges = {}, {}, {}, []
        self.cf, self.dv, self.links, self.tables, self.ext = [], [], [], [], []
        self.view, self.view_inner, self.sheetpr, self.sheetpr_attr, self.fmt = {}, "", "", "", ""
        self.x = {}  # raw elements by name, see ORDER
        self.fit = True
        self.priority = itertools.count(1)
        self.drawing = None
        self.vml_shapes, self.comments, self.threads = [], [], []
        for i, w in enumerate(widths, 1):
            self.cols[i] = dict(width=w, customWidth=1)
        if title:
            self.set("A1", title, TITLE)
            self.rows[1] = dict(ht=27, customHeight=1)
            text = "Covers: " + ", ".join(covers)
            last = span or max(len(widths), 1)
            total = sum(widths[:last]) + 9 * max(0, last - len(widths))
            self.set("A2", text, GREY)
            if last > 1:
                self.merges.append(f"A2:{col(last)}2")
            self.rows[2] = dict(ht=13 * math.ceil(len(text) / (total * 1.1)) + 3, customHeight=1)

    @property
    def q(self):
        return "'" + self.name + "'"

    def set(self, cell, value=None, s=0, f=None, **ft):
        """f is the formula; ft are attributes of <f> (t, ref, si...); dyn=1 marks a dynamic array."""
        self.cells[rc(cell)] = (value, s, f, ft)

    def row(self, ref, values, s=0):
        r, c = rc(ref)
        for i, v in enumerate(values):
            if v is not None:
                self.set(a1(r, c + i), v, s[i] if isinstance(s, (list, tuple)) else s)

    def table(self, ref, rows, s=0):
        r, c = rc(ref)
        for i, row in enumerate(rows):
            self.row(a1(r + i, c), row, s)

    def array(self, ref, rows, f, s=0, dyn=False):
        """An array formula: the formula sits in the first cell, the others hold only values."""
        r, c = rc(ref)
        end = a1(r + len(rows) - 1, c + len(rows[0]) - 1)
        self.table(ref, rows, s)
        self.set(ref, rows[0][0], s, f, t="array", ref=f"{ref}:{end}" if end != ref else ref, dyn=dyn)

    def value(self, r, c):
        return self.cells.get((r, c), (None,))[0]

    def rng(self, ref):
        """(absolute reference with sheet name, values): charts read their caches from here."""
        a, _, b = ref.partition(":")
        absref = ":".join("${}${}".format(*re.match(r"([A-Z]+)(\d+)", x).groups()) for x in (a, b) if x)
        return f"{self.q}!{absref}", [self.value(*p) for p in cells(ref)]

    def cell_xml(self, r, c):
        v, s, f, ft = self.cells[(r, c)]
        ft = dict(ft)
        at = att(r=a1(r, c), s=s or None)
        if ft.pop("dyn", False):
            at += ' cm="1"'
        fxml = ""
        if f is not None:
            fxml = f"<f{att(**ft)}>{escape(fx(f))}</f>" if f else f"<f{att(**ft)}/>"
        if v is None:
            return f"<c{at}>{fxml}</c>" if fxml else f"<c{at}/>"
        if isinstance(v, bool):
            return f'<c{at} t="b">{fxml}<v>{int(v)}</v></c>'
        if isinstance(v, Err):
            return f'<c{at} t="e">{fxml}<v>{v}</v></c>'
        if isinstance(v, (int, float)):
            v = int(v) if isinstance(v, float) and v.is_integer() and abs(v) < 1e15 else v
            return f"<c{at}>{fxml}<v>{repr(v).upper()}</v></c>"
        if f is not None:
            return f'<c{at} t="str">{fxml}{xstr(v).replace("<t", "<v", 1).replace("</t>", "</v>")}</c>'
        if isinstance(v, Inline):
            return f'<c{at} t="inlineStr"><is>{xstr(v)}</is></c>'
        return f'<c{at} t="s"><v>{sst(v if isinstance(v, Rich) else xstr(v))}</v></c>'

    ORDER = """sheetCalcPr sheetProtection protectedRanges scenarios autoFilter sortState dataConsolidate mergeCells
    phoneticPr conditionalFormatting dataValidations hyperlinks printOptions pageMargins pageSetup headerFooter rowBreaks
    colBreaks cellWatches ignoredErrors drawing legacyDrawing legacyDrawingHF picture tableParts extLst""".split()

    def rel(self, kind, target, external=False):
        return rel(self.path, kind, target, external)

    def add_cf(self, sqref, rule, inner="", **kw):
        kw = dict(type=rule, priority=next(self.priority), **kw)
        self.cf.append(f'<conditionalFormatting sqref="{sqref}"><cfRule{att(**kw)}>{inner}</cfRule>'
                       "</conditionalFormatting>")

    def add_dv(self, sqref, f1=None, f2=None, **kw):
        inner = (f"<formula1>{escape(f1)}</formula1>" if f1 else "") + (f"<formula2>{escape(f2)}</formula2>" if f2 else "")
        self.dv.append(f"<dataValidation{att(**kw, sqref=sqref)}>{inner}</dataValidation>")

    def link(self, ref, url=None, location=None, tooltip=None, display=None):
        rid = self.rel("hyperlink", url, True) if url else None
        self.links.append(f"<hyperlink{att(ref=ref, r__id=rid, location=location, tooltip=tooltip, display=display)}/>")

    def finish(self):
        if self.kind == "chartsheet":
            return self.finish_chartsheet()
        x = self.x
        if self.merges:
            x["mergeCells"] = f'<mergeCells count="{len(self.merges)}">' + "".join(
                f'<mergeCell ref="{m}"/>' for m in self.merges) + "</mergeCells>"
        x["conditionalFormatting"] = "".join(self.cf)
        if self.dv:
            x["dataValidations"] = f'<dataValidations count="{len(self.dv)}">{"".join(self.dv)}</dataValidations>'
        if self.links:
            x["hyperlinks"] = f'<hyperlinks>{"".join(self.links)}</hyperlinks>'
        x.setdefault("pageMargins", '<pageMargins left="0.5" right="0.5" top="0.6" bottom="0.6" header="0.3" footer="0.3"/>')
        if self.fit:
            # sheets with charts or shapes go on one page so that no drawing is cut in two
            x.setdefault("pageSetup", '<pageSetup paperSize="9"%s orientation="portrait"/>' % ("" if self.drawing else ' fitToHeight="0"'))
            x.setdefault("headerFooter", "<headerFooter><oddFooter>&amp;L&amp;A&amp;RPage &amp;P of &amp;N</oddFooter></headerFooter>")
        if self.drawing:
            x["drawing"] = f'<drawing r:id="{self.drawing.finish(self)}"/>'
        if self.vml_shapes or self.comments:
            finish_vml(self)
        if self.tables:
            ids = [self.rel("table", f"../tables/table{n}.xml") for n in self.tables]
            x["tableParts"] = f'<tableParts count="{len(ids)}">' + "".join(f'<tablePart r:id="{i}"/>' for i in ids) + "</tableParts>"
        if self.ext:
            x["extLst"] = "<extLst>" + "".join(self.ext) + "</extLst>"
        assert not set(x) - set(self.ORDER), set(x) - set(self.ORDER)

        rows = {}
        for r, c in sorted(self.cells):
            rows.setdefault(r, []).append(c)
        data = ""
        for r in sorted(set(rows) | set(self.rows)):
            data += f'<row r="{r}"{att(**self.rows.get(r, {}))}>' + "".join(self.cell_xml(r, c) for c in rows.get(r, [])) + "</row>"
        rmax, cmax = max(r for r, _ in self.cells), max(c for _, c in self.cells)
        xml = f'<worksheet xmlns="{NS}" xmlns:r="{R}">'
        pr = (color(self.tab, "tabColor") if self.tab is not None else "") + self.sheetpr
        if self.fit:
            pr += '<pageSetUpPr fitToPage="1"/>'
        xml += f"<sheetPr{self.sheetpr_attr}>{pr}</sheetPr>" if pr else ""
        xml += f'<dimension ref="A1:{a1(rmax, cmax)}"/>'
        xml += f'<sheetViews><sheetView{att(**self.view)} workbookViewId="0">{self.view_inner}</sheetView></sheetViews>'
        xml += f'<sheetFormatPr defaultRowHeight="15"{self.fmt}/>'
        if self.cols:
            xml += "<cols>" + "".join(f"<col{att(min=i, max=i, **d)}/>" for i, d in sorted(self.cols.items())) + "</cols>"
        xml += f"<sheetData>{data}</sheetData>" + "".join(x.get(k, "") for k in self.ORDER) + "</worksheet>"
        part(self.path, xml, CT_SML + "worksheet+xml")

    def finish_chartsheet(self):
        rid = self.drawing.finish(self)
        part(self.path, f'<chartsheet xmlns="{NS}" xmlns:r="{R}"><sheetPr>{color(self.tab, "tabColor")}</sheetPr>'
             '<sheetViews><sheetView zoomScale="80" workbookViewId="0" zoomToFit="1"/></sheetViews>'
             '<pageMargins left="0.5" right="0.5" top="0.6" bottom="0.6" header="0.3" footer="0.3"/>'
             '<pageSetup paperSize="9" orientation="landscape"/>'
             "<headerFooter><oddFooter>&amp;C&amp;A</oddFooter></headerFooter>"
             f'<drawing r:id="{rid}"/></chartsheet>', CT_SML + "chartsheet+xml")


# ---------------------------------------------------------------- drawings

DRAWINGS, CHARTS, VMLS = itertools.count(1), itertools.count(1), itertools.count(1)
EMU = 9525  # per pixel


class Drawing:
    def __init__(self, sheet):
        self.n = next(DRAWINGS)
        self.path = f"xl/drawings/drawing{self.n}.xml"
        self.anchors, self.ids = [], itertools.count(2)
        sheet.drawing = self

    def rel(self, *a, **kw):
        return rel(self.path, *a, **kw)

    def two(self, frm, to, obj, edit=None, offs=(0, 0, 0, 0), client=""):
        (r1, c1), (r2, c2) = rc(frm), rc(to)
        def mark(tag, c, r, x, y):
            return (f"<xdr:{tag}><xdr:col>{c - 1}</xdr:col><xdr:colOff>{x * EMU}</xdr:colOff><xdr:row>{r - 1}</xdr:row>"
                    f"<xdr:rowOff>{y * EMU}</xdr:rowOff></xdr:{tag}>")
        self.anchors.append(f"<xdr:twoCellAnchor{att(editAs=edit)}>" + mark("from", c1, r1, *offs[:2])
                            + mark("to", c2, r2, *offs[2:]) + obj + f"<xdr:clientData{client}/></xdr:twoCellAnchor>")

    def one(self, frm, w, h, obj):
        r, c = rc(frm)
        self.anchors.append(f"<xdr:oneCellAnchor><xdr:from><xdr:col>{c - 1}</xdr:col><xdr:colOff>0</xdr:colOff>"
                            f"<xdr:row>{r - 1}</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from>"
                            f'<xdr:ext cx="{w * EMU}" cy="{h * EMU}"/>{obj}<xdr:clientData/></xdr:oneCellAnchor>')

    def absolute(self, x, y, w, h, obj):
        self.anchors.append(f'<xdr:absoluteAnchor><xdr:pos x="{x * EMU}" y="{y * EMU}"/><xdr:ext cx="{w * EMU}" cy="{h * EMU}"/>'
                            f"{obj}<xdr:clientData/></xdr:absoluteAnchor>")

    def nv(self, name, descr=None, link=None, tip=None, hidden=None):
        inner = f'<a:hlinkClick xmlns:r="{R}" r:id="{link}"{att(tooltip=tip)}/>' if link else ""
        return f'<xdr:cNvPr id="{next(self.ids)}"{att(name=name, descr=descr, hidden=hidden)}>{inner}</xdr:cNvPr>'

    def chart(self, xml, descr):
        n = next(CHARTS)
        if "PICREL" in xml:
            xml = xml.replace("PICREL", rel(f"xl/charts/chart{n}.xml", "image", "../media/tile.png"))
        part(f"xl/charts/chart{n}.xml", xml, CT_DML + "drawingml.chart+xml")
        rid = self.rel("chart", f"../charts/chart{n}.xml")
        return (f'<xdr:graphicFrame macro=""><xdr:nvGraphicFramePr>{self.nv(f"Chart {n}", descr)}<xdr:cNvGraphicFramePr/>'
                '</xdr:nvGraphicFramePr><xdr:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/></xdr:xfrm>'
                f'<a:graphic><a:graphicData uri="{C}"><c:chart xmlns:c="{C}" xmlns:r="{R}" r:id="{rid}"/>'
                "</a:graphicData></a:graphic></xdr:graphicFrame>")

    def finish(self, sheet):
        part(self.path, f'<xdr:wsDr xmlns:xdr="{XDR}" xmlns:a="{A}">{"".join(self.anchors)}</xdr:wsDr>', CT_DML + "drawing+xml")
        return sheet.rel("drawing", f"../drawings/drawing{self.n}.xml")


def srgb(c, inner=""):
    if isinstance(c, int):
        c, inner = "accent" + str(c), inner
        return f'<a:schemeClr val="{c}">{inner}</a:schemeClr>' if inner else f'<a:schemeClr val="{c}"/>'
    if c in ("tx1", "bg1", "tx2", "bg2"):
        return f'<a:schemeClr val="{c}">{inner}</a:schemeClr>' if inner else f'<a:schemeClr val="{c}"/>'
    return f'<a:srgbClr val="{c}">{inner}</a:srgbClr>' if inner else f'<a:srgbClr val="{c}"/>'


def dfill(c, inner=""):
    return f"<a:solidFill>{srgb(c, inner)}</a:solidFill>"


def dline(c=None, w=1, dash=None, inner="", **kw):
    if c is None:
        return "<a:ln><a:noFill/></a:ln>"
    return f'<a:ln w="{int(w * 12700)}"{att(**kw)}>{dfill(c)}' + (f'<a:prstDash val="{dash}"/>' if dash else "") + inner + "</a:ln>"


def png(w, h, pixel):
    """An RGBA PNG; pixel(x, y) returns four bytes."""
    raw = b"".join(b"\0" + b"".join(bytes(pixel(x, y)) for x in range(w)) for y in range(h))
    def chunk(t, d):
        return struct.pack(">I", len(d)) + t + d + struct.pack(">I", zlib.crc32(t + d))
    return (b"\x89PNG\r\n\x1a\n" + chunk(b"IHDR", struct.pack(">IIBBBBB", w, h, 8, 6, 0, 0, 0))
            + chunk(b"IDAT", zlib.compress(raw, 9)) + chunk(b"IEND", b""))


# ---------------------------------------------------------------- VML: comments, form controls, header pictures

VML_HEAD = ('<xml xmlns:v="urn:schemas-microsoft-com:vml" xmlns:o="urn:schemas-microsoft-com:office:office" '
            'xmlns:x="urn:schemas-microsoft-com:office:excel">')
NOTE_TYPE = ('<v:shapetype id="_x0000_t202" coordsize="21600,21600" o:spt="202" path="m,l,21600r21600,l21600,xe">'
             '<v:stroke joinstyle="miter"/><v:path gradientshapeok="t" o:connecttype="rect"/></v:shapetype>')
CONTROL_TYPE = ('<v:shapetype id="_x0000_t201" coordsize="21600,21600" o:spt="201" path="m,l,21600r21600,l21600,xe">'
                '<v:stroke joinstyle="miter"/><v:path shadowok="f" o:extrusionok="f" strokeok="f" fillok="f" o:connecttype="rect"/>'
                '<o:lock v:ext="edit" shapetype="t"/></v:shapetype>')


def finish_vml(sheet):
    n = next(VMLS)
    ids = itertools.count(n * 1024 + 1)
    x = VML_HEAD + f'<o:shapelayout v:ext="edit"><o:idmap v:ext="edit" data="{n}"/></o:shapelayout>'
    x += (NOTE_TYPE if sheet.comments else "") + (CONTROL_TYPE if sheet.vml_shapes else "")
    for shape in sheet.vml_shapes:
        x += shape.replace("SHAPEID", f"_x0000_s{next(ids)}")
    if sheet.comments:
        authors = []
        clist = ""
        for ref, author, text, kw in sheet.comments:
            if author not in authors:
                authors.append(author)
            r, c = rc(ref)
            w, h = kw.get("size", (2, 4))
            vis = kw.get("visible")
            x += (f'<v:shape id="_x0000_s{next(ids)}" type="#_x0000_t202" style="position:absolute;margin-left:60pt;margin-top:2pt;'
                  f'width:108pt;height:60pt;z-index:1;visibility:{"visible" if vis else "hidden"}" '
                  f'fillcolor="{kw.get("fill", "#ffffe1")}" o:insetmode="auto"><v:fill color2="{kw.get("fill", "#ffffe1")}"/>'
                  '<v:shadow on="t" color="black" obscured="t"/><v:path o:connecttype="none"/>'
                  '<v:textbox style="mso-direction-alt:auto"><div style="text-align:left"></div></v:textbox>'
                  f'<x:ClientData ObjectType="Note"><x:MoveWithCells/><x:SizeWithCells/><x:Anchor>{c}, 15, {max(r - 2, 0)}, 10, '
                  f"{c + w}, 15, {max(r - 2, 0) + h}, 4</x:Anchor><x:AutoFill>False</x:AutoFill>"
                  f'<x:Row>{r - 1}</x:Row><x:Column>{c - 1}</x:Column>{"<x:Visible/>" if vis else ""}</x:ClientData></v:shape>')
            uid = f' xr:uid="{kw["uid"]}"' if "uid" in kw else ""
            clist += (f'<comment ref="{ref}" authorId="{authors.index(author)}" shapeId="0"{uid}><text>'
                      f"{text if isinstance(text, Rich) else xstr(text)}</text></comment>")
        part(f"xl/comments{n}.xml", f'<comments xmlns="{NS}" xmlns:mc="{MC}" mc:Ignorable="xr" '
             'xmlns:xr="http://schemas.microsoft.com/office/spreadsheetml/2014/revision"><authors>'
             + "".join(f"<author>{q(a)}</author>" for a in authors)
             + f"</authors><commentList>{clist}</commentList></comments>", CT_SML + "comments+xml")
        sheet.rel("comments", f"../comments{n}.xml")
    if sheet.threads:
        part(f"xl/threadedComments/threadedComment{n}.xml",
             '<ThreadedComments xmlns="http://schemas.microsoft.com/office/spreadsheetml/2018/threadedcomments" '
             f'xmlns:x="{NS}">' + "".join(sheet.threads) + "</ThreadedComments>", "application/vnd.ms-excel.threadedcomments+xml")
        sheet.rel("http://schemas.microsoft.com/office/2017/10/relationships/threadedComment",
                  f"../threadedComments/threadedComment{n}.xml")
    part(f"xl/drawings/vmlDrawing{n}.vml", (x + "</xml>").encode())
    sheet.x["legacyDrawing"] = f'<legacyDrawing r:id="{sheet.rel("vmlDrawing", f"../drawings/vmlDrawing{n}.vml")}"/>'


# ---------------------------------------------------------------- dates


def serial(y, m=1, d=1, hh=0, mm=0, ss=0):
    """1900 date system, right from 1 March 1900 on."""
    t = dt.datetime(y, m, d, hh, mm, ss) - dt.datetime(1899, 12, 30)
    return t.days + t.seconds / 86400 if t.seconds else t.days


# ================================================================ sheets

overview = Sheet("Overview", "OOXML kitchen-sink test: Spreadsheet Editor",
                 ["sheet links", "hyperlink cell style", "a feature count per sheet", "a cross-sheet sum"],
                 [6, 30, 12, 14, 80], tab=4)

# ---------------------------------------------------------------- value types
v = Sheet("Values", "Value types", [
    "shared strings", "inline strings", "rich text runs", "phonetic text", "booleans", "seven error values", "integers", "decimals",
    "very large and very small numbers", "negative numbers", "numbers stored as text", "leading, trailing and double spaces", "tabs", "line breaks",
    "escaped control characters", "characters outside the basic plane", "right-to-left and combining text", "a long string", "an empty string",
    "blank formatted cells"], [34, 46, 60], tab=(4, 0.4))
v.row("A4", ["Kind", "Value", "What a reader should see"], HDR)
long_text = " ".join(f"word{i}" for i in range(1, 401))
rows = [
    ("Shared string", "Plain text", "Plain text"),
    ("Shared string, used twice", "Plain text", "Same shared string index as the row above"),
    ("Inline string", Inline("Inline text"), "Stored in the cell with t=inlineStr"),
    ("Rich text", rich(("Bold ", dict(b=1)), ("italic ", dict(i=1)), ("red ", dict(c="C8553D")), ("large", dict(sz=16)), (" sub", dict(va="subscript")),
                       (" sup", dict(va="superscript")), (" Courier", dict(name="Courier New", family=3, u="single"))), "Seven runs with their own fonts"),
    ("Rich text, first run plain", rich("Plain start, ", ("struck out", dict(strike=1)), " and plain end"), "First and last run have no properties"),
    ("Phonetic text", rich("\u6771\u4eac", tail='<rPh sb="0" eb="2"><t>\u30c8\u30a6\u30ad\u30e7\u30a6</t></rPh><phoneticPr fontId="0"/>'), "Two characters with a phonetic guide"),
    ("Boolean true", True, "TRUE"), ("Boolean false", False, "FALSE"),
    *[(f"Error constant {i}", Err(e), t) for i, (e, t) in enumerate((
        ("#NULL!", "Error 1"), ("#DIV/0!", "Error 2"), ("#VALUE!", "Error 3"), ("#REF!", "Error 4"), ("#NAME?", "Error 5"), ("#NUM!", "Error 6"),
        ("#N/A", "Error 7")), 1)],
    ("Integer", 42, "42"), ("Zero", 0, "0"), ("Negative integer", -42, "-42"), ("Decimal", 0.1, "0.1"), ("Binary fraction", 1 / 3, "0.333333333, 17 digits in the file"),
    ("Fifteen digits", 123456789012345, "1.23457E+14 in a narrow General cell"), ("Largest typed number", 9.99999999999999e307, "1E+308"),
    ("Smallest normal number", 2.2250738585072014e-308, "2.2251E-308"), ("Largest exact integer", 9007199254740992, "2 to the power of 53, 9.0072E+15"),
    ("Number stored as text", "00123", "00123, left aligned, with an ignored-error entry"), ("Text that looks like a formula", "=1+1", "=1+1 as text"),
    ("Quote prefix", "'quoted", "Starts with one apostrophe that belongs to the text"),
    ("Leading and trailing spaces", "  two before, three after   ", "Needs xml:space=preserve"), ("Double space inside", "one  two", "Both spaces stay"),
    ("Tab inside", "left\tright", "One tab character"), ("Line breaks", "line 1\nline 2\nline 3", "Three lines"),
    ("Escaped carriage return", "before\rafter", "Stored as _x000D_"), ("Text that looks like an escape", "_x0041_", "The seven characters _x0041_, not the letter A"),
    ("XML characters", "<a & \"b\" 'c'>", "All five special characters"), ("Outside the basic plane", "\U0001F373 \U0001D11E \U00020BB7", "Pan, clef and a CJK character"),
    ("Joined emoji", "\U0001F469\u200d\U0001F373", "One person cooking, three code points"), ("Combining marks", "e\u0301 a\u0308 n\u0303", "e acute, a umlaut, n tilde"),
    ("Hebrew and Arabic", "\u05e9\u05dc\u05d5\u05dd \u0645\u0631\u062d\u0628\u0627", "Right-to-left words"), ("Other scripts", "\u0395\u03bb\u03bb\u03b7\u03bd\u03b9\u03ba\u03ac \u0420\u0443\u0441\u0441\u043a\u0438\u0439 \u65e5\u672c\u8a9e \ud55c\uad6d\uc5b4 \u0e44\u0e17\u0e22", "Greek, Russian, Japanese, Korean, Thai"),
    ("No-break space and dash", "10\u00a0km, non\u2011breaking", "U+00A0 and U+2011"), ("Long string", long_text, "400 words, 3091 characters, cut off on screen"),
    ("Empty string", "", "A string cell with no characters"), ("Blank formatted cell", None, "No value, only a fill"),
]
v.table("A5", [r[:1] for r in rows])
for i, (label, val, note) in enumerate(rows, 5):
    style = S.xf(align=dict(wrapText=1)) if label in ("Line breaks",) else MONO if label == "Number stored as text" else 0
    if label == "Text that looks like a formula":
        style = S.pick(S.xfs, S.xfs[MONO].replace(' xfId="0"', ' xfId="0" quotePrefix="1"'))
    v.set(f"B{i}", val, S.xf(fill=solid((7, 0.6))) if val is None else style)
    v.set(f"C{i}", note, NOTE)
    if label == "Number stored as text":
        v.x["ignoredErrors"] = f'<ignoredErrors><ignoredError sqref="B{i}" numberStoredAsText="1"/></ignoredErrors>'
    if label == "Line breaks":
        v.rows[i] = dict(ht=46, customHeight=1)
    if label == "Rich text":
        v.rows[i] = dict(ht=22, customHeight=1)
    if label == "Long string":
        v.set(f"C{i}", f"400 words, {len(long_text)} characters, cut off by the next cell", NOTE)

# ---------------------------------------------------------------- number formats
D = serial(2026, 3, 15, 14, 5, 9)
n = Sheet("Number formats", "Number formats", [
    "built-in formats 0 to 49", "thousands and decimals", "percent", "scientific and engineering", "fractions", "currency", "accounting", "one to four sections",
    "conditions", "named and indexed colours", "literal text", "text placeholder", "scaling by thousands", "padding with ? and _", "fill character", "leading zeros", "masks",
    "elapsed time", "fractional seconds", "month and weekday names", "locale codes", "hidden values"], [12, 20, 48, 26, 26], tab=(4, 0.4))
n.row("A4", ["Format id", "General", "Format code", "Formatted", "Expected (en-US)"], HDR)
builtin = [
    (0, 1234.5678, "General", "1234.5678"), (1, 1234.5678, "0", "1235"), (2, 1234.5678, "0.00", "1234.57"), (3, 1234.5678, "#,##0", "1,235"), (4, 1234.5678, "#,##0.00", "1,234.57"),
    (9, 0.256, "0%", "26%"), (10, 0.256, "0.00%", "25.60%"), (11, 1234.5678, "0.00E+00", "1.23E+03"), (12, 1.75, "# ?/?", "1 3/4"), (13, 3.140625, "# ??/??", "3  9/64"),
    (14, D, "mm-dd-yy (short date of the system)", "3/15/2026"), (15, D, "d-mmm-yy", "15-Mar-26"), (16, D, "d-mmm", "15-Mar"), (17, D, "mmm-yy", "Mar-26"),
    (18, D, "h:mm AM/PM", "2:05 PM"), (19, D, "h:mm:ss AM/PM", "2:05:09 PM"), (20, D, "h:mm", "14:05"), (21, D, "h:mm:ss", "14:05:09"), (22, D, "m/d/yy h:mm (system)", "3/15/2026 14:05"),
    (37, -1234.5, "#,##0 ;(#,##0)", "(1,235)"), (38, -1234.5, "#,##0 ;[Red](#,##0)", "(1,235)"), (39, -1234.5, "#,##0.00;(#,##0.00)", "(1,234.50)"),
    (40, -1234.5, "#,##0.00;[Red](#,##0.00)", "(1,234.50)"), (41, -1234.5, "accounting, no decimals", "(1,235), padded"), (42, -1234.5, "accounting, currency, no decimals", "$ (1,235), padded"),
    (43, -1234.5, "accounting", "(1,234.50), padded"), (44, -1234.5, "accounting, currency", "$ (1,234.50), padded"), (45, D, "mm:ss", "05:09"), (46, 1.5, "[h]:mm:ss", "36:00:00"), (47, D, "mmss.0 (system)", "05:09.0"),
    (48, 1234.5678, "##0.0E+0", "1.2E+3"), (49, 1234.5, "@", "1234.5")]
custom = [
    (1234.5, "0.00;[Red]-0.00;\"zero\";\"text: \"@", "1234.50"), (-1234.5, "0.00;[Red]-0.00;\"zero\";\"text: \"@", "-1234.50"),
    (0, "0.00;[Red]-0.00;\"zero\";\"text: \"@", "zero"), ("abc", "0.00;[Red]-0.00;\"zero\";\"text: \"@", "text: abc"),
    (-5, "0.0;(0.0)", "(5.0)"), (50, "[<100]\"low \"0;[>=1000]\"high \"0;\"mid \"0", "low 50"), (500, "[<100]\"low \"0;[>=1000]\"high \"0;\"mid \"0", "mid 500"),
    (5000, "[<100]\"low \"0;[>=1000]\"high \"0;\"mid \"0", "high 5000"), (7.5, "[Blue]0.0", "7.5"), (7.5, "[Color10]0.0", "7.5"), (7.5, "[Magenta][>5]0.0;[Cyan]0.0", "7.5"),
    (12345, "0.0,\"k\"", "12.3k"), (12345678, "0.00,,\"M\"", "12.35M"), (42, "00000", "00042"), (123456789, "000-00-0000", "123-45-6789"), (7, "\"Order #\"0", "Order #7"),
    (0.625, "# ?/8", "5/8"), (2.5, "# ?/2", "2 1/2"), (1.5, "0.###", "1.5"), (2, "0.###", "2."), (3.7, "??0.0??", "3.7"), (0, "#", ""), (0.5, "#.00", ".50"),
    (1234.5, "\"$\"#,##0.00", "$1,234.50"), (1234.5, "#,##0.00\\ [$\u20ac-1]", "1,234.50 \u20ac"), (1234.5, "[$\u00a3-809]#,##0.00", "\u00a31,234.50"), (1234.5, "[$CHF]\\ #,##0", "CHF 1,235"),
    (-1234.5, "_(\"$\"* #,##0.00_);_(\"$\"* \\(#,##0.00\\);_(\"$\"* \"-\"??_);_(@_)", "$ (1,234.50), padded to the cell width"),
    (21.5, "0.0\\ \"\u00b0C\"", "21.5 \u00b0C"), (5, "0*-", "5 followed by dashes up to the cell edge"), (5, ";;;", ""), (5, "\"always this\"", "always this"), (0.0000123, "0.00E-00", "1.23E-05"), (123456, "##0.00E+0", "123.46E+3"),
    (1.5, "[h]:mm", "36:00"), (1.5, "[m]", "2160"), (0.001, "[s].00", "86.40"), (D + 0.123 / 86400, "h:mm:ss.000", "14:05:09.123"), (D, "yyyy-mm-dd\"T\"hh:mm:ss", "2026-03-15T14:05:09"),
    (D, "dddd, d mmmm yyyy", "Sunday, 15 March 2026"), (D, "ddd dd mmm", "Sun 15 Mar"), (D, "mmmmm", "M"), (D, "yy", "26"), (D, "h \"hours\" m \"minutes\"", "14 hours 5 minutes"), (D, "h:mm A/P", "2:05 P"),
    (D, "[$-407]dddd, d. mmmm yyyy", "Sonntag, 15. M\u00e4rz 2026"), (D, "[$-40C]d mmmm yyyy", "15 mars 2026"), ("abc", "@\" (suffix)\"", "abc (suffix)")]
r = 5
for num, val, code, want in builtin + [(None, *x) for x in custom]:
    n.set(f"A{r}", num if num is not None else "custom")
    n.set(f"B{r}", val)
    n.set(f"C{r}", code, MONO)
    n.set(f"D{r}", val, S.xf(num=num if num is not None else code, b=border("hair", (0, -0.35))))
    n.set(f"E{r}", want, MONO)
    r += 1

# ---------------------------------------------------------------- dates
d = Sheet("Dates and times", "Dates and times", [
    "1900 date system", "serial 0", "the nonexistent 29 February 1900", "last supported date", "times as fractions", "midnight and noon", "durations over 24 hours",
    "leap years", "date arithmetic", "weekday differences"], [38, 18, 26, 18, 44], tab=(4, 0.4))
d.row("A4", ["Case", "Serial", "As date", "Weekday", "Note"], HDR)
DATE = S.xf(num="yyyy-mm-dd")
STAMPF = S.xf(num="yyyy-mm-dd hh:mm:ss")
for i, (label, ser, note) in enumerate([
    ("Serial 0", 0, "1900-01-00 in Excel"), ("First day", 1, "1900-01-01"), ("Before the gap", 59, "1900-02-28"), ("Nonexistent leap day", 60, "1900-02-29, kept for compatibility"),
    ("After the gap", 61, "1900-03-01, right from here on"), ("Year 2000 leap day", serial(2000, 2, 29), "2000-02-29"), ("Unix epoch", serial(1970), "1970-01-01"),
    ("2026 day", serial(2026, 3, 15), "2026-03-15"), ("Last day", 2958465, "9999-12-31")], 5):
    d.set(f"A{i}", label), d.set(f"B{i}", ser), d.set(f"C{i}", ser, DATE), d.set(f"D{i}", ser, S.xf(num="dddd")), d.set(f"E{i}", note, NOTE)
d.row("A15", ["Time", "Fraction", "As time", "Duration", "Note"], HDR)
for i, (label, f, val, note) in enumerate([
    ("Midnight", "TIME(0,0,0)", 0, "0:00:00"), ("Noon", "TIME(12,0,0)", 0.5, "12:00:00"), ("One second", "TIME(0,0,1)", 1 / 86400, "0:00:01"),
    ("One second before midnight", "TIME(23,59,59)", 86399 / 86400, "23:59:59"), ("Thirty hours", "30/24", 1.25, "6:00:00 as time, 30:00:00 as duration")], 16):
    d.set(f"A{i}", label), d.set(f"B{i}", val, f=f), d.set(f"C{i}", val, S.xf(num=21), f=f"B{i}"), d.set(f"D{i}", val, S.xf(num=46), f=f"B{i}"), d.set(f"E{i}", note, NOTE)
d.row("A22", ["Arithmetic", "Serial", "As date", "Weekday", "Formula in words"], HDR)
for i, (label, f, val, note) in enumerate([
    ("Start", None, serial(2024, 1, 31), "A constant"), ("Plus 30 days", "B23+30", serial(2024, 3, 1), "2024 is a leap year"), ("One month later", "EDATE(B23,1)", serial(2024, 2, 29), "Clamped to the month end"),
    ("End of next quarter", "EOMONTH(B23,5)", serial(2024, 6, 30), "End of the month five months later"), ("First of the month", "DATE(YEAR(B23),MONTH(B23),1)", serial(2024, 1, 1), "Date built from parts"),
    ("Month 13 rolls over", "DATE(2024,13,1)", serial(2025, 1, 1), "January of the next year"), ("Day 0", "DATE(2024,3,0)", serial(2024, 2, 29), "Last day of the month before"),
    ("Date plus time", "DATE(2026,3,15)+TIME(14,5,9)", D, "15 March 2026, 14:05:09")], 23):
    d.set(f"A{i}", label), d.set(f"B{i}", val, f=f), d.set(f"C{i}", val, STAMPF if "time" in label else DATE, f=f"B{i}"), d.set(f"D{i}", val, S.xf(num="ddd"), f=f"B{i}"), d.set(f"E{i}", note, NOTE)

# ---------------------------------------------------------------- text formatting
t = Sheet("Text formatting", "Text formatting", [
    "bold, italic, strikethrough", "four underline styles", "superscript and subscript", "outline and shadow", "font sizes 6 to 28", "five font families", "theme, RGB, indexed and automatic colours",
    "font scheme", "character set", "several formats in one cell"], [34, 40, 34, 40], tab=(4, 0.4))
t.row("A4", ["Property", "Sample", "Property", "Sample"], HDR)
left = [("Bold", dict(b=1)), ("Italic", dict(i=1)), ("Bold italic", dict(b=1, i=1)), ("Strikethrough", dict(strike=1)), ("Single underline", dict(u="single")), ("Double underline", dict(u="double")),
        ("Accounting underline", dict(u="singleAccounting")), ("Double accounting underline", dict(u="doubleAccounting")), ("Superscript", dict(va="superscript")), ("Subscript", dict(va="subscript")),
        ("Outline", dict(outline=1)), ("Shadow", dict(shadow=1)), ("Minor theme font", dict(scheme="minor")), ("Major theme font", dict(name="Cambria", scheme="major", family=1))]
right = [("Arial", dict(name="Arial")), ("Times New Roman", dict(name="Times New Roman", family=1)), ("Calibri", {}), ("Cambria", dict(name="Cambria", family=1)), ("Courier New", dict(name="Courier New", family=3)),
         ("Greek character set", dict(name="Arial", charset=161)), ("RGB colour", dict(c="C8553D")), ("Theme colour 5", dict(c=5)), ("Theme colour 5, darker", dict(c=(5, -0.5))), ("Theme colour 5, lighter", dict(c=(5, 0.6))),
         ("Indexed colour 12", dict(c="i12")), ("Automatic colour", dict(c="auto"))]
for i, (label, kw) in enumerate(left, 5):
    t.set(f"A{i}", label), t.set(f"B{i}", "The quick brown fox 123", S.xf(f=font(**kw)))
for i, (label, kw) in enumerate(right, 5):
    t.set(f"C{i}", label), t.set(f"D{i}", "\u0391\u03b2\u03b3 abc" if "Greek" in label else "The quick brown fox 123", S.xf(f=font(**kw)))
for i, sz in enumerate((6, 8, 9, 10.5, 12, 14, 18, 24, 28), 20):
    t.set(f"A{i}", f"{sz} pt"), t.set(f"B{i}", "Size sample", S.xf(f=font(sz=sz)))
    t.rows[i] = dict(ht=max(15, sz * 1.35), customHeight=1)
t.set("C20", "Mixed formats in one cell", 0)
t.set("D20", rich(("H", dict(sz=14)), ("2", dict(sz=14, va="subscript")), ("O and E=mc", dict(sz=14)), ("2", dict(sz=14, va="superscript"))), 0)

# ---------------------------------------------------------------- alignment
al = Sheet("Alignment", "Alignment, rotation and wrapping", [
    "eight horizontal alignments", "five vertical alignments", "indents", "wrapping", "shrink to fit", "rotation in steps", "stacked text", "reading order", "text that overflows into empty cells", "justified last line"],
    [16] * 8, tab=(4, 0.4))
BOX = border("thin", (0, -0.25))
al.set("A4", "Horizontal", SUB)
for i, h in enumerate(("general", "left", "center", "right", "fill", "justify", "centerContinuous", "distributed")):
    c = col(i + 1)
    al.set(f"{c}5", h, HDR)
    al.set(f"{c}6", "ab-" if h == "fill" else "Some words to align in this cell" if h in ("justify", "distributed") else "Text", S.xf(b=BOX, align=dict(horizontal=h, vertical="top", wrapText=1 if h in ("justify", "distributed") else None)))
    al.set(f"{c}7", None if h in ("fill", "centerContinuous") else 123.4, S.xf(b=BOX, align=dict(horizontal=h)))
al.rows[6] = dict(ht=48, customHeight=1)
al.set("A9", "Vertical and indent", SUB)
for i, vv in enumerate(("top", "center", "bottom", "justify", "distributed")):
    c = col(i + 1)
    al.set(f"{c}10", vv, HDR)
    al.set(f"{c}11", "Two short lines of text here", S.xf(b=BOX, align=dict(vertical=vv, wrapText=1)))
for i, (h, ind) in enumerate((("left", 1), ("left", 3), ("right", 2)), 6):
    al.set(f"{col(i)}10", f"{h}, indent {ind}", HDR)
    al.set(f"{col(i)}11", "Indent", S.xf(b=BOX, align=dict(horizontal=h, indent=ind)))
al.rows[11] = dict(ht=80, customHeight=1)
al.set("A13", "Rotation in degrees", SUB)
for i, (label, rot) in enumerate((("15 up", 15), ("45 up", 45), ("90 up", 90), ("30 down", 120), ("45 down", 135), ("90 down", 180), ("stacked", 255), ("45 up, border and fill", 45))):
    c = col(i + 1)
    al.set(f"{c}14", label, HDR)
    al.set(f"{c}15", "Rotated", S.xf(b=border("medium", 5) if i == 7 else BOX, fill=solid((5, 0.6)) if i == 7 else None, align=dict(horizontal="center", vertical="center", textRotation=rot)))
al.rows[14], al.rows[15] = dict(ht=32, customHeight=1), dict(ht=110, customHeight=1)
al.set("A17", "Overflow, wrap, shrink", SUB)
al.set("A18", "This text is longer than its column and runs into the empty cells next to it")
al.set("A19", "This text is cut off by the next cell"), al.set("B19", "neighbour")
al.set("A20", "This text wraps inside its cell", S.xf(b=BOX, align=dict(wrapText=1)))
al.rows[20] = dict(ht=46, customHeight=1)
al.set("A21", "This text shrinks to fit the cell", S.xf(b=BOX, align=dict(shrinkToFit=1)))
al.set("A22", 123456789012, S.xf(b=BOX, num="#,##0.00")), al.set("B22", "Too wide for the column: ### on screen", NOTE)
al.set("A23", "Forced line\nbreak", S.xf(b=BOX, align=dict(wrapText=1)))
al.rows[23] = dict(ht=31, customHeight=1)
al.set("A24", "Reading order", SUB)
al.set("A25", "\u05e9\u05dc\u05d5\u05dd (abc)", S.xf(b=BOX, align=dict(readingOrder=2))), al.set("B25", "\u05e9\u05dc\u05d5\u05dd (abc)", S.xf(b=BOX, align=dict(readingOrder=1)))
al.set("C25", "Right-to-left, left-to-right", NOTE)
al.set("A26", "Distributed with justified last line", S.xf(b=BOX, align=dict(horizontal="distributed", vertical="center", wrapText=1, justifyLastLine=1)))
al.rows[26] = dict(ht=46, customHeight=1)

# ---------------------------------------------------------------- borders and fills
b = Sheet("Borders and fills", "Borders and fills", [
    "thirteen border styles", "a different border on each side", "border colours", "diagonal borders", "eighteen pattern fills", "linear gradients at four angles", "path gradients", "gradient with three stops", "adjoining borders of two cells"],
    [16] * 8, tab=(4, 0.4))
b.set("A4", "Border styles", SUB)
styles = "thin medium thick hair dotted dashed dashDot dashDotDot double mediumDashed mediumDashDot mediumDashDotDot slantDashDot".split()
for i, sname in enumerate(styles):
    b.set(a1(5 + i // 4 * 2, 1 + i % 4 * 2), sname, S.xf(b=border(sname, "1F4E79"), align=dict(horizontal="center")))
b.set("G11", "four sides", S.xf(b=border(left=("thick", "C8553D"), right=("double", "0B6E69"), top=("dashed", 4), bottom=("hair", "auto")), align=dict(horizontal="center")))
b.set("A13", "Diagonal borders", SUB)
for i, (label, kw) in enumerate((("up", dict(up=1)), ("down", dict(down=1)), ("both", dict(up=1, down=1)))):
    b.set(a1(14, 1 + 2 * i), label, S.xf(b=border("thin", "C8553D", diag="medium" if i == 2 else "thin", **kw), align=dict(horizontal="center")))
b.set("G14", "left cell: thick right", S.xf(b=border(right=("thick", 4)))), b.set("H14", "right cell: thin left", S.xf(b=border(left=("thin", 5))))
b.rows[14] = dict(ht=40, customHeight=1)
b.set("A16", "Pattern fills", SUB)
pats = "solid mediumGray darkGray lightGray darkHorizontal darkVertical darkDown darkUp darkGrid darkTrellis lightHorizontal lightVertical lightDown lightUp lightGrid lightTrellis gray125 gray0625".split()
for i, p in enumerate(pats):
    rr, cc = 17 + i // 8 * 2, 1 + i % 8
    b.set(a1(rr, cc), p, NOTE)
    b.set(a1(rr + 1, cc), None, S.xf(fill=pattern(p, "C8553D", "FFF2CC")))
    b.rows[rr + 1] = dict(ht=26, customHeight=1)
b.set("A24", "Gradient fills", SUB)
grads = [("linear 0", [(0, "FFFFFF"), (1, 4)], dict(degree=0)), ("linear 45", [(0, 5), (1, 6)], dict(degree=45)), ("linear 90", [(0, "FFFFFF"), (1, 5)], dict(degree=90)),
         ("three stops", [(0, "C8553D"), (0.5, "FFF2CC"), (1, "0B6E69")], dict(degree=0)), ("linear 135", [(0, 7), (1, 8)], dict(degree=135)),
         ("path centre", [(0, "FFFFFF"), (1, 4)], dict(type="path", left=0.5, right=0.5, top=0.5, bottom=0.5)), ("path corner", [(0, "FFFFFF"), (1, 9)], dict(type="path")),
         ("theme tint", [(0, (4, 0.8)), (1, (4, -0.5))], dict(degree=90))]
for i, (label, stops, kw) in enumerate(grads):
    b.set(a1(25, i + 1), label, NOTE), b.set(a1(26, i + 1), None, S.xf(fill=gradient(stops, **kw), b=BOX))
b.rows[26] = dict(ht=60, customHeight=1)

# ---------------------------------------------------------------- cell styles
cs = Sheet("Cell styles", "Cell styles and theme colours", [
    "built-in cell styles", "a customised built-in style", "own cell styles", "a style with a direct override", "all twelve theme colours", "five tints and shades each", "64 indexed colours"],
    [18] * 7, tab=(4, 0.4))
thin = lambda c: border("thin", c)
named = [
    ("Good", 26, dict(f=font(c="006100"), fill=solid("C6EFCE"))), ("Bad", 27, dict(f=font(c="9C0006"), fill=solid("FFC7CE"))), ("Neutral", 28, dict(f=font(c="9C5700"), fill=solid("FFEB9C"))),
    ("Input", 20, dict(f=font(c="3F3F76"), fill=solid("FFCC99"), b=thin("7F7F7F"))), ("Output", 21, dict(f=font(c="3F3F3F", b=1), fill=solid("F2F2F2"), b=thin("3F3F3F"))),
    ("Calculation", 22, dict(f=font(c="FA7D00", b=1), fill=solid("F2F2F2"), b=thin("7F7F7F"))), ("Check Cell", 23, dict(f=font(c=0, b=1), fill=solid("A5A5A5"), b=border("double", "3F3F3F"))),
    ("Linked Cell", 24, dict(f=font(c="FA7D00"), b=border(bottom=("double", "FF8001")))), ("Note", 10, dict(fill=solid("FFFFCC"), b=thin("B2B2B2"))), ("Warning Text", 11, dict(f=font(c="FF0000"))),
    ("Explanatory Text", 53, dict(f=font(c="7F7F7F", i=1))), ("Heading 1", 16, dict(f=font(sz=15, c=3, b=1), b=border(bottom=("thick", 4)))), ("Heading 2", 17, dict(f=font(sz=13, c=3, b=1), b=border(bottom=("thick", (4, 0.5))))),
    ("Heading 3", 18, dict(f=font(c=3, b=1), b=border(bottom=("medium", (4, 0.4))))), ("Heading 4", 19, dict(f=font(c=3, b=1))), ("Total", 25, dict(f=font(b=1), b=border(top=("thin", 4), bottom=("double", 4)))),
    ("Comma", 3, dict(num=43)), ("Comma [0]", 6, dict(num=41)), ("Currency", 4, dict(num=44)), ("Currency [0]", 7, dict(num=42)), ("Percent", 5, dict(num=9)),
    ("Accent1", 29, dict(f=font(c=0), fill=solid(4))), ("20% - Accent1", 30, dict(fill=solid((4, 0.8)))), ("40% - Accent1", 31, dict(fill=solid((4, 0.6)))), ("60% - Accent1", 32, dict(f=font(c=0), fill=solid((4, 0.4)))),
    ("Accent2", 33, dict(f=font(c=0), fill=solid(5))), ("Accent3", 37, dict(f=font(c=0), fill=solid(6))), ("Accent4", 41, dict(f=font(c=0), fill=solid(7))), ("Accent5", 45, dict(f=font(c=0), fill=solid(8))), ("Accent6", 49, dict(f=font(c=0), fill=solid(9)))]
cs.set("A4", "Built-in styles", SUB)
for i, (label, bid, kw) in enumerate(named):
    val = 1234.5 if bid in (3, 4, 6, 7) else 0.42 if bid == 5 else label
    cs.set(a1(5 + i // 6, 1 + i % 6), val, S.style(label, bid, **kw))
cs.rows[7] = dict(ht=22, customHeight=1)
HYPER = S.style("Hyperlink", 8, f=font(c=10, u="single"))
cs.set("A11", "Own styles", SUB)
own1 = S.style("Kitchen Label", f=font("Arial", 11, 0, b=1), fill=solid("0B6E69"), align=dict(horizontal="center"))
own2 = S.style("Kitchen Amount", f=font("Courier New", 11, "0B6E69", family=3), num="#,##0.00\\ \"spoons\"", b=border(bottom=("dotted", "0B6E69")))
xid = len(S.cellxfs) - 1
cs.set("A12", "Kitchen Label", own1), cs.set("B12", 12.5, own2)
cs.set("C12", 12.5, S.xf(f=font("Courier New", 11, "C8553D", b=1, family=3), num="#,##0.00\\ \"spoons\"", b=border(bottom=("dotted", "0B6E69")), style=xid)), cs.set("D12", "Kitchen Amount with a direct red font", NOTE)
cs.set("A14", "Theme colours and tints", SUB)
cs.row("A15", ["Theme colour", "plain", "tint 0.8", "tint 0.4", "tint -0.25", "tint -0.5"], HDR)
for i, label in enumerate(("0 light 1", "1 dark 1", "2 light 2", "3 dark 2", "4 accent 1", "5 accent 2", "6 accent 3", "7 accent 4", "8 accent 5", "9 accent 6", "10 hyperlink", "11 followed link")):
    cs.set(f"A{16 + i}", label)
    for j, tint in enumerate((None, 0.8, 0.4, -0.25, -0.5)):
        cs.set(a1(16 + i, 2 + j), None, S.xf(fill=solid(i if tint is None else (i, tint)), b=BOX))
cs.set("A29", "Indexed colours 0 to 63, in reading order, 7 per row", SUB)
for i in range(64):
    cs.set(a1(30 + i // 7, 1 + i % 7), i, S.xf(f=font(c=0 if i in (0, 8, 12, 16, 18, 32, 56, 58, 62, 63, 28, 39, 37, 20) else "000000"), fill=solid(f"i{i}"), align=dict(horizontal="center")))

# ---------------------------------------------------------------- rows, columns, merges
m = Sheet("Rows, columns, merges", "Row and column sizes, merged cells", [
    "column widths", "row heights", "a hidden row", "a hidden column", "column style", "row style", "horizontal, vertical and block merges", "merged cells with borders", "thick top row flag"],
    [4, 12, 24, 9.5, 12, 12, 12, 12], tab=(4, 0.4))
m.cols[6]["hidden"] = 1
COLSTYLE = S.xf(fill=solid((6, 0.8)))
m.cols[8]["style"] = COLSTYLE
m.row("A4", ["A", "B 12", "C 24", "D 9.5", "E 12", "F hidden", "G 12", "H styled"], HDR)
for i, ht in enumerate((8, 15, 30, 60), 5):
    m.rows[i] = dict(ht=ht, customHeight=1)
    m.set(f"B{i}", f"{ht} pt")
m.rows[9] = dict(hidden=1)
m.set("B9", "Row 9 is hidden"), m.set("B10", "Row 9 above is hidden")
m.rows[11] = dict(s=S.xf(fill=solid((5, 0.8))), customFormat=1)
m.set("B11", "Row style", S.xf(fill=solid((5, 0.8))))
CENTER = dict(horizontal="center", vertical="center", wrapText=1)
FRAME = S.xf(b=border("medium", 4), align=CENTER, fill=solid((4, 0.8)))
for ref, text in (("B13:E13", "Horizontal merge"), ("B15:B18", "Vertical merge"), ("C15:E18", "Block merge, 3 columns by 4 rows"), ("B20:G20", "Merge across the hidden column F")):
    m.merges.append(ref)
    for p in cells(ref):
        m.cells[p] = (None, FRAME, None, {})
    m.set(ref.split(":")[0], text, FRAME)
m.rows[22] = dict(thickTop=1, thickBot=1)
m.set("B22", "Row with thick edges", S.xf(b=border(top=("thick", "auto"), bottom=("thick", "auto"))))

# ---------------------------------------------------------------- outline and subtotals
o = Sheet("Outline", "Outline groups and subtotals", [
    "three row levels", "a collapsed group", "two column levels", "SUBTOTAL with and without hidden rows", "nested subtotals", "summary rows below"], [22, 16, 10, 10, 10, 12, 10, 10, 10, 12, 12], tab=(4, 0.4))
o.row("A4", ["Region", "Product", "Jan", "Feb", "Mar", "Q1", "Apr", "May", "Jun", "Q2", "Half year"], HDR)
for c in (3, 4, 5, 7, 8, 9):
    o.cols[c]["outlineLevel"] = 2
for c in (6, 10):
    o.cols[c]["outlineLevel"] = 1
r, sums = 5, []
totals = [0] * 9
allrows = []
for region, products in (("North", ("Bread", "Soup", "Tea")), ("South", ("Bread", "Soup", "Tea")), ("West", ("Bread", "Soup"))):
    first, block = r, []
    for k, p in enumerate(products):
        mon = [(first * 7 + k * 5 + j * 3) % 40 + 10 for j in range(6)]
        q1, q2 = sum(mon[:3]), sum(mon[3:])
        vals = mon[:3] + [q1] + mon[3:] + [q2, q1 + q2]
        o.row(f"A{r}", [region, p] + vals)
        o.set(f"F{r}", q1, f=f"SUM(C{r}:E{r})"), o.set(f"J{r}", q2, f=f"SUM(G{r}:I{r})"), o.set(f"K{r}", q1 + q2, f=f"F{r}+J{r}")
        o.rows[r] = dict(outlineLevel=2, hidden=1 if region == "West" else None)
        block.append(vals)
        r += 1
    allrows += block
    o.set(f"A{r}", region + " total", S.xf(f=font(b=1), fill=solid((4, 0.8)))), o.set(f"B{r}", None, S.xf(f=font(b=1), fill=solid((4, 0.8))))
    for c in range(3, 12):
        o.set(a1(r, c), sum(x[c - 3] for x in block), S.xf(f=font(b=1), fill=solid((4, 0.8))), f=f"SUBTOTAL(9,{a1(first, c)}:{a1(r - 1, c)})")
    o.rows[r] = dict(outlineLevel=1, collapsed=1 if region == "West" else None)
    r += 1
o.set(f"A{r}", "Grand total", S.xf(f=font(b=1), fill=solid((4, 0.6)))), o.set(f"B{r}", None, S.xf(f=font(b=1), fill=solid((4, 0.6))))
for c in range(3, 12):
    o.set(a1(r, c), sum(x[c - 3] for x in allrows), S.xf(f=font(b=1), fill=solid((4, 0.6))), f=f"SUBTOTAL(9,{a1(5, c)}:{a1(r - 1, c)})")
shown = [x[8] for x in allrows[:6]]
everything = [x[8] for x in allrows]
o.table(f"A{r + 2}", [["Function on K5:K" + str(r - 1), None, "Number", "Result"]], HDR)
for i, (label, num, val) in enumerate((("Sum, hidden rows count", 9, sum(everything)), ("Sum, visible rows only", 109, sum(shown)), ("Average", 1, sum(everything) / 8), ("Count, visible only", 102, 6),
                                       ("Largest", 4, max(everything)), ("Smallest, visible only", 105, min(shown))), r + 3):
    o.set(f"A{i}", label), o.set(f"C{i}", num), o.set(f"D{i}", val, f=f"SUBTOTAL({num},K5:K{r - 1})")
o.sheetpr = '<outlinePr summaryBelow="1" summaryRight="1"/>'
o.fmt = ' outlineLevelRow="2" outlineLevelCol="2"'

# ---------------------------------------------------------------- formulas
f = Sheet("Formulas", "Formulas, references and operators", [
    "relative, absolute and mixed references", "shared formulas", "all operators and their precedence", "cross-sheet references", "3D reference", "whole columns and rows", "union and intersection", "string, boolean and array constants",
    "every error value as a result", "errors caught", "references to blank cells", "text to number conversion", "comparison across types", "a spill reference"], [40, 16, 12, 12, 12, 12, 42], tab=5)
f.row("A4", ["Shared formulas", "x", "x squared", "x times B$5", "Running sum"], HDR)
xs = [2, 3, 5, 7, 11]
for i, x in enumerate(xs):
    rr = 5 + i
    f.set(f"B{rr}", x)
    for c, form, val, si in (("C", "B5^2", x * x, 0), ("D", "B5*B$5", x * 2, 1), ("E", "SUM($B$5:B5)", sum(xs[:i + 1]), 2)):
        if i == 0:
            f.set(f"{c}{rr}", val, f=form, t="shared", ref=f"{c}5:{c}9", si=si)
        else:
            f.set(f"{c}{rr}", val, f="", t="shared", si=si)
f.set("A5", "Second to fifth row hold only the index", NOTE)
f.row("A11", ["Mixed reference table", 1, 2, 3, 4], HDR)
for i in range(1, 5):
    f.set(f"A{11 + i}", i, BOLD)
    for j in range(1, 5):
        f.set(a1(11 + i, 1 + j), i * j, f=f"$A{11 + i}*{col(1 + j)}$11")
f.row("A17", ["Case", "Result", None, None, None, None, "Formula as text"], HDR)
cases = [
    ("Power before sign: -2^2", "-2^2", 4), ("Percent operator", "50%*200", 100), ("Precedence", "2+3*4^2/8", 8), ("Parentheses", "(2+3)*4", 20), ("Concatenate numbers", '1&2+3', "15"),
    ("Double negation", '--"12"', 12), ("Comparison", "3>=3", True), ("Not equal, text ignores case", '"ABC"<>"abc"', False), ("Text is larger than numbers", '"a">999', True), ("TRUE is larger than text", 'TRUE>"z"', True),
    ("Text to number", '"3"*"4"', 12), ("Date text to number", '"2026-03-15"+1', serial(2026, 3, 16)), ("Blank as number", "Z99+1", 1), ("Blank as text", '"["&Z99&"]"', "[]"), ("Blank equals zero", "Z99=0", True), ('Blank equals ""', 'Z99=""', True),
    ("Other sheet", "'Number formats'!B5", 1234.5678), ("Other sheet, comma in name", "'Rows, columns, merges'!A4", "A"), ("3D reference over two sheets", "SUM('North stock:South stock'!B5)", 30 + 45),
    ("Whole column", "SUM('North stock'!B:B)", 30 + 12 + 7), ("Whole row", "SUM('North stock'!5:5)", 30 + 3), ("Union", "SUM((B5:B6,B8:B9))", 23), ("Intersection", "SUM(B5:D7 C6:C9)", 9 + 25), ("Array constant", "SUM({1,2,3;4,5,6})", 21),
    ("Array constant with text", 'INDEX({"a","b";"c","d"},2,1)', "c"), ("Escaped quote", '"say ""hi"""', 'say "hi"'), ("Floating point", "0.1+0.2", 0.1 + 0.2), ("Rounded comparison", "0.1+0.2=0.3", True),
    ("Division by zero", "1/0", Err("#DIV/0!")), ("Wrong type", '1+"x"', Err("#VALUE!")), ("Lost reference", "#REF!+1", Err("#REF!")), ("Unknown name", "NoSuchName+1", Err("#NAME?")), ("Out of domain", "SQRT(-1)", Err("#NUM!")),
    ("Not available", "NA()", Err("#N/A")), ("Empty intersection", "SUM(B5:B6 C5:C6)", Err("#NULL!")), ("Error caught", 'IFERROR(1/0,"caught")', "caught"), ("Error passes through", "SUM(B45:B46)", Err("#DIV/0!")),
    ("Error skipped", "AGGREGATE(9,6,B5:B6,B46)", 5), ("Spill reference", "SUM(ANCHORARRAY('Array formulas'!A16))", 15), ("Nested IF", 'IF(B5>5,"big",IF(B5>1,"mid","small"))', "mid"), ("Line break in a formula", "1 +\n2", 3)]
for i, (label, form, val) in enumerate(cases, 18):
    f.set(f"A{i}", label), f.set(f"B{i}", val, f=form), f.set(f"G{i}", "=" + form.replace("\n", " "), MONO)
assert cases[28][0] == "Division by zero" and cases[27][0] == "Rounded comparison"  # rows 46 and 45, used above

# ---------------------------------------------------------------- functions
fn = Sheet("Functions", "Functions of every category", ["math and trigonometry", "statistics", "probability distributions", "logic", "text", "lookup and reference", "date and time", "financial", "engineering", "database", "information", "web",
                                                        "volatile functions with a stable result", "functions newer than ECMA-376 with the _xlfn prefix"], [16, 58, 26, 3, 9, 9, 11, 13, 13, 13, 12], tab=5)
fn.row("A4", ["Category", "Formula", "Result", None, "Number", "Group", "Prime", "Word", "Day", "Cash flow"], HDR)
fn.set("D4", None)
N, T, M = [4, 8, 15, 16, 23, 42, 7, 3, 12, 9], list("abacbaccab"), [2, 3, 5, 7, 11, 13, 17, 19, 23, 29]
WORDS = "apple banana cherry date elder fig grape hazel iris juniper".split()
DAYS = [serial(2026, 1, 1) + k for k in (0, 31, 90, 120, 200, 210, 300, 330, 350, 364)]
CASH = [-1000, 200, 300, 400, 250, 150]
for i in range(10):
    fn.row(f"E{5 + i}", [N[i], T[i], M[i], WORDS[i], DAYS[i], CASH[i] if i < 6 else None], [0, 0, 0, 0, DATE, 0])
fn.row("E17", ["Group", "Prime"], HDR), fn.row("E18", ["a", ">4"])
nd = st.NormalDist()
mean, sd, psd = st.mean(N), st.stdev(N), st.pstdev(N)
mx, my = mean, st.mean(M)
sxy = sum((x - mx) * (y - my) for x, y in zip(N, M))
sxx, syy = sum((x - mx) ** 2 for x in N), sum((y - my) ** 2 for y in M)
slope = sxy / sxx


def solve(g, lo, hi):
    for _ in range(200):
        mid = (lo + hi) / 2
        lo, hi = (mid, hi) if g(lo) * g(mid) > 0 else (lo, mid)
    return (lo + hi) / 2


def pmt(rate, n_, pv, fv=0):
    return -(pv * (1 + rate) ** n_ + fv) * rate / ((1 + rate) ** n_ - 1)


P = pmt(0.05 / 12, 60, 20000)
ip1 = -20000 * 0.05 / 12
npv = lambda rate, flows: sum(c / (1 + rate) ** (k + 1) for k, c in enumerate(flows))
irr = solve(lambda x: npv(x, CASH), 0, 1)
xn = lambda rate: sum(c / (1 + rate) ** ((dd - DAYS[0]) / 365) for c, dd in zip(CASH, DAYS))
inA = [(x, y) for x, y, g in zip(N, M, T) if g == "a"]
pct = lambda data, p: (lambda s, k: s[int(k)] + (k - int(k)) * (s[min(int(k) + 1, len(s) - 1)] - s[int(k)]))(sorted(data), p * (len(data) - 1))
sm = sorted(N)
NA_ = Err("#N/A")
FUNCS = {
"Math": [
    ("ABS(-3.5)", 3.5), ("SIGN(-2)", -1), ("INT(-3.5)", -4), ("TRUNC(-3.57,1)", -3.5), ("ROUND(2.5,0)", 3), ("ROUND(-2.5,0)", -3), ("ROUND(1234.5,-2)", 1200), ("ROUNDUP(2.01,1)", 2.1), ("ROUNDDOWN(-2.09,1)", -2), ("MROUND(17,5)", 15),
    ("CEILING(7.2,0.5)", 7.5), ("FLOOR(7.7,0.5)", 7.5), ("CEILING.MATH(-7.2)", -7), ("FLOOR.MATH(-7.2)", -8), ("EVEN(3)", 4), ("ODD(4)", 5), ("MOD(-7,3)", 2), ("QUOTIENT(-7,3)", -2), ("GCD(24,36)", 12), ("LCM(4,6)", 12),
    ("FACT(6)", 720), ("FACTDOUBLE(7)", 105), ("COMBIN(8,3)", 56), ("COMBINA(4,3)", 20), ("MULTINOMIAL(2,3,4)", 1260), ("POWER(2,10)", 1024), ("SQRT(2)", 2 ** 0.5), ("SQRTPI(2)", (2 * math.pi) ** 0.5), ("EXP(1)", math.e), ("LN(10)", math.log(10)),
    ("LOG(8,2)", 3), ("LOG10(1000)", 3), ("PI()", math.pi), ("SIN(1)", math.sin(1)), ("COS(1)", math.cos(1)), ("TAN(1)", math.tan(1)), ("ASIN(0.5)", math.asin(0.5)), ("ACOS(0.5)", math.acos(0.5)), ("ATAN(1)", math.pi / 4), ("ATAN2(1,2)", math.atan2(2, 1)),
    ("SINH(1)", math.sinh(1)), ("COSH(1)", math.cosh(1)), ("TANH(1)", math.tanh(1)), ("ACOSH(2)", math.acosh(2)), ("COT(1)", 1 / math.tan(1)), ("SEC(1)", 1 / math.cos(1)), ("CSC(1)", 1 / math.sin(1)), ("DEGREES(PI())", 180), ("RADIANS(90)", math.pi / 2),
    ("SUM(E5:E14)", sum(N)), ("PRODUCT(E5:E7)", 480), ("SUMPRODUCT(E5:E14,G5:G14)", sum(x * y for x, y in zip(N, M))), ("SUMSQ(E5:E7)", 16 + 64 + 225), ("SUMIF(F5:F14,\"a\",E5:E14)", sum(x for x, _ in inA)),
    ("SUMIFS(E5:E14,F5:F14,\"a\",G5:G14,\">4\")", sum(x for x, y in inA if y > 4)), ("SUMX2MY2(E5:E7,G5:G7)", 12 + 55 + 200), ("SUMXMY2(E5:E7,G5:G7)", 4 + 25 + 100), ("SERIESSUM(2,0,1,{1,2,3})", 17), ("MDETERM({1,2;3,4})", -2),
    ("ROMAN(1994)", "MCMXCIV"), ("ARABIC(\"MCMXCIV\")", 1994), ("BASE(255,2,10)", "0011111111"), ("DECIMAL(\"FF\",16)", 255), ("AGGREGATE(14,6,E5:E14,2)", 23), ("SUBTOTAL(1,E5:E14)", mean)],
"Statistics": [
    ("AVERAGE(E5:E14)", mean), ("AVERAGEA(E5:E6,TRUE)", 13 / 3), ("AVERAGEIF(F5:F14,\"b\",E5:E14)", 40 / 3), ("AVERAGEIFS(E5:E14,F5:F14,\"c\",G5:G14,\">7\")", 5), ("MEDIAN(E5:E14)", 10.5), ("MODE.SNGL({1,2,2,3})", 2), ("COUNT(E5:H14)", 20), ("COUNTA(E5:H14)", 40),
    ("COUNTBLANK(J5:J14)", 4), ("COUNTIF(E5:E14,\">=12\")", 5), ("COUNTIF(H5:H14,\"*e*\")", 7), ("COUNTIFS(F5:F14,\"a\",E5:E14,\"<10\")", 1), ("MAX(E5:E14)", 42), ("MIN(E5:E14)", 3), ("MAXIFS(E5:E14,F5:F14,\"c\")", 16), ("MINIFS(E5:E14,F5:F14,\"b\")", 8),
    ("LARGE(E5:E14,3)", 16), ("SMALL(E5:E14,3)", 7), ("RANK.EQ(15,E5:E14)", 4), ("RANK.AVG(2,'Conditional formats'!G6:G13)", 6.5), ("PERCENTILE.INC(E5:E14,0.3)", pct(N, 0.3)), ("PERCENTILE.EXC(E5:E14,0.5)", 10.5), ("QUARTILE.INC(E5:E14,1)", pct(N, 0.25)), ("PERCENTRANK.INC(E5:E14,15)", 0.666),
    ("STDEV.S(E5:E14)", sd), ("STDEV.P(E5:E14)", psd), ("VAR.S(E5:E14)", sd ** 2), ("VAR.P(E5:E14)", psd ** 2), ("AVEDEV(E5:E14)", sum(abs(x - mean) for x in N) / 10), ("DEVSQ(E5:E14)", sxx), ("GEOMEAN(E5:E14)", math.exp(sum(map(math.log, N)) / 10)),
    ("HARMEAN(E5:E14)", 10 / sum(1 / x for x in N)), ("TRIMMEAN(E5:E14,0.2)", sum(sm[1:-1]) / 8), ("SKEW(E5:E14)", 10 / 72 * sum(((x - mean) / sd) ** 3 for x in N)), ("KURT(E5:E14)", 10 * 11 / (9 * 8 * 7) * sum(((x - mean) / sd) ** 4 for x in N) - 3 * 81 / 56),
    ("CORREL(E5:E14,G5:G14)", sxy / math.sqrt(sxx * syy)), ("COVARIANCE.S(E5:E14,G5:G14)", sxy / 9), ("SLOPE(G5:G14,E5:E14)", slope), ("INTERCEPT(G5:G14,E5:E14)", my - slope * mx), ("RSQ(G5:G14,E5:E14)", sxy ** 2 / sxx / syy),
    ("FORECAST.LINEAR(20,G5:G14,E5:E14)", my + slope * (20 - mx)), ("STANDARDIZE(20,10,4)", 2.5), ("PERMUT(5,2)", 20), ("NORM.DIST(1,0,1,TRUE)", nd.cdf(1)), ("NORM.DIST(1,0,2,FALSE)", st.NormalDist(0, 2).pdf(1)), ("NORM.S.INV(0.975)", nd.inv_cdf(0.975)),
    ("NORM.INV(0.9,50,10)", st.NormalDist(50, 10).inv_cdf(0.9)), ("BINOM.DIST(3,10,0.5,FALSE)", 120 / 1024), ("POISSON.DIST(2,3,FALSE)", 4.5 * math.exp(-3)), ("EXPON.DIST(1,2,TRUE)", 1 - math.exp(-2)), ("WEIBULL.DIST(2,1.5,3,TRUE)", 1 - math.exp(-((2 / 3) ** 1.5))),
    ("LOGNORM.DIST(3,1,0.5,TRUE)", nd.cdf((math.log(3) - 1) / 0.5)), ("HYPGEOM.DIST(1,4,8,20,FALSE)", 8 * math.comb(12, 3) / math.comb(20, 4)), ("CHISQ.DIST.RT(3,2)", math.exp(-1.5)), ("T.DIST(1,1,TRUE)", 0.75), ("F.DIST.RT(3,2,2)", 0.25), ("GAMMA(4.5)", math.gamma(4.5)),
    ("GAMMALN(4.5)", math.lgamma(4.5)), ("PHI(0.5)", nd.pdf(0.5)), ("GAUSS(1)", nd.cdf(1) - 0.5), ("FISHER(0.5)", math.atanh(0.5))],
"Logic": [
    ("IF(E5>3,\"yes\",\"no\")", "yes"), ("IFS(E5>10,\"big\",E5>3,\"mid\",TRUE,\"small\")", "mid"), ("SWITCH(2,1,\"one\",2,\"two\",\"other\")", "two"), ("AND(TRUE,1>0)", True), ("OR(FALSE,1<0)", False), ("XOR(TRUE,TRUE,TRUE)", True), ("NOT(FALSE)", True), ("TRUE()", True),
    ("IFERROR(1/0,-1)", -1), ("IFNA(NA(),\"none\")", "none")],
"Text": [
    ("LEFT(\"kitchen\",4)", "kitc"), ("RIGHT(\"kitchen\",3)", "hen"), ("MID(\"kitchen\",2,3)", "itc"), ("LEN(\"kitchen sink\")", 12), ("UPPER(\"Sink\")", "SINK"), ("LOWER(\"Sink\")", "sink"), ("PROPER(\"kitchen sink\")", "Kitchen Sink"), ("TRIM(\"  a   b  \")", "a b"),
    ("CLEAN(\"a\"&CHAR(7)&\"b\")", "ab"), ("FIND(\"n\",\"kitchen sink\")", 7), ("SEARCH(\"S?N\",\"kitchen sink\")", 9), ("SUBSTITUTE(\"a-b-c\",\"-\",\"+\",2)", "a-b+c"), ("REPLACE(\"kitchen\",1,3,\"KIT\")", "KITchen"), ("REPT(\"ab\",3)", "ababab"), ("CONCATENATE(\"a\",1,TRUE)", "a1TRUE"),
    ("CONCAT(H5:H6)", "applebanana"), ("TEXTJOIN(\", \",TRUE,H5:H7,\"\",\"end\")", "apple, banana, cherry, end"), ("TEXTBEFORE(\"a-b-c\",\"-\",2)", "a-b"), ("TEXTAFTER(\"a-b-c\",\"-\")", "b-c"), ("EXACT(\"a\",\"A\")", False), ("CHAR(65)", "A"), ("CODE(\"a\")", 97), ("UNICHAR(8364)", "\u20ac"),
    ("UNICODE(\"\u20ac\")", 8364), ("VALUE(\"12.5\")", 12.5), ("NUMBERVALUE(\"1.234,5\",\",\",\".\")", 1234.5), ("T(\"x\")", "x"), ("FIXED(1234.567,1)", "1,234.6"), ("TEXT(1234.5,\"#,##0.00\")", "1,234.50"), ("TEXT(0.256,\"0.0%\")", "25.6%"), ("TEXT(DATE(2026,3,15),\"yyyy-mm-dd\")", "2026-03-15")],
"Lookup": [
    ("VLOOKUP(\"cherry\",H5:J14,3,FALSE)", 300), ("HLOOKUP(\"Prime\",E4:H14,3,FALSE)", 3), ("LOOKUP(10,G5:G14,H5:H14)", "date"), ("MATCH(\"fig\",H5:H14,0)", 6), ("MATCH(12,G5:G14,1)", 5), ("INDEX(H5:H14,4)", "date"), ("INDEX(E5:G14,2,3)", 3), ("SUM(INDEX(E5:G14,0,1))", sum(N)),
    ("XLOOKUP(\"grape\",H5:H14,E5:E14)", 7), ("XLOOKUP(\"kiwi\",H5:H14,E5:E14,\"none\")", "none"), ("CHOOSE(2,\"a\",\"b\",\"c\")", "b"), ("OFFSET(E5,2,1)", "a"), ("SUM(OFFSET(E5,0,0,3,1))", 27), ("INDIRECT(\"E\"&7)", 15), ("INDIRECT(\"'Number formats'!B5\")", 1234.5678), ("ADDRESS(3,2)", "$B$3"),
    ("ADDRESS(3,2,4)", "B3"), ("ROW(E7)", 7), ("COLUMN(E7)", 5), ("ROWS(E5:G14)", 10), ("COLUMNS(E5:G14)", 3), ("AREAS((E5:E6,G5))", 2), ("FORMULATEXT(Formulas!B18)", "=-2^2"), ("VLOOKUP(\"kiwi\",H5:J14,2,FALSE)", NA_)],
"Date": [
    ("DATE(2026,3,15)", serial(2026, 3, 15)), ("DATEVALUE(\"2026-03-15\")", serial(2026, 3, 15)), ("YEAR(I7)", 2026), ("MONTH(I7)", 4), ("DAY(I7)", 1), ("HOUR(0.75)", 18), ("MINUTE(\"14:05:09\")", 5), ("SECOND(\"14:05:09\")", 9), ("TIME(6,30,0)", 6.5 / 24), ("TIMEVALUE(\"18:00\")", 0.75),
    ("WEEKDAY(DATE(2026,3,15))", 1), ("WEEKDAY(DATE(2026,3,15),2)", 7), ("WEEKNUM(DATE(2026,3,15))", 12), ("ISOWEEKNUM(DATE(2026,3,15))", 11), ("EDATE(DATE(2026,1,31),1)", serial(2026, 2, 28)), ("EOMONTH(DATE(2026,1,15),0)", serial(2026, 1, 31)), ("DAYS(DATE(2026,12,31),DATE(2026,1,1))", 364),
    ("DAYS360(DATE(2026,1,1),DATE(2026,7,1))", 180), ("DATEDIF(DATE(2024,2,29),DATE(2026,3,15),\"y\")", 2), ("DATEDIF(DATE(2024,1,10),DATE(2026,3,15),\"ym\")", 2), ("YEARFRAC(DATE(2026,1,1),DATE(2026,7,1),0)", 0.5), ("WORKDAY(DATE(2026,3,13),5)", serial(2026, 3, 20)), ("NETWORKDAYS(DATE(2026,3,1),DATE(2026,3,31))", 22),
    ("NETWORKDAYS.INTL(DATE(2026,3,1),DATE(2026,3,31),11)", 26), ("WORKDAY.INTL(DATE(2026,3,13),2,\"0000011\")", serial(2026, 3, 17)), ("TODAY()>DATE(2020,1,1)", True), ("NOW()-TODAY()<1", True)],
"Financial": [
    ("PMT(0.05/12,60,20000)", P), ("IPMT(0.05/12,1,60,20000)", ip1), ("PPMT(0.05/12,1,60,20000)", P - ip1), ("FV(0.04,10,-100)", 100 * (1.04 ** 10 - 1) / 0.04), ("PV(0.04,10,-100)", 100 * (1 - 1.04 ** -10) / 0.04), ("NPER(0.01,-100,1000)", -math.log(1 - 0.1) / math.log(1.01)),
    ("RATE(12,-100,1000)", solve(lambda x: pmt(x, 12, 1000) + 100, 0.001, 0.2)), ("NPV(0.08,J5:J10)", npv(0.08, CASH)), ("IRR(J5:J10)", irr), ("XNPV(0.08,J5:J10,I5:I10)", xn(0.08)), ("XIRR(J5:J10,I5:I10)", solve(xn, 0, 5)), ("SLN(10000,1000,5)", 1800), ("SYD(10000,1000,5,1)", 3000),
    ("DDB(10000,1000,5,2)", 2400), ("DB(10000,1000,5,1)", 3690), ("EFFECT(0.06,12)", 1.005 ** 12 - 1), ("NOMINAL(0.06,4)", 4 * (1.06 ** 0.25 - 1)), ("DOLLARDE(1.02,16)", 1.125), ("DOLLARFR(1.125,16)", 1.02), ("RRI(10,100,200)", 2 ** 0.1 - 1), ("PDURATION(0.05,100,200)", math.log(2) / math.log(1.05))],
"Engineering": [
    ("BIN2DEC(\"1010\")", 10), ("DEC2BIN(10,8)", "00001010"), ("DEC2HEX(255)", "FF"), ("HEX2DEC(\"FF\")", 255), ("OCT2DEC(\"17\")", 15), ("DEC2HEX(-1)", "FFFFFFFFFF"), ("BITAND(12,10)", 8), ("BITOR(12,10)", 14), ("BITXOR(12,10)", 6), ("BITLSHIFT(3,4)", 48), ("CONVERT(100,\"km\",\"mi\")", 100 / 1.609344),
    ("CONVERT(100,\"C\",\"F\")", 212), ("COMPLEX(3,4)", "3+4i"), ("IMABS(\"3+4i\")", 5), ("IMSUM(\"3+4i\",\"1-2i\")", "4+2i"), ("IMPRODUCT(\"1+2i\",\"3-1i\")", "5+5i"), ("IMREAL(\"3+4i\")", 3), ("IMCONJUGATE(\"3+4i\")", "3-4i"), ("DELTA(5,5)", 1), ("GESTEP(5,4)", 1), ("ERF(1)", math.erf(1)), ("ERFC(1)", math.erfc(1)),
    ("BESSELJ(1,0)", sum((-0.25) ** k / math.factorial(k) ** 2 for k in range(20)))],
"Database": [
    ("DSUM(E4:H14,\"Number\",E17:F18)", sum(x for x, y in inA if y > 4)), ("DCOUNT(E4:H14,\"Number\",E17:F18)", len([1 for _, y in inA if y > 4])), ("DAVERAGE(E4:H14,1,E17:F18)", st.mean(x for x, y in inA if y > 4)), ("DMAX(E4:H14,\"Prime\",E17:F18)", max(y for _, y in inA)), ("DMIN(E4:H14,\"Number\",E17:F18)", min(x for x, y in inA if y > 4)),
    ("DGET(E4:H14,\"Word\",E17:F18)", Err("#NUM!")), ("DPRODUCT(E4:H14,\"Number\",E17:F18)", math.prod(x for x, y in inA if y > 4))],
"Information": [
    ("ISNUMBER(E5)", True), ("ISTEXT(H5)", True), ("ISBLANK(Z99)", True), ("ISLOGICAL(FALSE)", True), ("ISNONTEXT(E5)", True), ("ISERROR(1/0)", True), ("ISERR(NA())", False), ("ISNA(NA())", True), ("ISEVEN(4)", True), ("ISODD(4)", False), ("ISREF(E5)", True), ("ISFORMULA(C5)", True), ("ERROR.TYPE(1/0)", 2),
    ("TYPE(\"a\")", 2), ("TYPE(TRUE)", 4), ("N(TRUE)", 1), ("CELL(\"address\",E5)", "$E$5"), ("CELL(\"row\",E5)", 5), ("SHEET(Overview!A1)", 1), ("SHEETS('North stock:South stock'!A1)", 2)],
"Web and volatile": [("ENCODEURL(\"a b&c\")", "a%20b%26c"), ("RAND()<1", True), ("RANDBETWEEN(1,6)<=6", True)],
}
r = 5
for cat, items in FUNCS.items():
    for form, val in items:
        fn.set(f"A{r}", cat, NOTE), fn.set(f"B{r}", "=" + form, MONO), fn.set(f"C{r}", val, S.xf(align=dict(horizontal="left")), f=form)
        r += 1
FUNCS_N = sum(map(len, FUNCS.values()))
fn.view_inner = '<pane ySplit="4" topLeftCell="A5" activePane="bottomLeft" state="frozen"/><selection pane="bottomLeft" activeCell="A5" sqref="A5"/>'

# ---------------------------------------------------------------- array formulas
ar = Sheet("Array formulas", "Array formulas and data tables", [
    "single-cell array formula", "multi-cell array formula", "matrix functions", "TRANSPOSE", "FREQUENCY", "LINEST", "dynamic arrays with cell metadata", "SEQUENCE, UNIQUE, SORT, SORTBY, FILTER", "stacking and taking", "LET and LAMBDA", "array constants that spill", "one-variable data table", "two-variable data table"],
    [16] * 7, tab=5)
ar.set("A4", "Legacy array formulas", SUB)
ar.row("A5", ["x", "y", "x times y", "Sum of products", "Matrix product", None, "Group"], HDR)
X, Y = [1, 2, 3, 4], [5, 6, 7, 8]
for i in range(4):
    ar.row(f"A{6 + i}", [X[i], Y[i]]), ar.set(f"G{6 + i}", "baab"[i])
ar.array("C6", [[a * b_] for a, b_ in zip(X, Y)], "A6:A9*B6:B9")
ar.array("D6", [[70]], "SUM(A6:A9*B6:B9)")
ar.array("D8", [[2.5]], "AVERAGE(IF(A6:A9>1,IF(A6:A9<4,A6:A9)))")
ar.array("E6", [[1 * 1 + 5 * 2, 1 * 6 + 5 * 6], [2 * 1 + 6 * 2, 2 * 6 + 6 * 6]], "MMULT(A6:B7,{1,6;2,6})")
ar.array("E8", [[-4, 3.5], [3, -2.5]], "MINVERSE({5,7;6,8})")
ar.array("A11", [X], "TRANSPOSE(A6:A9)")
ar.set("E11", "TRANSPOSE", NOTE)
ar.array("A12", [[1, 4]], "LINEST(B6:B9,A6:A9)"), ar.set("E12", "LINEST: slope and intercept", NOTE)
ar.array("G11", [[1], [2], [1]], "FREQUENCY(A6:A9,{1;3})"), ar.set("F11", "FREQUENCY", NOTE)
ar.row("A15", ["SEQUENCE", "SORT", "UNIQUE", "FILTER", "SORTBY", "VSTACK", "TAKE"], HDR)
ar.array("A16", [[i] for i in range(1, 6)], "SEQUENCE(5)", dyn=True)
ar.array("B16", [[4], [3], [2], [1]], "SORT(A6:A9,1,-1)", dyn=True)
ar.array("C16", [["b"], ["a"]], "UNIQUE(G6:G9)", dyn=True)
ar.array("D16", [[2], [3]], 'FILTER(A6:A9,G6:G9="a","none")', dyn=True)
ar.array("E16", [[8], [7], [6], [5]], "SORTBY(B6:B9,A6:A9,-1)", dyn=True)
ar.array("F16", [[1], [2], [9]], "VSTACK(A6:A7,9)", dyn=True)
ar.array("G16", [[3], [4]], "TAKE(A6:A9,-2)", dyn=True)
ar.row("A22", ["LET", "LAMBDA", "Row times column"], HDR)
ar.array("A23", [[25]], "LET(_xlpm.a,3,_xlpm.b,4,_xlpm.a^2+_xlpm.b^2)", dyn=True)
ar.array("B23", [[42]], "LAMBDA(_xlpm.n,_xlpm.n*2)(21)", dyn=True)
ar.array("C23", [[i * j for j in (1, 2, 3)] for i in (1, 2, 3)], "{1;2;3}*{1,2,3}", dyn=True)
ar.set("A28", "What-if data tables: monthly payment", SUB)
ar.table("A29", [["Amount", 20000], ["Yearly rate", 0.05], ["Months", 60]])
ar.cells[(30, 2)] = (0.05, S.xf(num=10), None, {})
MONEY = S.xf(num="#,##0.00")
ar.set("A32", "Payment"), ar.set("B32", -P, MONEY, f="-PMT(B30/12,B31,B29)")
ar.set("D29", "Rate", HDR), ar.set("E29", -P, MONEY, f="B32")
for i, rate in enumerate((0.03, 0.04, 0.05, 0.06)):
    ar.set(f"D{30 + i}", rate, S.xf(num=9)), ar.set(f"E{30 + i}", -pmt(rate / 12, 60, 20000), MONEY)
ar.set("E30", ar.value(30, 5), MONEY, "", t="dataTable", ref="E30:E33", dt2D=0, dtr=0, r1="B30")
ar.set("A35", -P, MONEY, f="-PMT(B30/12,B31,B29)")
months = (24, 36, 48, 60)
ar.row("B35", months, BOLD)
for i, rate in enumerate((0.03, 0.05, 0.07)):
    ar.set(f"A{36 + i}", rate, S.xf(num=9))
    for j, mm in enumerate(months):
        ar.set(a1(36 + i, 2 + j), -pmt(rate / 12, mm, 20000), MONEY)
ar.set("B36", ar.value(36, 2), MONEY, "", t="dataTable", ref="B36:E38", dt2D=1, dtr=1, r1="B31", r2="B30")
ar.set("F35", "Months across, rate down", NOTE)

# ---------------------------------------------------------------- names, iteration
nm = Sheet("Names and iteration", "Defined names and iterative calculation", [
    "workbook names", "sheet-scoped names", "a scoped name that hides a workbook name", "constant and formula names", "a relative name", "a hidden name", "name comments", "a LAMBDA name", "circular references with iterative calculation"], [30, 18, 18, 58], tab=5)
nm.row("A4", ["Item", "Quantity"], HDR)
for i, (label, val) in enumerate(zip(("Spoons", "Forks", "Knives", "Plates"), (12, 8, 10, 20)), 5):
    nm.row(f"A{i}", [label, val])
nm.row("A10", ["Case", "Result", "Formula"], HDR)


def name(n_, ref, sheet=None, **kw):
    at = att(name=n_, comment=kw.get("comment"), localSheetId=sheet, hidden=kw.get("hidden"))
    NAMES.append(((n_.lower(), -1 if sheet is None else sheet), f"<definedName{at}>{escape(fx(ref))}</definedName>"))


name("Quantities", "'Names and iteration'!$B$5:$B$8", comment="Four quantities")
name("TaxRate", "0.19"), name("Greeting", '"Hello"'), name("QuantityTotal", "SUM(Quantities)")
name("Local_Value", "'Names and iteration'!$B$5"), name("Local_Value", "'Names and iteration'!$B$8", nm.n - 1)
name("CellToTheRight", "'Names and iteration'!B1"), name("Hidden_Name", "'Names and iteration'!$B$6", hidden=1), name("Twice", "LAMBDA(_xlpm.x,_xlpm.x*2)")
name("Named_List", "{1,2,3,4}")
for i, (label, form, val) in enumerate([
    ("Range name", "SUM(Quantities)", 50), ("Formula name", "QuantityTotal/4", 12.5), ("Constant name", "100*TaxRate", 19), ("Text name", 'Greeting&"!"', "Hello!"), ("Sheet-scoped name wins", "Local_Value", 20),
    ("Hidden name", "Hidden_Name", 8), ("Array name", "SUM(Named_List)", 10), ("LAMBDA name", "Twice(21)", 42)], 11):
    nm.set(f"A{i}", label), nm.set(f"B{i}", val, f=form), nm.set(f"C{i}", "=" + form, MONO)
nm.set("A19", 5, f="CellToTheRight"), nm.set("B19", 5), nm.set("C19", "A19 uses a relative name for the cell to its right", NOTE)
nm.set("A21", "Iterative calculation (100 steps, change 0.000000001)", SUB)
nm.set("A22", "Fee is 10% of the total"), nm.set("B22", 100)
nm.set("A23", "Fee"), nm.set("B23", 100 / 9, f="0.1*B24"), nm.set("A24", "Total including the fee"), nm.set("B24", 1000 / 9, f="B22+B23")
nm.set("C24", "B23 and B24 need each other and settle at 11.11 and 111.11", NOTE)

# ---------------------------------------------------------------- conditional formatting
RED, GREEN, YELLOW = (S.dxf(f'<font><color rgb="FF{a_}"/></font><fill><patternFill><bgColor rgb="FF{b_}"/></patternFill></fill>')
                      for a_, b_ in (("9C0006", "FFC7CE"), ("006100", "C6EFCE"), ("9C5700", "FFEB9C")))
BOLDX = S.dxf('<font><b/><i/><strike/></font><numFmt numFmtId="400" formatCode="0.0&quot; !&quot;"/>')
FRAMED = S.dxf('<border><left style="thin"><color rgb="FFC8553D"/></left><right style="thin"><color rgb="FFC8553D"/></right><top style="thin"><color rgb="FFC8553D"/></top><bottom style="thin"><color rgb="FFC8553D"/></bottom></border>')
cf = Sheet("Conditional formats", "Conditional formatting", [
    "cell value rules", "text rules", "blanks and errors", "duplicates and unique values", "top and bottom ranks", "above and below average, standard deviation", "date period", "formula rules for whole rows", "stop if true and priorities", "number format, font and border in a rule",
    "two- and three-colour scales", "data bars", "nine icon sets", "reversed and icon-only sets", "several ranges in one rule"], [13] * 10, tab=6)
VALS = [3, 8, 12, 15, 21, 27, 34, 40]
blocks = [
    ("> 20", VALS, lambda s_: s_.add_cf("A6:A13", "cellIs", "<formula>20</formula>", dxfId=RED, operator="greaterThan"), "last 4 red"),
    ("10 to 25", VALS, lambda s_: s_.add_cf("B6:B13", "cellIs", "<formula>10</formula><formula>25</formula>", dxfId=GREEN, operator="between"), "12, 15, 21 green"),
    ("not 15", VALS, lambda s_: s_.add_cf("C6:C13", "cellIs", "<formula>15</formula>", dxfId=YELLOW, operator="notEqual"), "all but 15"),
    ("has an", ["pan", "pot", "can", "cup", "ant", "tan", "jug", "fan"], lambda s_: s_.add_cf("D6:D13", "containsText", '<formula>NOT(ISERROR(SEARCH("an",D6)))</formula>', dxfId=GREEN, operator="containsText", text="an"), "5 green"),
    ("begins p", ["pan", "pot", "can", "cup", "ant", "tan", "jug", "fan"], lambda s_: s_.add_cf("E6:E13", "beginsWith", '<formula>LEFT(E6,LEN("p"))="p"</formula>', dxfId=RED, operator="beginsWith", text="p"), "first 2 red"),
    ("ends n", ["pan", "pot", "can", "cup", "ant", "tan", "jug", "fan"], lambda s_: s_.add_cf("F6:F13", "endsWith", '<formula>RIGHT(F6,LEN("n"))="n"</formula>', dxfId=YELLOW, operator="endsWith", text="n"), "4 yellow"),
    ("duplicate", [1, 2, 2, 3, 4, 4, 5, 6], lambda s_: s_.add_cf("G6:G13", "duplicateValues", dxfId=RED), "2 and 4 red"),
    ("unique", [1, 2, 2, 3, 4, 4, 5, 6], lambda s_: s_.add_cf("H6:H13", "uniqueValues", dxfId=GREEN), "1, 3, 5, 6"),
    ("blank, error", [1, None, Err("#N/A"), 4, None, 6, Err("#DIV/0!"), 8], lambda s_: (s_.add_cf("I6:I13", "containsBlanks", "<formula>LEN(TRIM(I6))=0</formula>", dxfId=YELLOW), s_.add_cf("I6:I13", "containsErrors", "<formula>ISERROR(I6)</formula>", dxfId=RED)), "2 and 2"),
    ("last 7 days", None, lambda s_: s_.add_cf("J6:J13", "timePeriod", "<formula>AND(TODAY()-FLOOR(J6,1)&lt;=6,FLOOR(J6,1)&lt;=TODAY())</formula>", dxfId=GREEN, timePeriod="last7Days"), "none in fixed dates")]


def cf_block(sheet, top, items):
    for i, (label, vals, add, want) in enumerate(items):
        c = col(i + 1)
        sheet.set(f"{c}{top}", label, HDR), sheet.set(f"{c}{top + 9}", want, NOTE)
        for k in range(8):
            if vals is None:
                sheet.set(f"{c}{top + 1 + k}", serial(2026, 1, 1) + k, DATE)
            elif vals[k] is not None:
                sheet.set(f"{c}{top + 1 + k}", vals[k])
        add(sheet)


cf.set("A4", "Highlight rules, with the expected cells below each block", SUB)
cf_block(cf, 5, blocks)
rk = lambda ref, **kw: (lambda s_: s_.add_cf(ref, "top10", dxfId=GREEN, **kw))
av = lambda ref, **kw: (lambda s_: s_.add_cf(ref, "aboveAverage", dxfId=YELLOW, **kw))
cf_block(cf, 16, [
    ("top 3", VALS, rk("A17:A24", rank=3), "27, 34, 40"), ("bottom 2", VALS, rk("B17:B24", rank=2, bottom=1), "3, 8"), ("top 25%", VALS, rk("C17:C24", rank=25, percent=1), "34, 40"),
    ("above avg", VALS, av("D17:D24"), "mean 20: 21 to 40"), ("below avg", VALS, av("E17:E24", aboveAverage=0), "3 to 15"), ("1 std above", VALS, av("F17:F24", stdDev=1), "34, 40"),
    ("formula", VALS, lambda s_: s_.add_cf("G17:G24", "expression", "<formula>MOD(ROW(),2)=0</formula>", dxfId=GREEN), "even rows"),
    ("stop if true", VALS, lambda s_: (s_.add_cf("H17:H24", "cellIs", "<formula>10</formula>", dxfId=YELLOW, operator="lessThan", stopIfTrue=1), s_.add_cf("H17:H24", "cellIs", "<formula>30</formula>", dxfId=RED, operator="lessThan")), "2 yellow, 4 red"),
    ("format", VALS, lambda s_: s_.add_cf("I17:I24", "cellIs", "<formula>30</formula>", dxfId=BOLDX, operator="greaterThanOrEqual"), "34.0 !, 40.0 !"),
    ("border", VALS, lambda s_: s_.add_cf("J17:J18 J21:J22", "cellIs", "<formula>0</formula>", dxfId=FRAMED, operator="greaterThan"), "two ranges")])


def cfvo(*items):
    return "".join(f"<cfvo{att(type=k, val=v_)}/>" for k, v_ in items)


scale = lambda ref, cv, cols_: (lambda s_: s_.add_cf(ref, "colorScale", f'<colorScale>{cfvo(*cv)}{"".join(color(c) for c in cols_)}</colorScale>'))
bar = lambda ref, cv, c, **kw: (lambda s_: s_.add_cf(ref, "dataBar", f"<dataBar{att(**kw)}>{cfvo(*cv)}{color(c)}</dataBar>"))
icon = lambda ref, iset, n_, **kw: (lambda s_: s_.add_cf(ref, "iconSet", f'<iconSet{att(iconSet=iset, **kw)}>{cfvo(*[("percent", round(100 * k / n_)) for k in range(n_)])}</iconSet>'))
cf.set("A27", "Colour scales and data bars", SUB)
cf_block(cf, 28, [
    ("2 colours", VALS, scale("A29:A36", [("min", None), ("max", None)], ["FFFFFF", "0B6E69"]), ""), ("3 colours", VALS, scale("B29:B36", [("min", None), ("percentile", 50), ("max", None)], ["F8696B", "FFEB84", "63BE7B"]), ""),
    ("numbers", VALS, scale("C29:C36", [("num", 10), ("num", 30)], ["FFF2CC", "C8553D"]), "10 to 30"), ("theme", VALS, scale("D29:D36", [("percent", 10), ("percent", 90)], [0, 4]), "10% to 90%"),
    ("formula", VALS, scale("E29:E36", [("formula", "$A$30"), ("formula", "$A$34")], ["FFFFFF", "7F6BB3"]), "8 to 27"), ("bar", VALS, bar("F29:F36", [("min", None), ("max", None)], "638EC6"), ""),
    ("bar 0 to 50", VALS, bar("G29:G36", [("num", 0), ("num", 50)], "FF9A3C", minLength=0, maxLength=100), ""), ("bar only", VALS, bar("H29:H36", [("min", None), ("max", None)], "0B6E69", showValue=0), "no numbers")])
cf.set("A39", "Icon sets", SUB)
sets = [("3TrafficLights1", 3, {}), ("3Arrows", 3, {}), ("3Flags", 3, {}), ("3Symbols2", 3, dict(reverse=1)), ("4Rating", 4, {}), ("4RedToBlack", 4, {}), ("5Quarters", 5, {}), ("5ArrowsGray", 5, {}), ("3Signs", 3, dict(showValue=0))]
cf_block(cf, 40, [(nm_[1:] if len(nm_) < 13 else "Lights1", VALS, icon(f"{col(i + 1)}41:{col(i + 1)}48", nm_, k, **kw), "reversed" if "reverse" in kw else "icon only" if "showValue" in kw else "") for i, (nm_, k, kw) in enumerate(sets)])
cf.set("A51", "Row rule: rows with a stock below 10", SUB)
cf.row("A52", ["Item", "Stock", "Place"], HDR)
cf.table("A53", [["Spoon", 4, "Drawer"], ["Fork", 14, "Drawer"], ["Pan", 2, "Shelf"]])
cf.add_cf("A53:C55", "expression", "<formula>$B53&lt;10</formula>", dxfId=RED)

# ---------------------------------------------------------------- x14 conditional formatting
cx = Sheet("Conditional formats 2010", "Conditional formatting, 2010 extensions", [
    "data bars with a negative side", "axis in the middle and none", "bar border and solid fill", "right-to-left bars", "automatic minimum and maximum", "three newer icon sets", "a custom icon mix with an empty icon", "a rule that refers to another sheet"], [15] * 8, tab=6)
MIX = [-20, -8, -3, 0, 5, 12, 25, 30]
x14cf = []


def bar14(ref, c, kw, kids):
    g = guid("bar " + ref)
    cx.add_cf(ref, "dataBar", f'<dataBar><cfvo type="min"/><cfvo type="max"/>{color(c)}</dataBar><extLst><ext uri="{{B025F937-C7B1-47D3-B67F-A62EFF666E3E}}" xmlns:x14="{X14}"><x14:id>{g}</x14:id></ext></extLst>')
    x14cf.append(f'<x14:conditionalFormatting xmlns:xm="{XM}"><x14:cfRule type="dataBar" id="{g}"><x14:dataBar{att(**kw)}><x14:cfvo type="autoMin"/><x14:cfvo type="autoMax"/>'
                 + "".join(f'<x14:{k} rgb="FF{v_}"/>' for k, v_ in kids) + f"</x14:dataBar></x14:cfRule><xm:sqref>{ref}</xm:sqref></x14:conditionalFormatting>")


def icon14(ref, iset, limits, extra="", icons=()):
    x14cf.append(f'<x14:conditionalFormatting xmlns:xm="{XM}"><x14:cfRule type="iconSet" priority="{next(cx.priority)}" id="{guid("icon " + ref)}"><x14:iconSet iconSet="{iset}"{extra}>'
                 + "".join(f'<x14:cfvo type="{k}"><xm:f>{v_}</xm:f></x14:cfvo>' for k, v_ in limits) + "".join(f'<x14:cfIcon iconSet="{a_}" iconId="{b_}"/>' for a_, b_ in icons)
                 + f"</x14:iconSet></x14:cfRule><xm:sqref>{ref}</xm:sqref></x14:conditionalFormatting>")


cx.set("A4", "Negative data bars", SUB)
base = [("negativeFillColor", "C8553D"), ("axisColor", "000000")]
cf_block(cx, 5, [
    ("automatic axis", MIX, lambda s_: bar14("A6:A13", "638EC6", dict(minLength=0, maxLength=100), base), ""), ("middle axis", MIX, lambda s_: bar14("B6:B13", "0B6E69", dict(minLength=0, maxLength=100, axisPosition="middle"), base), ""),
    ("no axis", MIX, lambda s_: bar14("C6:C13", "FF9A3C", dict(minLength=0, maxLength=100, negativeBarColorSameAsPositive=1, axisPosition="none"), []), ""),
    ("solid, border", MIX, lambda s_: bar14("D6:D13", "7F6BB3", dict(minLength=0, maxLength=100, border=1, gradient=0, negativeBarBorderColorSameAsPositive=0), [("borderColor", "3B2F63"), ("negativeFillColor", "C8553D"), ("negativeBorderColor", "7A2E1D"), ("axisColor", "000000")]), ""),
    ("right to left", MIX, lambda s_: bar14("E6:E13", "638EC6", dict(minLength=0, maxLength=100, direction="rightToLeft"), base), "")])
cx.set("A16", "Newer icon sets", SUB)
p3, p5 = [("percent", 0), ("percent", 33), ("percent", 67)], [("percent", k) for k in (0, 20, 40, 60, 80)]
cf_block(cx, 17, [("3 stars", VALS, lambda s_: icon14("A18:A25", "3Stars", p3), ""), ("3 triangles", VALS, lambda s_: icon14("B18:B25", "3Triangles", p3), ""), ("5 boxes", VALS, lambda s_: icon14("C18:C25", "5Boxes", p5), ""),
                  ("custom mix", VALS, lambda s_: icon14("D18:D25", "3TrafficLights1", [("percent", 0), ("num", 10), ("num", 30)], ' custom="1"', [("3Flags", 0), ("NoIcons", 0), ("3Symbols2", 2)]), "flag, none, tick"),
                  ("other sheet", VALS, lambda s_: x14cf.append(f'<x14:conditionalFormatting xmlns:xm="{XM}"><x14:cfRule type="cellIs" priority="{next(cx.priority)}" operator="greaterThan" id="{guid("cross")}"><xm:f>\'North stock\'!$B$6</xm:f><x14:dxf><font><b/><color rgb="FF9C0006"/></font><fill><patternFill><bgColor rgb="FFFFC7CE"/></patternFill></fill></x14:dxf></x14:cfRule><xm:sqref>E18:E25</xm:sqref></x14:conditionalFormatting>'), "over 12: 15 to 40")])
cx.ext.append(f'<ext uri="{{78C0D931-6437-407d-A8EE-F0AAD7539E65}}" xmlns:x14="{X14}"><x14:conditionalFormattings>{"".join(x14cf)}</x14:conditionalFormattings></ext>')

# ---------------------------------------------------------------- data validation
dv = Sheet("Data validation", "Data validation", [
    "list from text, range, name and another sheet", "whole and decimal numbers", "dates and times", "text length", "custom formula", "dependent list with INDIRECT", "stop, warning and information alerts", "input messages", "a list without the arrow", "invalid cells already present", "one rule on two ranges"], [38, 20, 60], tab=6)
dv.row("A4", ["Rule", "Input", "Note"], HDR)
INPUT = S.xf(fill=solid("FFF8E1"), b=BOX)
msg = dict(allowBlank=1, showInputMessage=1, showErrorMessage=1)
rules = [
    ("List typed into the rule", "Soup", "Soup, Bread, Tea", lambda s_: dv.add_dv(s_, '"Soup,Bread,Tea"', type="list", promptTitle="Pick a dish", prompt="Soup, Bread or Tea", errorTitle="Not on the menu", error="Pick one from the list.", **msg)),
    ("List from a range", "Fork", "From F5:F8", lambda s_: dv.add_dv(s_, "$F$5:$F$8", type="list", **msg)), ("List from a name", "Red", "From the name Colours on the hidden sheet", lambda s_: dv.add_dv(s_, "Colours", type="list", **msg)),
    ("List from another sheet (2010 extension)", "Red", "Direct reference to the hidden sheet", None), ("List without the arrow", "Soup", "showDropDown=1 hides the arrow", lambda s_: dv.add_dv(s_, '"Soup,Bread"', type="list", showDropDown=1, **msg)),
    ("Dependent list", "Red", "The name Colours, found through INDIRECT", lambda s_: dv.add_dv(s_, 'INDIRECT("Colours")', type="list", **msg)),
    ("Whole number 1 to 10", 5, "Stop", lambda s_: dv.add_dv(s_, "1", "10", type="whole", errorTitle="Out of range", error="Whole numbers from 1 to 10 only.", **msg)), ("Whole number, invalid content", 99, "Breaks its rule on purpose", lambda s_: dv.add_dv(s_, "1", "10", type="whole", **msg)),
    ("Decimal, not negative", 2.5, "Warning", lambda s_: dv.add_dv(s_, "0", type="decimal", operator="greaterThanOrEqual", errorStyle="warning", errorTitle="Negative?", error="Usually this is zero or more.", **msg)),
    ("Date in 2026", serial(2026, 3, 15), "Information", lambda s_: dv.add_dv(s_, str(serial(2026)), str(serial(2026, 12, 31)), type="date", errorStyle="information", error="The date is not in 2026.", **msg)),
    ("Time before noon", 0.375, "Stop", lambda s_: dv.add_dv(s_, "0.5", type="time", operator="lessThan", **msg)), ("Text up to 5 characters", "short", "Stop", lambda s_: dv.add_dv(s_, "5", type="textLength", operator="lessThanOrEqual", **msg)),
    ("Custom formula: starts with K", "Kettle", 'EXACT(LEFT(B17,1),"K")', lambda s_: dv.add_dv(s_, 'EXACT(LEFT(B17,1),"K")', type="custom", **msg)), ("Two ranges, not equal to 13", 12, "Same rule on B18 and B20:B21", lambda s_: dv.add_dv(s_ + " B20:B21", "13", type="whole", operator="notEqual", **msg)),
    ("Input message only", None, "No restriction, only a prompt", lambda s_: dv.add_dv(s_, showInputMessage=1, promptTitle="Any value", prompt="Type what you like."))]
for i, (label, val, note, add) in enumerate(rules, 5):
    dv.set(f"A{i}", label), dv.set(f"C{i}", note, NOTE)
    dv.set(f"B{i}", val, S.xf(fill=solid("FFF8E1"), b=BOX, num="yyyy-mm-dd") if "Date" in label else S.xf(fill=solid("FFF8E1"), b=BOX, num=20) if "Time" in label else INPUT)
    if add:
        add(f"B{i}")
dv.set("A20", "Second range of the rule above"), dv.set("B20", 14, INPUT), dv.set("B21", 15, INPUT)
dv.set("F4", "Cutlery", HDR), dv.table("F5", [["Fork"], ["Knife"], ["Spoon"], ["Ladle"]])
dv.ext.append(f'<ext uri="{{CCE6A557-97BC-4b89-ADB6-D9C93CAAB3DF}}" xmlns:x14="{X14}"><x14:dataValidations xmlns:xm="{XM}" count="1"><x14:dataValidation type="list" allowBlank="1" showInputMessage="1" showErrorMessage="1"><x14:formula1><xm:f>\'Lookup data\'!$A$5:$A$8</xm:f></x14:formula1><xm:sqref>B8</xm:sqref></x14:dataValidation></x14:dataValidations></ext>')

# ---------------------------------------------------------------- tables
TABLES = itertools.count(1)


def table(sheet, ref, name_, columns, style, header=1, totals=0, flt=True, inner="", info="", extra=None, attrs=""):
    """columns: list of (name, attributes, inner xml). ref includes the header and totals rows."""
    n_ = next(TABLES)
    a_, b_ = ref.split(":")
    if flt and header:
        fr = f"{a_}:{a1(rc(b_)[0] - totals, rc(b_)[1])}"
        inner = f'<autoFilter ref="{fr}">{extra or ""}</autoFilter>' + inner
    x = f'<table xmlns="{NS}"{att(id=n_, name=name_, displayName=name_, ref=ref, headerRowCount=None if header else 0, totalsRowCount=totals or None, totalsRowShown=None if totals else 0)}{attrs}>{inner}'
    x += f'<tableColumns count="{len(columns)}">' + "".join(f"<tableColumn{att(id=i, name=c[0], **c[1])}" + (f">{c[2]}</tableColumn>" if c[2] else "/>") for i, c in enumerate(columns, 1)) + "</tableColumns>"
    x += (f'<tableStyleInfo{att(name=style)}{info or att(showFirstColumn=0, showLastColumn=0, showRowStripes=1, showColumnStripes=0)}/>') + "</table>"
    part(f"xl/tables/table{n_}.xml", x, CT_SML + "table+xml")
    sheet.tables.append(n_)


tb = Sheet("Tables", "Tables and structured references", [
    "header row and filter buttons", "calculated column", "totals row with a label, sum and average", "custom totals formula", "structured references", "special characters in column names", "built-in light, medium and dark styles", "an own table style", "row and column stripes", "first and last column", "a table without header row", "a differential format on one column"],
    [18, 12, 12, 14, 4, 18, 12, 12, 14], tab=7)
SALES = [("Soup", 12, 4.5), ("Bread", 30, 2.2), ("Tea", 18, 1.8), ("Cake", 7, 3.9)]
amounts = [round(a_ * b_, 10) for _, a_, b_ in SALES]
tb.row("A4", ["Item", "Qty", "Price", "Amount"])
for i, (it, qty, pr) in enumerate(SALES, 5):
    tb.row(f"A{i}", [it, qty, pr], [0, 0, MONEY]), tb.set(f"D{i}", amounts[i - 5], MONEY, f="Sales[[#This Row],[Qty]]*Sales[[#This Row],[Price]]")
tot = sum(amounts)
tb.set("A9", "Total"), tb.set("B9", 67, f="SUBTOTAL(109,Sales[Qty])"), tb.set("C9", sum(x[2] for x in SALES) / 4, MONEY, f="SUBTOTAL(101,Sales[Price])"), tb.set("D9", tot * 1.19, MONEY, f="SUM(Sales[Amount])*(1+TaxRate)")
table(tb, "A4:D9", "Sales", [("Item", dict(totalsRowLabel="Total"), ""), ("Qty", dict(totalsRowFunction="sum"), ""), ("Price", dict(totalsRowFunction="average"), ""),
                             ("Amount", dict(totalsRowFunction="custom"), "<calculatedColumnFormula>Sales[[#This Row],[Qty]]*Sales[[#This Row],[Price]]</calculatedColumnFormula><totalsRowFormula>SUM(Sales[Amount])*(1+TaxRate)</totalsRowFormula>")], "TableStyleMedium2", totals=1)
tb.row("F4", ["Name [short]", "Size #1", "It's 'x'", "Share, %"])
tb.table("F5", [["alpha", 1, 10, 0.25], ["beta", 2, 20, 0.35], ["gamma", 3, 30, 0.4]], [0, 0, 0, S.xf(num=9)])
table(tb, "F4:I7", "Odd_Names", [(c_, {}, "") for c_ in ("Name [short]", "Size #1", "It's 'x'", "Share, %")], "TableStyleLight9", info=att(showFirstColumn=1, showLastColumn=1, showRowStripes=0, showColumnStripes=1))
tb.set("A12", "Structured references", SUB)
for i, (form, val) in enumerate([
    ("SUM(Sales[Amount])", tot), ("SUM(Sales[[Qty]:[Price]])", 67 + sum(x[2] for x in SALES)), ("ROWS(Sales)", 4), ("ROWS(Sales[#All])", 6), ("Sales[[#Headers],[Price]]", "Price"), ("Sales[[#Totals],[Qty]]", 67),
    ("COLUMNS(Sales[#Headers])", 4), ("INDEX(Sales[Item],MATCH(MAX(Sales[Amount]),Sales[Amount],0))", "Bread"), ("SUM(Odd_Names[Size '#1])", 6), ("SUM(Odd_Names[It''s ''x''])", 60), ("SUM(Odd_Names[Share, %])", 1.0)], 13):
    tb.set(f"A{i}", val, f=form), tb.set(f"B{i}", "=" + form, MONO)
for top, left, nme, sty, kw in ((26, "A", "Dark_One", "TableStyleDark3", {}), (26, "F", "Own_Style", "Kitchen Table", {}), (33, "F", "No_Style", None, {})):
    c0 = rc(left + "1")[1]
    tb.table(f"{left}{top}", [["Key", "One", "Two", "Three"], ["r1", 1, 2, 3], ["r2", 4, 5, 6], ["r3", 7, 8, 9]])
    table(tb, f"{left}{top}:{col(c0 + 3)}{top + 3}", nme, [("Key", {}, ""), ("One", {}, ""), ("Two", {}, ""), ("Three", {}, "")], sty, flt=nme != "Own_Style")
tb.set("A25", "Dark style", NOTE), tb.set("F25", "Own style, filter buttons off", NOTE), tb.set("F32", "No style", NOTE), tb.set("A32", "No header row, formats on table parts", NOTE)
HEADX = S.dxf('<font><b/><color rgb="FF0B6E69"/></font>')
tb.table("A33", [["r1", 1, 2, 3], ["r2", 4, 5, 6], ["r3", 7, 8, 9]])
table(tb, "A33:D35", "No_Header", [(f"Column{i}", dict(dataDxfId=HEADX) if i == 2 else {}, "") for i in range(1, 5)], "TableStyleMedium7", header=0)
dx = [S.dxf(x_) for x_ in ('<border><left style="thin"><color theme="5"/></left><right style="thin"><color theme="5"/></right><top style="thin"><color theme="5"/></top><bottom style="thin"><color theme="5"/></bottom></border>',
                           '<font><b/><color theme="0"/></font><fill><patternFill patternType="solid"><fgColor theme="5"/><bgColor theme="5"/></patternFill></fill>',
                           '<fill><patternFill patternType="solid"><fgColor theme="5" tint="0.8"/><bgColor theme="5" tint="0.8"/></patternFill></fill>', '<font><b/></font>')]
TABLE_STYLES = ('<tableStyles count="1" defaultTableStyle="TableStyleMedium2" defaultPivotStyle="PivotStyleLight16"><tableStyle name="Kitchen Table" pivot="0" count="4">'
                + "".join(f'<tableStyleElement type="{k}" dxfId="{v_}"/>' for k, v_ in zip(("wholeTable", "headerRow", "firstRowStripe", "firstColumn"), dx)) + "</tableStyle></tableStyles>")

# ---------------------------------------------------------------- filters
fl = Sheet("Filters and sorting", "Filters and sorting", [
    "sheet autofilter with a value list", "date group filter", "custom filter with two conditions", "wildcard filter", "top 3 filter", "above-average filter", "cell colour filter", "filter for blanks", "sort by two columns", "sort by cell colour", "rows hidden by a filter", "filter buttons switched off for a column"], [16, 14, 14, 14, 40], tab=7)
fl.row("A4", ["Fruit", "Date", "Count", "Shop"], HDR)
FR = [("Apple", serial(2026, 1, 5), 12, "North"), ("Pear", serial(2026, 1, 20), 7, "South"), ("Plum", serial(2026, 2, 3), 22, "North"), ("Apple", serial(2026, 2, 14), 30, "South"), ("Pear", serial(2025, 2, 1), 5, "North"), ("Fig", serial(2026, 2, 28), 9, "South")]
for i, row_ in enumerate(FR, 5):
    fl.row(f"A{i}", row_, [0, DATE, 0, 0])
    if not (row_[0] in ("Apple", "Fig", "Plum") and serial(2026, 2, 1) <= row_[1] < serial(2026, 3, 1)):
        fl.rows[i] = dict(hidden=1)
fl.x["autoFilter"] = ('<autoFilter ref="A4:D10"><filterColumn colId="0"><filters><filter val="Apple"/><filter val="Fig"/><filter val="Plum"/></filters></filterColumn>'
                      '<filterColumn colId="1"><filters><dateGroupItem year="2026" month="2" dateTimeGrouping="month"/></filters></filterColumn><filterColumn colId="3" hiddenButton="1"/></autoFilter>')
fl.sheetpr_attr = ' filterMode="1"'
fl.set("E4", "Sheet filter: Apple, Fig or Plum in February 2026", NOTE)
name("_xlnm._FilterDatabase", "'Filters and sorting'!$A$4:$D$10", fl.n - 1, hidden=1)
YFILL = S.xf(fill=solid("FFEB9C"))
YDX = S.dxf('<fill><patternFill patternType="solid"><fgColor rgb="FFFFEB9C"/><bgColor rgb="FFFFEB9C"/></patternFill></fill>')
WORDS2 = [("Spoon", 5), ("Soup", 11), ("Salt", 17), ("Pan", 23), (None, 29), ("Sieve", 35)]
filters = [
    ("Range", "Count 10 to 30", '<filterColumn colId="1"><customFilters and="1"><customFilter operator="greaterThanOrEqual" val="10"/><customFilter operator="lessThanOrEqual" val="30"/></customFilters></filterColumn>', lambda w, c, i: 10 <= c <= 30),
    ("Wildcard", "Word starts with S and is not Salt", '<filterColumn colId="0"><customFilters and="1"><customFilter val="S*"/><customFilter operator="notEqual" val="Salt"/></customFilters></filterColumn>', lambda w, c, i: bool(w) and w[0] == "S" and w != "Salt"),
    ("Top3", "Three largest counts", '<filterColumn colId="1"><top10 val="3" filterVal="23"/></filterColumn>', lambda w, c, i: c >= 23),
    ("AboveAverage", "Count above the average of 20", '<filterColumn colId="1"><dynamicFilter type="aboveAverage" val="20"/></filterColumn>', lambda w, c, i: c > 20),
    ("CellColour", "Yellow cells", f'<filterColumn colId="1"><colorFilter dxfId="{YDX}"/></filterColumn>', lambda w, c, i: i % 2 == 0), ("Blanks", "Blank words only", '<filterColumn colId="0"><filters blank="1"/></filterColumn>', lambda w, c, i: w is None)]
top = 13
for nme, note, xml, keep in filters:
    fl.row(f"A{top}", ["Word", "Count", "Position"]), fl.set(f"E{top}", f"{nme}: {note}", NOTE)
    for i, (w, c_) in enumerate(WORDS2):
        fl.row(f"A{top + 1 + i}", [w, c_, i + 1], [0, YFILL if nme == "CellColour" and i % 2 == 0 else 0, 0])
        if not keep(w, c_, i):
            fl.rows[top + 1 + i] = dict(hidden=1)
    table(fl, f"A{top}:C{top + 6}", "Filter_" + nme, [("Word", {}, ""), ("Count", {}, ""), ("Position", {}, "")], "TableStyleLight10", extra=xml)
    top += 9
fl.row(f"A{top}", ["Group", "Score", "Colour"]), fl.set(f"E{top}", "Sorted: yellow cells first, then group A to Z, then score high to low", NOTE)
srt = [("C", 1, 1), ("A", 9, 0), ("A", 4, 0), ("B", 8, 0), ("B", 2, 0), ("C", 5, 0)]
for i, (g_, s_, y_) in enumerate(srt, top + 1):
    fl.row(f"A{i}", [g_, s_, "yellow" if y_ else "none"], [0, 0, YFILL if y_ else 0])
rg = lambda c_: f"{c_}{top + 1}:{c_}{top + 6}"
table(fl, f"A{top}:C{top + 6}", "Sorted_Data", [("Group", {}, ""), ("Score", {}, ""), ("Colour", {}, "")], "TableStyleLight11",
      inner=f'<sortState ref="A{top + 1}:C{top + 6}"><sortCondition sortBy="cellColor" ref="{rg("C")}" dxfId="{YDX}"/><sortCondition ref="{rg("A")}"/><sortCondition descending="1" ref="{rg("B")}"/></sortState>')

# ---------------------------------------------------------------- pivot tables
pd_ = Sheet("Pivot source", "Pivot source data", ["source range of the pivot tables", "a pivot cache with records"], [14, 14, 14, 14, 14, 14], tab=8)
FIELDS = ["Region", "Product", "Quarter", "Channel", "Units", "Revenue"]
LISTS = [["East", "North", "South"], ["Bread", "Soup", "Tea"], ["Q1", "Q2"], ["Shop", "Web"]]
pd_.row("A4", FIELDS, HDR)
recs = []
for k, (a_, b_, c_) in enumerate(itertools.product(range(3), range(3), range(2))):
    units = (k * 7) % 11 + 3
    recs.append((a_, b_, c_, k % 2 if k % 5 else 1, units, units * (4, 9, 3)[b_]))
for i, x_ in enumerate(recs, 5):
    pd_.row(f"A{i}", [LISTS[j][x_[j]] for j in range(4)] + list(x_[4:]))
END = 4 + len(recs)
cache = f'<pivotCacheDefinition xmlns="{NS}" xmlns:r="{R}" r:id="rId1" refreshedBy="Alice Example" refreshedDate="{serial(2026, 1, 2)}" createdVersion="6" refreshedVersion="6" minRefreshableVersion="3" recordCount="{len(recs)}"><cacheSource type="worksheet"><worksheetSource ref="A4:F{END}" sheet="Pivot source"/></cacheSource><cacheFields count="6">'
for j, nme in enumerate(FIELDS):
    if j < 4:
        cache += f'<cacheField name="{nme}" numFmtId="0"><sharedItems count="{len(LISTS[j])}">' + "".join(f'<s v="{x_}"/>' for x_ in LISTS[j]) + "</sharedItems></cacheField>"
    else:
        cv = [x_[j] for x_ in recs]
        cache += f'<cacheField name="{nme}" numFmtId="0"><sharedItems containsSemiMixedTypes="0" containsString="0" containsNumber="1" containsInteger="1" minValue="{min(cv)}" maxValue="{max(cv)}"/></cacheField>'
part("xl/pivotCache/pivotCacheDefinition1.xml", cache + "</cacheFields></pivotCacheDefinition>", CT_SML + "pivotCacheDefinition+xml")
part("xl/pivotCache/pivotCacheRecords1.xml", f'<pivotCacheRecords xmlns="{NS}" count="{len(recs)}">' + "".join("<r>" + "".join(f'<x v="{v_}"/>' for v_ in x_[:4]) + f'<n v="{x_[4]}"/><n v="{x_[5]}"/></r>' for x_ in recs) + "</pivotCacheRecords>", CT_SML + "pivotCacheRecords+xml")
rel("xl/pivotCache/pivotCacheDefinition1.xml", "pivotCacheRecords", "pivotCacheRecords1.xml")

pv = Sheet("Pivot tables", "Pivot tables", [
    "nested row fields", "a column field", "a page filter", "subtotals", "grand totals", "compact form", "tabular form", "three data fields", "average and percent of total", "a pivot style with stripes", "cached records", "GETPIVOTDATA"], [18, 13, 13, 13, 4, 14, 14, 16, 14], tab=8)
PIVOTS = itertools.count(1)
sel = lambda **kw: [x_ for x_ in recs if all(kw.get("f" + str(j)) in (None, x_[j]) for j in range(4))]
rev = lambda **kw: sum(x_[5] for x_ in sel(**kw))


def pivot(name_, loc, body, attrs):
    n_ = next(PIVOTS)
    part(f"xl/pivotTables/pivotTable{n_}.xml", f'<pivotTableDefinition xmlns="{NS}" name="{name_}" cacheId="1" applyNumberFormats="0" applyBorderFormats="0" applyFontFormats="0" applyPatternFormats="0" applyAlignmentFormats="0" applyWidthHeightFormats="1" dataCaption="Values" updatedVersion="6" minRefreshableVersion="3" useAutoFormatting="1" itemPrintTitles="1" createdVersion="6" indent="0"{attrs}>{loc}{body}</pivotTableDefinition>', CT_SML + "pivotTable+xml")
    rel(f"xl/pivotTables/pivotTable{n_}.xml", "pivotCacheDefinition", "../pivotCache/pivotCacheDefinition1.xml")
    pv.rel("pivotTable", f"../pivotTables/pivotTable{n_}.xml")


items = lambda k: f'<items count="{k + 1}">' + "".join(f'<item x="{j}"/>' for j in range(k)) + '<item t="default"/></items>'
xv = lambda j: f'<x v="{j}"/>' if j else "<x/>"
pv.row("A4", ["Channel", "(All)"])
pv.row("A6", ["Sum of Revenue", "Column Labels"]), pv.row("A7", ["Row Labels", "Q1", "Q2", "Grand Total"])
r, ri = 8, ""
PB, PI = BOLD, S.xf(align=dict(horizontal="left", indent=1))
for a_ in range(3):
    pv.row(f"A{r}", [LISTS[0][a_], rev(f0=a_, f2=0), rev(f0=a_, f2=1), rev(f0=a_)], PB)
    ri += f"<i>{xv(a_)}</i>"
    for b_ in range(3):
        r += 1
        pv.row(f"A{r}", [LISTS[1][b_], rev(f0=a_, f1=b_, f2=0), rev(f0=a_, f1=b_, f2=1), rev(f0=a_, f1=b_)], [PI, 0, 0, 0])
        ri += f'<i r="1">{xv(b_)}</i>'
    r += 1
pv.row(f"A{r}", ["Grand Total", rev(f2=0), rev(f2=1), rev()], PB)
GT = r
pivot("RevenueByRegion", f'<location ref="A6:D{r}" firstHeaderRow="1" firstDataRow="2" firstDataCol="1" rowPageCount="1" colPageCount="1"/>',
      f'<pivotFields count="6"><pivotField axis="axisRow" showAll="0">{items(3)}</pivotField><pivotField axis="axisRow" showAll="0">{items(3)}</pivotField><pivotField axis="axisCol" showAll="0">{items(2)}</pivotField><pivotField axis="axisPage" showAll="0">{items(2)}</pivotField><pivotField showAll="0"/><pivotField dataField="1" showAll="0"/></pivotFields>'
      f'<rowFields count="2"><field x="0"/><field x="1"/></rowFields><rowItems count="13">{ri}<i t="grand"><x/></i></rowItems><colFields count="1"><field x="2"/></colFields><colItems count="3"><i><x/></i><i><x v="1"/></i><i t="grand"><x/></i></colItems>'
      '<pageFields count="1"><pageField fld="3" hier="-1"/></pageFields><dataFields count="1"><dataField name="Sum of Revenue" fld="5" baseField="0" baseItem="0"/></dataFields>'
      '<pivotTableStyleInfo name="PivotStyleMedium9" showRowHeaders="1" showColHeaders="1" showRowStripes="1" showColStripes="0" showLastColumn="1"/>', ' outline="1" outlineData="1" multipleFieldFilters="0"')
pv.row("F6", ["Product", "Units sold", "Average revenue", "Share"])
PCT = S.xf(num=10)
for i in range(4):
    kw = dict(f1=i) if i < 3 else {}
    s_ = sel(**kw)
    pv.row(f"F{7 + i}", [(LISTS[1] + ["Grand Total"])[i], sum(x_[4] for x_ in s_), sum(x_[5] for x_ in s_) / len(s_), rev(**kw) / rev()], [0, 0, MONEY, PCT])
tabular = lambda extra="", inner="": f'<pivotField{extra} compact="0" outline="0" showAll="0"' + (f">{inner}</pivotField>" if inner else "/>")
pivot("ProductSummary", '<location ref="F6:I10" firstHeaderRow="0" firstDataRow="1" firstDataCol="1"/>',
      f'<pivotFields count="6">{tabular()}{tabular(chr(32) + "axis=" + chr(34) + "axisRow" + chr(34), items(3))}{tabular()}{tabular()}{tabular(" dataField=" + chr(34) + "1" + chr(34))}{tabular(" dataField=" + chr(34) + "1" + chr(34))}</pivotFields>'
      f'<rowFields count="1"><field x="1"/></rowFields><rowItems count="4">{"".join(f"<i>{xv(j)}</i>" for j in range(3))}<i t="grand"><x/></i></rowItems><colFields count="1"><field x="-2"/></colFields><colItems count="3"><i><x/></i><i i="1"><x v="1"/></i><i i="2"><x v="2"/></i></colItems>'
      f'<dataFields count="3"><dataField name="Units sold" fld="4" baseField="0" baseItem="0"/><dataField name="Average revenue" fld="5" subtotal="average" baseField="0" baseItem="0" numFmtId="4"/><dataField name="Share" fld="5" showDataAs="percentOfTotal" baseField="0" baseItem="0" numFmtId="10"/></dataFields>'
      '<pivotTableStyleInfo name="PivotStyleLight16" showRowHeaders="1" showColHeaders="1" showRowStripes="0" showColStripes="0" showLastColumn="1"/>', ' compact="0" compactData="0" gridDropZones="0" multipleFieldFilters="0"')
pv.set("F13", "GETPIVOTDATA", SUB)
pv.set("F14", rev(f0=1, f1=1), f='GETPIVOTDATA("Revenue",$A$6,"Region","North","Product","Soup")'), pv.set("G14", "North, Soup, both quarters", NOTE)
pv.set("F15", rev(), f='GETPIVOTDATA("Revenue",$A$6)'), pv.set("G15", "Grand total", NOTE)
pv.set("F16", True, f=f"F15=SUM('Pivot source'!F5:F{END})"), pv.set("G16", "Same as the source data", NOTE)

# ---------------------------------------------------------------- charts


def cx_txt(text, sz=None, c=None, b_=None, rot=None):
    return (f'<c:tx><c:rich><a:bodyPr{att(rot=rot)}/><a:p><a:pPr><a:defRPr/></a:pPr><a:r><a:rPr lang="en-US"{att(sz=sz, b=b_)}>{dfill(c) if c else ""}</a:rPr>'
            f"<a:t>{escape(text)}</a:t></a:r></a:p></c:rich></c:tx>")


def ctitle(text, layout="", **kw):
    return f'<c:title>{cx_txt(text, **kw)}{layout}<c:overlay val="0"/></c:title>'


def sppr(fill="", line=""):
    return f"<c:spPr>{fill}{line}</c:spPr>"


def val(tag, x_):
    return f'<c:{tag} val="{int(x_) if isinstance(x_, bool) else x_}"/>'


def src(sheet, ref, tag, num=None, fmt="General"):
    """A c:cat, c:val, c:xVal... element with the reference and a cache read from the cells."""
    absref, vals = sheet.rng(ref)
    num = not any(isinstance(x_, str) for x_ in vals) if num is None else num
    pts = "".join(f'<c:pt idx="{i}"><c:v>{escape(repr(x_) if isinstance(x_, float) else str(x_))}</c:v></c:pt>' for i, x_ in enumerate(vals) if x_ is not None)
    k = "num" if num else "str"
    return (f"<c:{tag}><c:{k}Ref><c:f>{escape(absref)}</c:f><c:{k}Cache>" + (f"<c:formatCode>{escape(fmt)}</c:formatCode>" if num else "")
            + f'<c:ptCount val="{len(vals)}"/>{pts}</c:{k}Cache></c:{k}Ref></c:{tag}>')


SER_ORDER = {
    "bar": "invertIfNegative dPt dLbls trendline errBars cat val shape", "line": "marker dPt dLbls trendline errBars cat val smooth", "scatter": "marker dPt dLbls trendline errBars cat val smooth",
    "pie": "explosion dPt dLbls cat val", "area": "dPt dLbls trendline errBars cat val", "radar": "marker dPt dLbls cat val", "bubble": "invertIfNegative dPt dLbls trendline errBars cat val size bubble3D", "surface": "cat val"}


def ser(kind, i, sheet, title, cat, value, color_=None, pr=None, fmt="General", catfmt="General", size=None, order=None, **x_):
    tx = src(sheet, title, "tx", num=False) if title else ""
    if pr is None:
        c_ = color_ or i % 6 + 1
        pr = "" if kind == "surface" else sppr("", dline(c_, 2.25)) if kind in ("line", "radar") else sppr(dfill(c_))
    if kind in ("bar", "bubble"):
        x_.setdefault("invertIfNegative", val("invertIfNegative", 0))
    if cat:
        x_["cat"] = cat if cat.startswith("<") else src(sheet, cat, "xVal" if kind in ("scatter", "bubble") else "cat", fmt=catfmt)
    x_["val"] = src(sheet, value, "yVal" if kind in ("scatter", "bubble") else "val", fmt=fmt)
    if size:
        x_["size"] = src(sheet, size, "bubbleSize")
    assert not set(x_) - set(SER_ORDER[kind].split()), x_
    return f'<c:ser><c:idx val="{i}"/><c:order val="{i if order is None else order}"/>{tx}{pr}' + "".join(x_.get(k, "") for k in SER_ORDER[kind].split()) + "</c:ser>"


def dlbls(pos=None, v_=1, cat=0, ser_=0, pct_=0, sep=None, fmt=None, single="", leader=None):
    return ("<c:dLbls>" + single + (f'<c:numFmt formatCode="{q(fmt)}" sourceLinked="0"/>' if fmt else "") + (val("dLblPos", pos) if pos else "") + val("showLegendKey", 0) + val("showVal", v_) + val("showCatName", cat)
            + val("showSerName", ser_) + val("showPercent", pct_) + val("showBubbleSize", 0) + (f"<c:separator>{sep}</c:separator>" if sep else "") + (val("showLeaderLines", leader) if leader is not None else "") + "</c:dLbls>")


GRID = "<c:majorGridlines>" + sppr("", dline("D9D9D9", 0.75)) + "</c:majorGridlines>"


def axis(kind, id_, cross, pos, title="", grid=None, minor="", scaling="", rev_=False, fmt="General", delete=0, ticks="out", minticks="none", labels="nextTo", crosses="autoZero", tail=None, line=""):
    grid = (GRID if kind == "val" else "") if grid is None else grid
    lims = "".join(val(k, scaling[k]) for k in ("max", "min") if k in scaling) if scaling else ""
    log = val("logBase", scaling["log"]) if scaling and "log" in scaling else ""
    x_ = (f'<c:{kind}Ax><c:axId val="{id_}"/><c:scaling>{log}<c:orientation val="{"maxMin" if rev_ else "minMax"}"/>{lims}</c:scaling>' + val("delete", delete) + val("axPos", pos) + grid + minor
          + (ctitle(title, sz=900, b_=0) if title else "") + f'<c:numFmt formatCode="{q(fmt)}" sourceLinked="0"/>' + val("majorTickMark", ticks) + val("minorTickMark", minticks) + val("tickLblPos", labels)
          + line + val("crossAx", cross) + (val("crosses", crosses) if isinstance(crosses, str) else val("crossesAt", crosses)))
    if tail is None:
        tail = {"cat": val("auto", 1) + val("lblAlgn", "ctr") + val("lblOffset", 100) + val("noMultiLvlLbl", 0), "val": val("crossBetween", "between"), "ser": "", "date": val("auto", 1) + val("lblOffset", 100)}[kind]
    return x_ + tail + f"</c:{kind}Ax>"


CATVAL = axis("cat", 101, 102, "b") + axis("val", 102, 101, "l")
AX2, AX3 = val("axId", 101) + val("axId", 102), val("axId", 101) + val("axId", 102) + val("axId", 103)


def chart(title, plot, legend="b", view="", walls="", layout="", table_="", blanks="gap", space="", extra="", title_kw=None, only_visible=1, area=""):
    style = f'<mc:AlternateContent xmlns:mc="{MC}"><mc:Choice Requires="c14" xmlns:c14="http://schemas.microsoft.com/office/drawing/2007/8/2/chart"><c14:style val="102"/></mc:Choice><mc:Fallback><c:style val="2"/></mc:Fallback></mc:AlternateContent>'
    return (f'<c:chartSpace xmlns:c="{C}" xmlns:a="{A}" xmlns:r="{R}"><c:date1904 val="0"/><c:roundedCorners val="0"/>{style}<c:chart>' + (ctitle(title, **(title_kw or dict(sz=1200, b_=1))) if title else "")
            + val("autoTitleDeleted", 0 if title else 1) + view + walls + f'<c:plotArea>{layout or "<c:layout/>"}{plot}{table_}{area}</c:plotArea>'
            + (f'<c:legend><c:legendPos val="{legend}"/><c:overlay val="0"/></c:legend>' if legend else "") + val("plotVisOnly", only_visible) + val("dispBlanksAs", blanks) + "</c:chart>"
            + (space or sppr(dfill("FFFFFF"), dline("BFBFBF", 0.75))) + extra + '<c:printSettings><c:headerFooter/><c:pageMargins b="0.75" l="0.7" r="0.7" t="0.75" header="0.3" footer="0.3"/><c:pageSetup/></c:printSettings></c:chartSpace>')


def bars(sers, dir_="col", grouping="clustered", gap=80, overlap=None, labels="", tag="bar", more="", ax=AX2, vary=0):
    return f"<c:{tag}Chart>" + val("barDir", dir_) + val("grouping", grouping) + val("varyColors", vary) + "".join(sers) + labels + val("gapWidth", gap) + (val("overlap", overlap) if overlap is not None else "") + more + ax + f"</c:{tag}Chart>"


def lines(sers, grouping="standard", more=val("marker", 1), ax=AX2, tag="line"):
    return f"<c:{tag}Chart>" + val("grouping", grouping) + val("varyColors", 0) + "".join(sers) + more + ax + f"</c:{tag}Chart>"


def marker(sym, size=7, c_=None):
    return "<c:marker>" + val("symbol", sym) + (val("size", size) if sym != "none" else "") + (sppr(dfill(c_), dline("FFFFFF", 0.75)) if c_ else "") + "</c:marker>"


def place(dr, i, xml, descr, top=11, h=12, per=3, w=4):
    r_, c_ = top + i // per * (h + 1), 1 + i % per * w
    dr.two(a1(r_, c_), a1(r_ + h, c_ + w), dr.chart(xml, descr), offs=(4, 0, 0, 0))


ch = Sheet("Chart types", "Chart types", ["clustered column", "stacked bar", "100% stacked column", "line with markers", "smoothed line", "stacked area", "pie with an exploded slice", "doughnut with two rings", "scatter with lines", "bubble", "radar", "filled radar", "data labels", "legend positions", "chart titles", "alternative text"], [11] * 12, tab=9)
ch.row("A4", ["Month", "Soup", "Bread", "Tea", None, "x", "y", "Size"], HDR)
ch.table("A5", [["Jan", 12, 30, 18, None, 1, 4, 10], ["Feb", 15, 26, 20, None, 2, 7, 25], ["Mar", 9, 34, 25, None, 3.5, 5, 15], ["Apr", 20, 28, 14, None, 5, 9, 40], ["May", 24, 31, 10, None, 6, 6, 5]])
ch.set("E4", None)
dr = Drawing(ch)
three = lambda kind, **kw: [ser(kind, i, ch, f"{c_}4", "A5:A9", f"{c_}5:{c_}9", **kw) for i, c_ in enumerate("BCD")]
XY = axis("val", 101, 102, "b", grid="", tail=val("crossBetween", "midCat")) + axis("val", 102, 101, "l", tail=val("crossBetween", "midCat"))
expl = f'<c:dPt><c:idx val="1"/><c:bubble3D val="0"/><c:explosion val="18"/>{sppr(dfill(2))}</c:dPt>'
slices = "".join(f'<c:dPt><c:idx val="{i}"/><c:bubble3D val="0"/>{sppr(dfill(i + 1), dline("FFFFFF", 1))}</c:dPt>' if i != 1 else expl for i in range(5))
for i, (xml, descr) in enumerate([
    (chart("Clustered column", bars(three("bar", dLbls=dlbls("outEnd"))) + CATVAL), "Clustered columns for three products over five months"),
    (chart("Stacked bar", bars(three("bar"), "bar", "stacked", 60, 100) + axis("cat", 101, 102, "l", rev_=True) + axis("val", 102, 101, "t"), "r"), "Stacked bars, months from top to bottom"),
    (chart("100% stacked column", bars(three("bar", dLbls=dlbls("ctr")), "col", "percentStacked", 50, 100) + axis("cat", 101, 102, "b") + axis("val", 102, 101, "l", fmt="0%"), "t"), "Shares of three products"),
    (chart("Line with markers", lines([ser("line", i, ch, f"{c_}4", "A5:A9", f"{c_}5:{c_}9", marker=marker(m_, 8, i + 1), smooth=val("smooth", 0)) for i, (c_, m_) in enumerate(zip("BCD", ("circle", "square", "diamond")))]) + CATVAL), "Three lines with different markers"),
    (chart("Smoothed line, dashes", lines([ser("line", i, ch, f"{c_}4", "A5:A9", f"{c_}5:{c_}9", pr=sppr("", dline(i + 1, 2.25, d_, cap="rnd")), marker=marker("none"), smooth=val("smooth", 1)) for i, (c_, d_) in enumerate(zip("BCD", ("solid", "dash", "sysDot")))]) + CATVAL), "Three smoothed lines with dash styles"),
    (chart("Stacked area", lines(three("area"), "stacked", "", tag="area") + CATVAL), "Stacked areas"),
    (chart("Pie, one slice out", "<c:pieChart>" + val("varyColors", 1) + ser("pie", 0, ch, "C4", "A5:A9", "C5:C9", pr="", dPt=slices, dLbls=dlbls("outEnd", 0, 1, pct_=1, sep="; ", leader=1)) + val("firstSliceAng", 40) + "</c:pieChart>", ""), "Pie with category names and percentages"),
    (chart("Doughnut, two rings", "<c:doughnutChart>" + val("varyColors", 1) + "".join(ser("pie", i, ch, f"{c_}4", "A5:A9", f"{c_}5:{c_}9", pr="", dPt=slices.replace('<c:explosion val="18"/>', "")) for i, c_ in enumerate("BC")) + val("firstSliceAng", 0) + val("holeSize", 45) + "</c:doughnutChart>", "r"), "Two rings, soup inside and bread outside"),
    (chart("Scatter with lines", "<c:scatterChart>" + val("scatterStyle", "lineMarker") + val("varyColors", 0) + ser("scatter", 0, ch, "G4", "F5:F9", "G5:G9", pr=sppr("", dline(3, 1.5)), marker=marker("triangle", 9, 3), smooth=val("smooth", 0)) + AX2 + "</c:scatterChart>" + XY, ""), "Five points joined by lines"),
    (chart("Bubble", "<c:bubbleChart>" + val("varyColors", 0) + ser("bubble", 0, ch, "G4", "F5:F9", "G5:G9", size="H5:H9", pr=sppr(dfill(4, '<a:alpha val="60000"/>'), dline(4, 1)), bubble3D=val("bubble3D", 0)) + val("bubbleScale", 60) + val("showNegBubbles", 0) + val("sizeRepresents", "area") + AX2 + "</c:bubbleChart>" + XY, ""), "Five bubbles sized by column H"),
    (chart("Radar", "<c:radarChart>" + val("radarStyle", "marker") + val("varyColors", 0) + "".join(three("radar", marker=marker("circle", 5))) + AX2 + "</c:radarChart>" + axis("cat", 101, 102, "b", grid=GRID) + axis("val", 102, 101, "l", ticks="cross")), "Radar with three products"),
    (chart("Filled radar", "<c:radarChart>" + val("radarStyle", "filled") + val("varyColors", 0) + "".join(ser("radar", i, ch, f"{c_}4", "A5:A9", f"{c_}5:{c_}9", pr=sppr(dfill(i + 1, '<a:alpha val="55000"/>'))) for i, c_ in enumerate("BC")) + AX2 + "</c:radarChart>" + axis("cat", 101, 102, "b", grid=GRID) + axis("val", 102, 101, "l")), "Filled radar with two products")]):
    place(dr, i, xml, descr, top=11)

# ---------------------------------------------------------------- 3D, stock, surface
c3 = Sheet("Chart types 3D and stock", "3D, stock, surface and combined pie charts", ["3D clustered column", "3D column with a depth axis", "3D stacked cylinder bars", "cone and pyramid shapes", "3D line", "3D area", "3D pie", "3D surface", "contour", "high-low-close stock", "open-high-low-close stock with up and down bars", "pie of pie", "bar of pie", "walls and floor formats"], [11] * 12, tab=9)
c3.row("A4", ["Day", "Open", "High", "Low", "Close", None, "Spice", "Mon", "Tue", "Wed", "Thu"], HDR)
c3.set("F4", None)
c3.table("A5", [[serial(2026, 1, 5) + i, *x_] for i, x_ in enumerate([(20, 26, 18, 24), (24, 28, 21, 22), (22, 25, 17, 19), (19, 27, 19, 26), (26, 31, 24, 30)])], [DATE, 0, 0, 0, 0])
c3.table("G5", [["Salt", 5, 8, 12, 9], ["Pepper", 7, 11, 15, 10], ["Cumin", 4, 9, 18, 13], ["Mint", 3, 6, 10, 7], ["Basil", 2, 4, 6, 5]])
dr = Drawing(c3)
V3 = "<c:view3D>" + val("rotX", 15) + val("rotY", 20) + val("rAngAx", 1) + "</c:view3D>"
VP = "<c:view3D>" + val("rotX", 20) + val("rotY", 30) + val("depthPercent", 100) + val("rAngAx", 0) + val("perspective", 30) + "</c:view3D>"
WALLS = "".join(f'<c:{k}><c:thickness val="0"/>{sppr(dfill(c_))}</c:{k}>' for k, c_ in (("floor", "D9D9D9"), ("sideWall", "F7F7F7"), ("backWall", "FAFAFA")))
rows3 = lambda kind, k=3, **kw: [ser(kind, i, c3, f"G{5 + i}", "H4:K4", f"H{5 + i}:K{5 + i}", **kw) for i in range(k)]
SERAX = axis("ser", 103, 101, "b")
C3V = axis("cat", 101, 102, "b") + axis("val", 102, 101, "l")
shapes = [ser("bar", i, c3, f"G{5 + i}", "H4:K4", f"H{5 + i}:K{5 + i}", shape=val("shape", sh)) for i, sh in enumerate(("cone", "pyramid", "cylinder"))]
stock = lambda cols_, more: "<c:stockChart>" + "".join(ser("line", i, c3, f"{c_}4", "A5:A9", f"{c_}5:{c_}9", catfmt="yyyy-mm-dd", pr=sppr("", dline()), marker=marker("dash", 7, 2) if c_ == "E" else marker("none"), smooth=val("smooth", 0)) for i, c_ in enumerate(cols_)) + more + AX2 + "</c:stockChart>" + axis("date", 101, 102, "b", fmt="d mmm", tail=val("auto", 1) + val("lblOffset", 100) + val("baseTimeUnit", "days")) + axis("val", 102, 101, "l", scaling=dict(min=10, max=35))
HILO = "<c:hiLowLines>" + sppr("", dline("404040", 1)) + "</c:hiLowLines>"
bands = "<c:bandFmts>" + "".join(f'<c:bandFmt><c:idx val="{i}"/>{sppr(dfill(i % 6 + 1))}</c:bandFmt>' for i in range(4)) + "</c:bandFmts>"
ofpie = lambda kind, split: "<c:ofPieChart>" + val("ofPieType", kind) + val("varyColors", 1) + ser("pie", 0, c3, "J4", "G5:G9", "J5:J9", pr="", dLbls=dlbls("bestFit", 0, 1, pct_=1, leader=1)) + val("gapWidth", 100) + split + val("secondPieSize", 75) + "<c:serLines/></c:ofPieChart>"
AX30 = val("axId", 101) + val("axId", 102) + val("axId", 0)
for i, (xml, descr) in enumerate([
    (chart("3D clustered column", bars(rows3("bar"), tag="bar3D", more=val("shape", "box"), ax=AX30) + C3V, view=V3, walls=WALLS), "3D columns with coloured walls"),
    (chart("3D column, depth axis", bars(rows3("bar", 4), grouping="standard", tag="bar3D", more=val("gapDepth", 60) + val("shape", "box"), ax=AX3) + C3V + SERAX, view=VP), "3D columns in rows, one behind the other"),
    (chart("3D stacked cylinders", bars(rows3("bar"), "bar", "stacked", tag="bar3D", more=val("shape", "cylinder"), ax=AX30) + axis("cat", 101, 102, "l") + axis("val", 102, 101, "b"), view=V3), "Horizontal stacked cylinders"),
    (chart("Cone, pyramid, cylinder", bars(shapes, tag="bar3D", more=val("shape", "box"), ax=AX30) + C3V, view=V3), "One shape for each series"),
    (chart("3D line", lines(rows3("line", 3, pr=None), more="", tag="line3D", ax=AX3) + C3V + SERAX, view=VP), "Ribbon lines"),
    (chart("3D area", lines(rows3("area"), more="", tag="area3D", ax=AX3) + C3V + SERAX, view=VP), "3D areas behind each other"),
    (chart("3D pie", "<c:pie3DChart>" + val("varyColors", 1) + ser("pie", 0, c3, "J4", "G5:G9", "J5:J9", pr="", dPt=slices, dLbls=dlbls("bestFit", 1, leader=1)) + "</c:pie3DChart>", "r", view="<c:view3D>" + val("rotX", 30) + val("rotY", 0) + val("rAngAx", 0) + val("perspective", 30) + "</c:view3D>"), "3D pie"),
    (chart("3D surface", "<c:surface3DChart>" + val("wireframe", 0) + "".join(rows3("surface", 5)) + bands + AX3 + "</c:surface3DChart>" + axis("cat", 101, 102, "b") + axis("val", 102, 101, "l", tail=val("crossBetween", "midCat")) + SERAX, "r", view=VP), "Surface over spices and days"),
    (chart("Contour from above", "<c:surfaceChart>" + val("wireframe", 0) + "".join(rows3("surface", 5)) + bands + AX3 + "</c:surfaceChart>" + axis("cat", 101, 102, "b") + axis("val", 102, 101, "l", tail=val("crossBetween", "midCat")) + SERAX, "r", view="<c:view3D>" + val("rotX", 90) + val("rotY", 0) + val("rAngAx", 0) + val("perspective", 0) + "</c:view3D>"), "Contour chart"),
    (chart("Stock: high, low, close", stock("CDE", HILO), "b"), "High-low lines with close marks"),
    (chart("Stock: open, high, low, close", stock("BCDE", HILO + "<c:upDownBars>" + val("gapWidth", 100) + "<c:upBars>" + sppr(dfill("FFFFFF"), dline("404040", 1)) + "</c:upBars><c:downBars>" + sppr(dfill("404040"), dline("404040", 1)) + "</c:downBars></c:upDownBars>"), "b"), "Candlesticks"),
    (chart("Pie of pie", ofpie("pie", val("splitType", "pos") + val("splitPos", 2)), ""), "Last two spices in a second pie"),
    (chart("Bar of pie", ofpie("bar", val("splitType", "val") + val("splitPos", 11)), ""), "Values below 11 in a bar")]):
    place(dr, i, xml, descr, top=11)

# ---------------------------------------------------------------- chart details
c4 = Sheet("Chart details", "Chart axes, statistics and formats", ["combined column and line with a secondary axis", "linear, polynomial, exponential and moving average trend lines", "equation and R squared", "fixed, percentage and custom error bars", "logarithmic axis", "date axis", "reversed axis and display units", "data table", "two-level categories", "gaps, zeros and connected blanks", "high-low and drop lines", "manual layout", "minor gridlines", "axis titles", "gradient, pattern and picture fills", "label for a single point"], [11] * 12, tab=9)
c4.row("A4", ["Year", "Month", "Visits", "Rate", "Error", "x", "y", "Growth", "Date", "Gaps"], HDR)
rng_y = [2.1, 3.9, 6.2, 7.8, 10.1, 13.2, 14.1, 17.9]
for i in range(8):
    c4.row(f"A{5 + i}", [("2025", "2026")[i // 4] if i % 4 == 0 else None, ("Q1", "Q2", "Q3", "Q4")[i % 4], (1200, 1800, 1500, 2400, 2100, 2900, 2600, 3300)[i], (0.12, 0.15, 0.11, 0.18, 0.2, 0.17, 0.22, 0.25)[i], (100, 150, 120, 200, 180, 90, 210, 160)[i], i + 1, rng_y[i], 10 ** (i // 2) * (1 if i % 2 == 0 else 3), serial(2026, 1, 1) + (0, 3, 10, 14, 31, 40, 59, 75)[i], None if i in (2, 5) else 5 + i], [0, 0, 0, PCT, 0, 0, 0, 0, DATE, 0])
dr = Drawing(c4)
q4 = "B5:B12"
multi = (f"<c:cat><c:multiLvlStrRef><c:f>{c4.q}!$A$5:$B$12</c:f><c:multiLvlStrCache><c:ptCount val=\"8\"/><c:lvl>" + "".join(f'<c:pt idx="{i}"><c:v>Q{i % 4 + 1}</c:v></c:pt>' for i in range(8))
         + '</c:lvl><c:lvl><c:pt idx="0"><c:v>2025</c:v></c:pt><c:pt idx="4"><c:v>2026</c:v></c:pt></c:lvl></c:multiLvlStrCache></c:multiLvlStrRef></c:cat>')
trend = lambda kind, c_, more="", nme=None: "<c:trendline>" + (f"<c:name>{nme}</c:name>" if nme else "") + sppr("", dline(c_, 1.5, "dash")) + val("trendlineType", kind) + more + "</c:trendline>"
sc = lambda *trends, **kw: "<c:scatterChart>" + val("scatterStyle", "lineMarker") + val("varyColors", 0) + ser("scatter", 0, c4, "G4", "F5:F12", "G5:G12", pr=sppr("", dline()), marker=marker("circle", 7, 1), trendline="".join(trends), **kw) + AX2 + "</c:scatterChart>"
eb = lambda typ, amount="", dir_=None: "<c:errBars>" + (val("errDir", dir_) if dir_ else "") + val("errBarType", "both") + val("errValType", typ) + val("noEndCap", 0) + amount + sppr("", dline("404040", 1)) + "</c:errBars>"
SHOW = val("dispRSqr", 1) + val("dispEq", 1)
grad = '<a:gradFill><a:gsLst><a:gs pos="0"><a:schemeClr val="accent1"/></a:gs><a:gs pos="100000"><a:schemeClr val="accent2"/></a:gs></a:gsLst><a:lin ang="5400000" scaled="0"/></a:gradFill>'
patt = '<a:pattFill prst="wdUpDiag"><a:fgClr><a:schemeClr val="accent3"/></a:fgClr><a:bgClr><a:srgbClr val="FFFFFF"/></a:bgClr></a:pattFill>'
blip = '<a:blipFill><a:blip r:embed="PICREL"/><a:stretch><a:fillRect/></a:stretch></a:blipFill>'
one_label = ('<c:dLbl><c:idx val="7"/>' + cx_txt("Record", sz=1000, b_=1, c=2) + val("dLblPos", "t") + "".join(val(k, k == "showVal") for k in ("showLegendKey", "showVal", "showCatName", "showSerName", "showPercent", "showBubbleSize")) + "</c:dLbl>")
visits = lambda i=0, **kw: ser("bar", i, c4, "C4", q4, "C5:C12", **kw)
gap_line = lambda: lines([ser("line", 0, c4, "J4", q4, "J5:J12", marker=marker("circle", 7, 1), smooth=val("smooth", 0))]) + CATVAL
details = [
    (chart("Two axes", bars([visits(dLbls="")]) + lines([ser("line", 1, c4, "D4", q4, "D5:D12", fmt="0.00%", color_=2, marker=marker("circle", 7, 2), smooth=val("smooth", 0), dLbls=dlbls("t", 0, single=one_label))], ax=val("axId", 201) + val("axId", 202))
           + axis("cat", 101, 102, "b", title="Quarter") + axis("val", 102, 101, "l", title="Visits", fmt="#,##0", tail=val("crossBetween", "between")) + axis("cat", 201, 202, "b", delete=1) + axis("val", 202, 201, "r", title="Rate", fmt="0%", grid="", crosses="max")), "Columns on the left axis, a line on the right axis"),
    (chart("Linear and polynomial trend", sc(trend("linear", 2, val("forward", 1) + val("backward", 0.5) + SHOW, "Straight"), trend("poly", 3, val("order", 3) + val("dispRSqr", 0) + val("dispEq", 0))) + XY, "b"), "Two trend lines, one with its equation"),
    (chart("Exponential, moving average", bars([visits(trendline=trend("exp", 2, val("dispRSqr", 0) + val("dispEq", 0)) + trend("movingAvg", 3, val("period", 3) + val("dispRSqr", 0) + val("dispEq", 0)))]) + CATVAL), "Two trend lines on columns"),
    (chart("Custom error bars", bars([visits(errBars=eb("cust", src(c4, "E5:E12", "plus") + src(c4, "E5:E12", "minus")))]) + CATVAL, ""), "Error amounts from column E"),
    (chart("Fixed and percentage error bars", sc(errBars=eb("fixedVal", val("val", 0.5), "x") + eb("percentage", val("val", 15), "y")) + XY, ""), "Error bars in both directions"),
    (chart("Logarithmic axis, minor grid", bars([ser("bar", 0, c4, "H4", q4, "H5:H12")]) + axis("cat", 101, 102, "b") + axis("val", 102, 101, "l", scaling=dict(log=10, min=1, max=10000), fmt="#,##0", minticks="in", minor="<c:minorGridlines>" + sppr("", dline("EEEEEE", 0.5)) + "</c:minorGridlines>"), ""), "Values from 1 to 3000 on a logarithmic axis"),
    (chart("Date axis, drop lines", lines([ser("line", 0, c4, "C4", "I5:I12", "C5:C12", catfmt="yyyy-mm-dd", marker=marker("square", 6, 1), smooth=val("smooth", 0))], more="<c:dropLines>" + sppr("", dline("7F7F7F", 0.75, "dash")) + "</c:dropLines>" + val("marker", 1))
           + axis("date", 101, 102, "b", fmt="d mmm", tail=val("auto", 1) + val("lblOffset", 100) + val("baseTimeUnit", "days") + val("majorUnit", 14) + val("majorTimeUnit", "days")) + axis("val", 102, 101, "l"), ""), "Points at uneven dates"),
    (chart("Reversed axis, thousands", bars([visits()], "bar") + axis("cat", 101, 102, "r", labels="nextTo") + axis("val", 102, 101, "b", rev_=True, tail=val("crossBetween", "between") + val("majorUnit", 1000) + "<c:dispUnits>" + val("builtInUnit", "thousands") + "<c:dispUnitsLbl/></c:dispUnits>"), ""), "Bars growing to the left"),
    (chart("Data table", bars([visits()]) + CATVAL, "", table_="<c:dTable>" + "".join(val(k, 1) for k in ("showHorzBorder", "showVertBorder", "showOutline", "showKeys")) + "</c:dTable>"), "Values in a table below the chart"),
    (chart("Two-level categories", bars([ser("bar", 0, c4, "C4", multi, "C5:C12")]) + CATVAL, ""), "Quarters grouped by year"),
    (chart("Blanks as gaps", gap_line(), "", blanks="gap"), "Line with two gaps"), (chart("Blanks as zero", gap_line(), "", blanks="zero"), "Line that drops to zero twice"), (chart("Blanks connected", gap_line(), "", blanks="span"), "Line drawn across the blanks"),
    (chart("Gradient, pattern, picture", bars([visits(0, pr=sppr(grad)), ser("bar", 1, c4, "E4", q4, "E5:E12", pr=sppr(patt, dline(3, 1))), ser("bar", 2, c4, "G4", q4, "G5:G12", pr=sppr(blip))]) + axis("cat", 101, 102, "b") + axis("val", 102, 101, "l", scaling=dict(log=10)), "r", area=sppr(dfill("FFF8E1"))), "Three kinds of fill"),
    (chart("Manual layout", lines([ser("line", 0, c4, "C4", q4, "C5:C12", smooth=val("smooth", 0)), ser("line", 1, c4, "E4", q4, "E5:E12", smooth=val("smooth", 0))], more="<c:hiLowLines/>" + val("marker", 1)) + CATVAL, "r", layout='<c:layout><c:manualLayout><c:layoutTarget val="inner"/><c:xMode val="edge"/><c:yMode val="edge"/><c:x val="0.15"/><c:y val="0.3"/><c:w val="0.5"/><c:h val="0.5"/></c:manualLayout></c:layout>', space=sppr(dfill("F2F7F7"), dline(1, 2))), "Small plot area at a fixed place, high-low lines"),
]
for i, (xml, descr) in enumerate(details):
    place(dr, i, xml, descr, top=14)

chs = Sheet("Chart sheet", covers=["a chart on its own sheet", "absolute anchor", "tab colour"], tab=9, kind="chartsheet")
dr = Drawing(chs)
dr.absolute(0, 0, 930, 607, dr.chart(chart("A chart sheet", bars(three("bar", dLbls=dlbls("outEnd"))) + CATVAL, title_kw=dict(sz=2000, b_=1)), "Clustered columns on a chart sheet"))

# ---------------------------------------------------------------- sparklines
sp = Sheet("Sparklines", "Sparklines", ["line, column and win/loss sparklines", "high, low, first, last, negative and marker colours", "a horizontal axis", "own and shared axis limits", "a date axis", "right-to-left plot", "gaps for blanks", "a line weight"], [18] + [7] * 8 + [26, 40], tab=9)
sp.row("A4", ["Series"] + [f"D{i}" for i in range(1, 9)] + ["Sparkline", "Options"], HDR)
SPK = [[3, 7, 5, 9, 4, 8, 12, 10], [3, -4, 5, -2, 6, -7, 8, 2], [1, -1, 1, 1, -1, 1, -1, 1], [10, 20, 15, 30, 25, 40, 35, 50], [1, 2, 1.5, 3, 2.5, 4, 3.5, 5], [5, 6, None, 9, 7, None, 8, 4], [2, 4, 3, 6, 8, 7, 9, 11]]
groups = [("line", "Markers, high and low points", dict(lineWeight=1.5, displayEmptyCellsAs="gap", markers=1, high=1, low=1), "", [5]), ("column", "Negative columns, axis, first and last", dict(type="column", displayEmptyCellsAs="gap", first=1, last=1, negative=1, displayXAxis=1), "", [6]),
          ("stacked", "Win and loss", dict(type="stacked", displayEmptyCellsAs="gap", negative=1), "", [7]), ("shared", "Two rows share the same limits", dict(type="column", displayEmptyCellsAs="gap", minAxisType="group", maxAxisType="group"), "", [8, 9]),
          ("blank", "Blanks as gaps, fixed limits 0 to 12", dict(manualMax=12, manualMin=0, displayEmptyCellsAs="gap", markers=1, minAxisType="custom", maxAxisType="custom"), "", [10]), ("dates", "Date axis from row 13, right to left", dict(dateAxis=1, displayEmptyCellsAs="gap", markers=1, rightToLeft=1), "<xm:f>'Sparklines'!B13:I13</xm:f>", [11])]
for i, x_ in enumerate(SPK, 5):
    sp.row(f"A{i}", [f"Row {i}"] + x_), sp.rows.setdefault(i, dict(ht=30, customHeight=1))
sp.row("A13", ["Dates"] + [serial(2026, 1, 1) + k for k in (0, 1, 2, 6, 7, 12, 13, 14)], [0] + [S.xf(num="d mmm")] * 8)
xg = ""
for _, note, kw, dates, rows_ in groups:
    xg += f"<x14:sparklineGroup{att(**kw)}>" + "".join(f'<x14:{k} rgb="FF{c_}"/>' for k, c_ in (("colorSeries", "0B6E69"), ("colorNegative", "C8553D"), ("colorAxis", "000000"), ("colorMarkers", "7F6BB3"), ("colorFirst", "FF9A3C"), ("colorLast", "FF9A3C"), ("colorHigh", "2E7D32"), ("colorLow", "C62828")))
    xg += dates + "<x14:sparklines>" + "".join(f"<x14:sparkline><xm:f>'Sparklines'!B{k}:I{k}</xm:f><xm:sqref>J{k}</xm:sqref></x14:sparkline>" for k in rows_) + "</x14:sparklines></x14:sparklineGroup>"
    for k in rows_:
        sp.set(f"K{k}", note, NOTE), sp.set(f"J{k}", None, S.xf(b=BOX))
sp.ext.append(f'<ext uri="{{05C60535-1F16-4fd2-B633-F4F36F0B64E0}}" xmlns:x14="{X14}"><x14:sparklineGroups xmlns:xm="{XM}">{xg}</x14:sparklineGroups></ext>')

# ---------------------------------------------------------------- shapes
sh = Sheet("Shapes", "DrawingML shapes, connectors, groups and text boxes", ["preset shapes", "a shape with an adjusted handle", "a freeform shape", "straight, elbow and curved connectors glued to shapes", "arrow heads", "groups inside groups", "rotation and flips", "solid, gradient, pattern, picture and no fill", "transparency", "line dashes, caps and compound lines", "shadow, glow, reflection, soft edge", "bevel", "text box with paragraphs, bullets, columns and vertical text", "text linked to a cell", "warped text", "a shape with a link", "three anchor behaviours"], [11] * 12, tab=9)
dr = Drawing(sh)
sh.set("B5", "Text from cell B5")


def para(runs, ppr=""):
    runs = [runs] if isinstance(runs, str) else runs
    x_ = ""
    for r_ in runs:
        text, rpr, inner = r_ if isinstance(r_, tuple) else (r_, "", "")
        x_ += f'<a:r><a:rPr lang="en-US"{rpr}>{inner}</a:rPr><a:t>{escape(text)}</a:t></a:r>'
    return f"<a:p>{ppr}{x_}</a:p>"


def shape(name_, geom, fill=None, line=None, text=None, x=0, y=0, w=100, h=60, rot=None, flipH=None, flipV=None, effects="", three_d="", body="", tag="sp", box=False, av="", geomxml=None, link=None, textlink="", c_="bg1", descr=None):
    geomxml = geomxml or f'<a:prstGeom prst="{geom}"><a:avLst>{av}</a:avLst></a:prstGeom>'
    t_ = ""
    if text is not None:
        paras = text if text.startswith("<a:p>") else para([(text, ' sz="1000"', dfill(c_))], '<a:pPr algn="ctr"/>')
        t_ = f'<xdr:txBody>{body or chr(60) + "a:bodyPr vertOverflow=" + chr(34) + "clip" + chr(34) + " wrap=" + chr(34) + "square" + chr(34) + " anchor=" + chr(34) + "ctr" + chr(34) + "/>"}<a:lstStyle/>{paras}</xdr:txBody>'
    return (f'<xdr:sp macro="" textlink="{textlink}"><xdr:nvSpPr>{dr.nv(name_, descr, link)}<xdr:cNvSpPr{att(txBox=1 if box else None)}/></xdr:nvSpPr><xdr:spPr><a:xfrm{att(rot=rot, flipH=flipH, flipV=flipV)}><a:off x="{x * EMU}" y="{y * EMU}"/><a:ext cx="{w * EMU}" cy="{h * EMU}"/></a:xfrm>'
            f"{geomxml}{fill if fill is not None else dfill(1)}{line if line is not None else dline(1, 1)}{effects}{three_d}</xdr:spPr>{t_}</xdr:sp>")


def cxn(name_, geom, a_=None, b_=None, line="", x=0, y=0, w=60, h=30, flipV=None):
    st_ = f'<a:stCxn id="{a_[0]}" idx="{a_[1]}"/>' if a_ else ""
    en_ = f'<a:endCxn id="{b_[0]}" idx="{b_[1]}"/>' if b_ else ""
    return (f'<xdr:cxnSp macro=""><xdr:nvCxnSpPr>{dr.nv(name_)}<xdr:cNvCxnSpPr>{st_}{en_}</xdr:cNvCxnSpPr></xdr:nvCxnSpPr><xdr:spPr><a:xfrm{att(flipV=flipV)}><a:off x="{x * EMU}" y="{y * EMU}"/><a:ext cx="{w * EMU}" cy="{h * EMU}"/></a:xfrm>'
            f'<a:prstGeom prst="{geom}"><a:avLst/></a:prstGeom>{line or dline("404040", 1.5)}</xdr:spPr></xdr:cxnSp>')


def group(name_, w, h, kids, x=0, y=0):
    return (f'<xdr:grpSp><xdr:nvGrpSpPr>{dr.nv(name_)}<xdr:cNvGrpSpPr/></xdr:nvGrpSpPr><xdr:grpSpPr><a:xfrm><a:off x="{x * EMU}" y="{y * EMU}"/><a:ext cx="{w * EMU}" cy="{h * EMU}"/><a:chOff x="{x * EMU}" y="{y * EMU}"/><a:chExt cx="{w * EMU}" cy="{h * EMU}"/></a:xfrm></xdr:grpSpPr>{kids}</xdr:grpSp>')


presets = "rect roundRect ellipse triangle rtTriangle diamond parallelogram trapezoid hexagon octagon plus star5 star12 heart sun moon cloud lightningBolt smileyFace donut noSmoking blockArc foldedCorner cube can bevel rightArrow leftRightArrow curvedRightArrow uturnArrow chevron homePlate flowChartProcess flowChartDecision flowChartDocument flowChartTerminator wedgeRoundRectCallout cloudCallout ribbon2 wave verticalScroll leftBrace".split()
sh.set("A7", "Preset shapes, one-cell anchors", SUB)
for i, g_ in enumerate(presets):
    fill = "<a:noFill/>" if g_ == "leftBrace" else dfill(i % 6 + 1)
    dr.one(a1(8 + i // 11 * 4, 1 + i % 11), 62, 62, shape(f"Preset {g_}", g_, fill, w=62, h=62))
sh.set("A24", "Fills, lines and effects", SUB)
gfill = lambda path="": '<a:gradFill rotWithShape="1"><a:gsLst><a:gs pos="0"><a:srgbClr val="FFF2CC"/></a:gs><a:gs pos="50000"><a:schemeClr val="accent2"/></a:gs><a:gs pos="100000"><a:schemeClr val="accent4"/></a:gs></a:gsLst>' + (path or '<a:lin ang="2700000" scaled="1"/>') + "</a:gradFill>"
eff = lambda x_: f"<a:effectLst>{x_}</a:effectLst>"
picfill = f'<a:blipFill dpi="0" rotWithShape="1"><a:blip xmlns:r="{R}" r:embed="{dr.rel("image", "../media/tile.png")}"/><a:srcRect/><a:tile tx="0" ty="0" sx="50000" sy="50000" flip="none" algn="tl"/></a:blipFill>'
fx_shapes = [
    ("linear gradient", dict(fill=gfill())), ("path gradient", dict(fill=gfill('<a:path path="circle"><a:fillToRect l="50000" t="50000" r="50000" b="50000"/></a:path>'))), ("pattern", dict(fill=patt, c_="tx1")), ("tiled picture", dict(fill=picfill)),
    ("60% clear", dict(fill=dfill(1, '<a:alpha val="40000"/>'), c_="tx1")), ("no fill", dict(fill="<a:noFill/>", c_="tx1")), ("dash dot", dict(fill=dfill("FFFFFF"), line=dline(2, 3, "dashDot"), c_="tx1")), ("double line", dict(fill=dfill("FFFFFF"), line=dline(3, 6, cmpd="dbl"), c_="tx1")),
    ("shadow", dict(effects=eff('<a:outerShdw blurRad="50800" dist="63500" dir="2700000" algn="tl" rotWithShape="0"><a:srgbClr val="000000"><a:alpha val="45000"/></a:srgbClr></a:outerShdw>'))), ("inner shadow", dict(effects=eff('<a:innerShdw blurRad="63500" dist="50800" dir="13500000"><a:srgbClr val="000000"><a:alpha val="50000"/></a:srgbClr></a:innerShdw>'))),
    ("glow", dict(effects=eff('<a:glow rad="101600"><a:schemeClr val="accent2"><a:alpha val="50000"/></a:schemeClr></a:glow>'))), ("reflection", dict(effects=eff('<a:reflection blurRad="6350" stA="50000" endA="300" endPos="55000" dir="5400000" sy="-100000" algn="bl" rotWithShape="0"/>'))),
    ("soft edge", dict(effects=eff('<a:softEdge rad="63500"/>'))), ("bevel", dict(three_d='<a:scene3d><a:camera prst="orthographicFront"/><a:lightRig rig="threePt" dir="t"/></a:scene3d><a:sp3d><a:bevelT w="101600" h="76200"/></a:sp3d>')),
    ("rotated 30", dict(rot=1800000)), ("flipped", dict(geom="rightArrow", flipH=1))]
for i, (label, kw) in enumerate(fx_shapes):
    geom = kw.pop("geom", "roundRect")
    dr.one(a1(25 + i // 8 * 5, 1 + i % 8 + i % 8 // 2), 68, 62, shape("Effect " + label, geom, text=label, w=68, h=62, **kw))
sh.set("A35", "Connectors, groups, freeform", SUB)
ids0 = 0
s1 = shape("Start", "roundRect", dfill(1), text="Start", x=0, y=20, w=80, h=40)
id1 = int(re.search(r'cNvPr id="(\d+)"', s1)[1])
s2 = shape("Check", "flowChartDecision", dfill(2), text="Check", x=150, y=10, w=90, h=60)
id2 = int(re.search(r'cNvPr id="(\d+)"', s2)[1])
s3 = shape("Stop", "flowChartTerminator", dfill(3), text="Stop", x=310, y=90, w=80, h=36)
id3 = int(re.search(r'cNvPr id="(\d+)"', s3)[1])
kids = (s1 + s2 + s3 + cxn("Straight connector", "straightConnector1", (id1, 3), (id2, 1), dline("404040", 1.5, inner='<a:tailEnd type="triangle" w="med" len="lg"/>'), 80, 40, 70, 0)
        + cxn("Elbow connector", "bentConnector2", (id2, 3), (id3, 0), dline(2, 2, "dash", '<a:headEnd type="oval"/><a:tailEnd type="stealth"/>'), 240, 40, 110, 50)
        + cxn("Curved connector", "curvedConnector3", None, (id3, 1), dline(3, 2, inner='<a:headEnd type="diamond"/><a:tailEnd type="arrow"/>'), 80, 50, 230, 58))
dr.two("A36", "F43", group("Flow", 400, 135, kids))
inner = group("Inner group", 60, 60, shape("Eye left", "ellipse", dfill("FFFFFF"), x=130, y=20, w=26, h=26) + shape("Eye right", "ellipse", dfill("FFFFFF"), x=164, y=20, w=26, h=26), 130, 20)
inner = inner.replace(f'<a:ext cx="{60 * EMU}" cy="{60 * EMU}"/><a:chOff', f'<a:ext cx="{60 * EMU}" cy="{40 * EMU}"/><a:chOff')
dr.two("G36", "I43", group("Outer group", 200, 135, shape("Face", "ellipse", dfill(5), x=0, y=0, w=200, h=135) + inner))
free = ('<a:custGeom><a:avLst/><a:gdLst/><a:ahLst/><a:cxnLst/><a:rect l="0" t="0" r="r" b="b"/><a:pathLst><a:path w="200" h="140"><a:moveTo><a:pt x="0" y="70"/></a:moveTo><a:cubicBezTo><a:pt x="40" y="-30"/><a:pt x="90" y="10"/><a:pt x="100" y="60"/></a:cubicBezTo>'
        '<a:quadBezTo><a:pt x="150" y="0"/><a:pt x="200" y="60"/></a:quadBezTo><a:lnTo><a:pt x="120" y="140"/></a:lnTo><a:lnTo><a:pt x="60" y="100"/></a:lnTo><a:close/></a:path></a:pathLst></a:custGeom>')
dr.two("J36", "L43", shape("Freeform", None, dfill(4), dline("404040", 1.5), geomxml=free, w=200, h=135))
sh.set("A46", "Text in shapes", SUB)
TB = "<a:bodyPr{} wrap=\"square\" lIns=\"72000\" tIns=\"45720\" rIns=\"72000\" bIns=\"45720\"{}>{}</a:bodyPr>"
body1 = (para([("Bold, ", ' sz="1100" b="1"', ""), ("italic, ", ' sz="1100" i="1"', ""), ("underlined ", ' sz="1100" u="sng"', ""), ("and red", ' sz="1100"', dfill("C8553D") + '<a:latin typeface="Courier New"/>')])
         + para([("First point", ' sz="1000"', "")], '<a:pPr marL="171450" indent="-171450"><a:buFont typeface="Arial"/><a:buChar char="&#8226;"/></a:pPr>') + para([("Second point", ' sz="1000"', "")], '<a:pPr marL="171450" indent="-171450"><a:buFont typeface="Arial"/><a:buChar char="&#8226;"/></a:pPr>')
         + para([("Numbered", ' sz="1000"', "")], '<a:pPr marL="228600" indent="-228600"><a:buFont typeface="+mj-lt"/><a:buAutoNum type="arabicPeriod"/></a:pPr>') + para([("Centred", ' sz="1000"', "")], '<a:pPr algn="ctr"><a:lnSpc><a:spcPct val="150000"/></a:lnSpc></a:pPr>') + para([("Right", ' sz="1000" baseline="30000"', "")], '<a:pPr algn="r"/>'))
white, thinl = dfill("FFFFFF"), dline("7F7F7F", 0.75)
dr.two("A47", "D55", shape("Text box", "rect", white, thinl, body1, w=246, h=160, box=True, body=TB.format("", "", "")), edit="oneCell")
dr.two("D47", "G55", shape("Two columns", "rect", white, thinl, para([("Text in two columns. " * 9, ' sz="900"', "")]), w=236, h=160, box=True, body=TB.format("", ' numCol="2" spcCol="144000"', "<a:noAutofit/>")), edit="absolute", offs=(10, 0, 0, 0))
dr.two("G47", "H55", shape("Vertical text", "rect", dfill("FFF2CC"), thinl, para([("Vertical", ' sz="1200"', "")]), w=72, h=160, box=True, body=TB.format(' vert="vert270"', ' anchor="ctr"', "")), offs=(10, 0, 0, 0))
dr.two("H47", "K50", shape("Linked to a cell", "rect", white, dline(1, 1.5), '<a:p><a:fld id="' + guid("textlink") + '" type="TxLink"><a:rPr lang="en-US" sz="1100"/><a:t>Text from cell B5</a:t></a:fld></a:p>', textlink="$B$5", w=236, h=60, box=True, body=TB.format("", ' anchor="ctr"', "")), edit="twoCell", offs=(10, 0, 0, 0))
warp = '<a:bodyPr wrap="none" anchor="ctr"><a:prstTxWarp prst="textWave1"><a:avLst/></a:prstTxWarp></a:bodyPr>'
dr.two("H51", "K55", shape("Warped text", "rect", "<a:noFill/>", dline(), para([("Kitchen sink", ' sz="2400" b="1"', '<a:ln w="9525"><a:solidFill><a:schemeClr val="accent2"/></a:solidFill></a:ln>' + dfill(4))]), box=True, body=warp), offs=(10, 0, 0, 0))
dr.two("K47", "M50", shape("Linked shape", "roundRect", dfill(6), text="Link to Overview", link=dr.rel("hyperlink", "#Overview!A1")), offs=(10, 0, 0, 0))
dr.two("K51", "M55", shape("Adjusted callout", "wedgeRoundRectCallout", dfill(5), text="Tail moved", av='<a:gd name="adj1" fmla="val -70000"/><a:gd name="adj2" fmla="val 60000"/><a:gd name="adj3" fmla="val 16667"/>'), offs=(30, 0, 0, 0))

# ---------------------------------------------------------------- pictures
pc = Sheet("Pictures", "Pictures", ["a generated PNG", "an SVG with a PNG fallback", "transparency", "one-cell, two-cell and absolute anchors", "cropping", "rotation and flip", "brightness, greyscale and duotone", "picture border and shadow", "ellipse crop shape", "alternative text", "a sheet background picture"], [11] * 10, tab=9)


def plate(x_, y_, size=96):
    cx_, cy_ = (size - 1) / 2, (size - 1) / 2
    d_ = math.hypot(x_ - cx_, y_ - cy_) / size
    if d_ > 0.48:
        return 0, 0, 0, 0
    if d_ > 0.42 and x_ + y_ < 60:
        return 127, 107, 179, 255
    if d_ > 0.42:
        return 11, 110, 105, 255
    if d_ > 0.3:
        return 240, 240, 235, 255
    return (200, 85, 61, 255) if (x_ // 12 + y_ // 12) % 2 else (255, 154, 60, 255)


part("xl/media/plate.png", png(96, 96, plate))
part("xl/media/tile.png", png(24, 24, lambda x_, y_: (11, 110, 105, 255) if (x_ - y_) % 12 < 4 else (255, 242, 204, 255)))
part("xl/media/background.png", png(40, 40, lambda x_, y_: (246, 249, 249, 255) if (x_ // 20 + y_ // 20) % 2 else (255, 255, 255, 255)))
part("xl/media/pot.svg", b'<svg xmlns="http://www.w3.org/2000/svg" width="96" height="96" viewBox="0 0 96 96"><rect x="18" y="36" width="60" height="42" rx="8" fill="#0B6E69"/><rect x="12" y="28" width="72" height="8" rx="4" fill="#C8553D"/><circle cx="48" cy="22" r="6" fill="#C8553D"/></svg>')


def pot(x_, y_):
    if 18 <= x_ < 78 and 36 <= y_ < 78:
        return 11, 110, 105, 255
    return (200, 85, 61, 255) if 12 <= x_ < 84 and 28 <= y_ < 36 or math.hypot(x_ - 48, y_ - 22) < 6 else (0, 0, 0, 0)


part("xl/media/pot.png", png(96, 96, pot))
dr = Drawing(pc)
IMG = dr.rel("image", "../media/plate.png")


def picture(name_, blip_="", crop="", geom="ellipse", xf="", more="", emb=None, descr="A round plate with a chequered middle", w=96, h=96):
    return (f'<xdr:pic><xdr:nvPicPr>{dr.nv(name_, descr)}<xdr:cNvPicPr><a:picLocks noChangeAspect="1"/></xdr:cNvPicPr></xdr:nvPicPr><xdr:blipFill><a:blip xmlns:r="{R}" r:embed="{emb or IMG}">{blip_}</a:blip>{crop}<a:stretch><a:fillRect/></a:stretch></xdr:blipFill>'
            f'<xdr:spPr><a:xfrm{xf}><a:off x="0" y="0"/><a:ext cx="{w * EMU}" cy="{h * EMU}"/></a:xfrm><a:prstGeom prst="{geom}"><a:avLst/></a:prstGeom>{more}</xdr:spPr></xdr:pic>')


svg = f'<a:extLst><a:ext uri="{{96DAC541-7B7A-43D3-8B79-37D633B846F1}}"><asvg:svgBlip xmlns:asvg="http://schemas.microsoft.com/office/drawing/2016/SVG/main" r:embed="{dr.rel("image", "../media/pot.svg")}"/></a:ext></a:extLst>'
pics = [("One-cell anchor", picture("Plain", geom="rect")), ("SVG", picture("SVG pot", svg, geom="rect", emb=dr.rel("image", "../media/pot.png"), descr="A cooking pot")), ("Cropped 25%", picture("Cropped", crop='<a:srcRect l="25000" t="25000" r="25000" b="25000"/>', geom="rect")), ("Rotated 45", picture("Rotated", geom="rect", xf=' rot="2700000"')), ("Flipped", picture("Flipped", geom="rect", xf=' flipH="1" flipV="1"')),
        ("Greyscale", picture("Greyscale", "<a:grayscl/>", geom="rect")), ("Brighter", picture("Brighter", '<a:lum bright="30000" contrast="-20000"/>', geom="rect")), ("Duotone", picture("Duotone", '<a:duotone><a:schemeClr val="accent4"/><a:srgbClr val="FFFFFF"/></a:duotone>', geom="rect")), ("Half clear", picture("Half clear", '<a:alphaModFix amt="50000"/>', geom="rect")), ("Border, shadow", picture("Border and shadow", geom="ellipse", more=dline(2, 4) + eff('<a:outerShdw blurRad="76200" dist="50800" dir="2700000"><a:srgbClr val="000000"><a:alpha val="40000"/></a:srgbClr></a:outerShdw>')))]
for i, (label, xml) in enumerate(pics):
    pc.set(a1(4 + i // 5 * 8, 1 + i % 5 * 2), label, NOTE)
    dr.one(a1(5 + i // 5 * 8, 1 + i % 5 * 2), 96, 96, xml)
pc.set("A20", "Two-cell anchor: stretches with the cells", NOTE), dr.two("A21", "E25", picture("Stretched", geom="rect"))
pc.set("G20", "Absolute anchor", NOTE), dr.absolute(640, 400, 96, 96, picture("Absolute", geom="rect"))
pc.x["picture"] = f'<picture r:id="{pc.rel("image", "../media/background.png")}"/>'

# ---------------------------------------------------------------- comments
co = Sheet("Comments", "Notes and threaded comments", ["classic notes with VML shapes", "a visible note", "a resized and coloured note", "rich text in a note", "two authors", "a threaded comment with a reply", "a resolved thread", "a mention", "the person list", "a note on a merged cell"], [30, 20, 20, 20, 20, 20], tab=9)
co.set("A4", "Hidden note"), co.set("A6", "Visible note"), co.set("A12", "Coloured, larger, rich text"), co.set("A18", "Merged cell with a note", FRAME), co.set("B18", None, FRAME)
co.merges.append("A18:B18")
nf = dict(name="Arial", sz=9)
co.comments += [("A4", "Alice Example", rich(("Alice Example:", dict(b=1, **nf)), ("\nA plain note, shown on hover.", nf)), {}), ("A6", "Bob Example", rich(("This note is always visible.", nf)), dict(visible=1)),
                ("A12", "Alice Example", rich(("Big ", dict(name="Cambria", sz=16, family=1)), ("red ", dict(name="Arial", sz=11, c="C8553D", b=1)), ("and italic", dict(name="Arial", sz=11, i=1))), dict(visible=1, size=(3, 5), fill="#d9f0ee")), ("A18", "Bob Example", "Note on a merged cell", {})]
PEOPLE = {p_: guid("person " + p_) for p_ in ("Alice Example", "Bob Example")}


def thread(ref, msgs, done=False):
    root = guid(f"thread {ref} 0")
    legacy = "[Threaded comment]\n\nComment:\n    " + msgs[0][1] + "".join("\nReply:\n    " + m_[1] for m_ in msgs[1:])
    co.comments.append((ref, "tc=" + root, legacy, dict(uid=root)))
    for i, (who, text) in enumerate(msgs):
        gid = guid(f"thread {ref} {i}")
        at_ = text.find("@")
        men = ""
        if at_ >= 0:
            target = next(p_ for p_ in PEOPLE if text[at_ + 1:].startswith(p_))
            men = f'<mentions><mention mentionpersonId="{PEOPLE[target]}" mentionId="{guid("mention " + ref)}" startIndex="{at_}" length="{len(target) + 1}"/></mentions>'
        co.threads.append(f'<threadedComment ref="{ref}" dT="2026-01-02T10:{i:02d}:00.00" personId="{PEOPLE[who]}" id="{gid}"{att(parentId=root if i else None, done=1 if done and not i else None)}><text>{escape(text)}</text>{men}</threadedComment>')


co.set("A21", "Threaded comment with replies"), thread("A21", [("Alice Example", "Is this number right?"), ("Bob Example", "Yes, I counted twice."), ("Alice Example", "Thank you @Bob Example")])
co.set("A23", "Resolved thread"), thread("A23", [("Bob Example", "Please check the date."), ("Alice Example", "Done.")], True)
part("xl/persons/person.xml", f'<personList xmlns="http://schemas.microsoft.com/office/spreadsheetml/2018/threadedcomments" xmlns:x="{NS}">' + "".join(f'<person displayName="{p_}" id="{g_}" userId="{p_.split()[0].lower()}@example.org" providerId="None"/>' for p_, g_ in PEOPLE.items()) + "</personList>", "application/vnd.ms-excel.person+xml")

# ---------------------------------------------------------------- hyperlinks
hy = Sheet("Hyperlinks", "Hyperlinks", ["web link", "link with a fragment and query", "mail link with a subject", "link to another sheet", "link to a range", "link to a defined name", "screen tips", "one link on several cells", "HYPERLINK function", "a link without the hyperlink style"], [34, 40, 46], tab=9)
hy.row("A4", ["Kind", "Link", "Target"], HDR)
for i, (kind, text, kw) in enumerate([
    ("Web", "example.org", dict(url="https://example.org/")), ("Web with screen tip", "A page", dict(url="https://example.org/page?item=1&lang=en#part", tooltip="Opens a made-up page")), ("Mail", "alice@example.org", dict(url="mailto:alice@example.org?subject=Kitchen%20sink")),
    ("Other sheet", "To the overview", dict(location="Overview!A1", display="To the overview")), ("Range, sheet name with spaces", "To the pivot source", dict(location="'Pivot source'!A4:F22", tooltip="Selects the data")), ("Defined name", "To the quantities", dict(location="Quantities"))], 5):
    hy.set(f"A{i}", kind), hy.set(f"B{i}", text, HYPER), hy.set(f"C{i}", kw.get("url") or kw["location"], MONO), hy.link(f"B{i}", **kw)
hy.set("A11", "Function, web"), hy.set("B11", "Formula link", HYPER, f='HYPERLINK("https://example.org/","Formula link")')
hy.set("A12", "Function, inside the file"), hy.set("B12", "Back to A1", HYPER, f='HYPERLINK("#Overview!A1","Back to A1")')
hy.set("A13", "One link on four cells"), hy.table("B13", [["one", "two"], ["three", "four"]], HYPER), hy.link("B13:C14", url="https://example.org/area")
hy.set("A15", "No link formatting"), hy.set("B15", "plain looking link"), hy.link("B15", url="https://example.org/plain")

# ---------------------------------------------------------------- form controls
fc = Sheet("Form controls", "Form controls", ["button without a macro", "check boxes", "option buttons in a group box", "list box", "combo box", "spin button", "scroll bar", "label", "linked cells and an input range"], [20, 14, 14, 14, 14, 14, 14], tab=9)
fc.row("A4", ["Linked cell", "Value"], HDR)
fc.table("A5", [["Check box", True], ["Option button", 2], ["List box", 3], ["Combo box", 1], ["Spin button", 40], ["Scroll bar", 25]])
fc.set("D4", "Input range", HDR), fc.table("D5", [["Soup"], ["Bread"], ["Tea"], ["Cake"]])
fc.set("A13", "Chosen in the list box"), fc.set("B13", "Tea", f="INDEX(D5:D8,B7)")


def control(kind, anchor, text, data, style="", attrs=""):
    c1, r1, c2, r2 = anchor
    label = f'<v:textbox style="mso-direction-alt:auto" o:singleclick="f"><div style="text-align:{"center" if kind == "Button" else "left"}"><font face="Arial" size="180" color="#000000">{text}</font></div></v:textbox>' if text else ""
    fc.vml_shapes.append(f'<v:shape id="SHAPEID" type="#_x0000_t201" style="position:absolute;margin-left:{c1 * 80}pt;margin-top:{r1 * 15}pt;width:{(c2 - c1) * 80}pt;height:{(r2 - r1) * 15}pt;z-index:{len(fc.vml_shapes) + 1}{style}" {attrs} o:insetmode="auto">{label}'
                         f'<x:ClientData ObjectType="{kind}"><x:Anchor>{c1}, 5, {r1}, 2, {c2}, 0, {r2}, 2</x:Anchor><x:PrintObject>True</x:PrintObject><x:AutoFill>False</x:AutoFill>{data}</x:ClientData></v:shape>')


clear = 'filled="f" fillcolor="window [65]" stroked="f" strokecolor="windowText [64]"'
face = 'o:button="t" fillcolor="buttonFace [67]" strokecolor="windowText [64]"'
x_el = lambda **kw: "".join(f"<x:{k}/>" if v_ is True else f"<x:{k}>{v_}</x:{k}>" for k, v_ in kw.items())
control("Button", (0, 14, 1, 16), "Push button", x_el(TextHAlign="Center", TextVAlign="Center"), attrs=face)
control("Checkbox", (1, 14, 2, 16), "Checked", x_el(AutoLine="False", TextVAlign="Center", Checked=1, FmlaLink="$B$5", NoThreeD=True), attrs=clear)
control("Checkbox", (2, 14, 3, 16), "Mixed", x_el(AutoLine="False", TextVAlign="Center", Checked=2, NoThreeD=True), attrs=clear)
control("GBox", (0, 17, 2, 22), "Group box", x_el(AutoLine="False", NoThreeD=True), attrs=clear)
control("Radio", (0, 18, 1, 20), "Option 1", x_el(AutoLine="False", TextVAlign="Center", FirstButton=True, FmlaLink="$B$6", NoThreeD=True), attrs=clear)
control("Radio", (0, 20, 1, 22), "Option 2", x_el(AutoLine="False", TextVAlign="Center", Checked=1, FmlaLink="$B$6", NoThreeD=True), attrs=clear)
control("Label", (3, 14, 4, 16), "A label", x_el(AutoLine="False"), attrs=clear)
control("List", (2, 17, 3, 22), "", x_el(Val=0, Min=0, Max=0, Inc=1, Page=4, Dx=16, FmlaRange="$D$5:$D$8", FmlaLink="$B$7", Sel=3, NoThreeD2=True, SelType="Single", LCT="Normal"), attrs='fillcolor="window [65]" strokecolor="windowText [64]"')
control("Drop", (3, 17, 4, 18), "", x_el(Val=0, Min=0, Max=0, Inc=1, Page=8, Dx=16, FmlaRange="$D$5:$D$8", FmlaLink="$B$8", Sel=1, NoThreeD2=True, SelType="Single", LCT="Normal", DropStyle="Combo", DropLines=8), attrs='fillcolor="window [65]" strokecolor="windowText [64]"')
control("Spin", (4, 14, 5, 17), "", x_el(FmlaLink="$B$9", Val=40, Min=0, Max=100, Inc=5, Page=10, Dx=16), attrs="")
control("Scroll", (3, 20, 6, 21), "", x_el(FmlaLink="$B$10", Val=25, Min=0, Max=100, Inc=1, Page=10, Horiz=True, Dx=16), attrs="")

# ---------------------------------------------------------------- protection
pr_ = Sheet("Protection", "Sheet and cell protection", ["sheet protection without a password", "unlocked cells", "a hidden formula", "allowed actions: format cells and sort", "a named editable range", "locked objects and scenarios", "locked workbook structure without a password"], [34, 20, 50], tab=10)
pr_.row("A4", ["Cell", "Value", "Note"], HDR)
pr_.table("A5", [["Locked (default)", 10], ["Unlocked", 20], ["Locked, formula hidden"], ["Unlocked, formula hidden"], ["Named range Free_Entry", 30]])
pr_.set("B6", 20, S.xf(fill=solid("FFF8E1"), prot=dict(locked=0))), pr_.set("B7", 30, S.xf(prot=dict(hidden=1)), f="B5+B6"), pr_.set("B8", 60, S.xf(fill=solid("FFF8E1"), prot=dict(locked=0, hidden=1)), f="B7*2")
pr_.table("C5", [["Cannot be changed"], ["Can be changed"], ["The formula bar stays empty"], ["Can be overwritten"], ["Listed under allowed edit ranges"]], NOTE)
pr_.x["sheetProtection"] = '<sheetProtection sheet="1" objects="1" scenarios="1" formatCells="0" sort="0"/>'
pr_.x["protectedRanges"] = '<protectedRanges><protectedRange sqref="B9" name="Free_Entry"/></protectedRanges>'

# ---------------------------------------------------------------- print setup
pt = Sheet("Print setup", "Print setup", ["print area", "repeated title rows and columns", "different first, odd and even headers and footers", "page number, date, sheet and file fields", "font, size and colour codes", "a header picture", "manual row and column breaks", "scale 85%", "landscape", "over, then down", "first page number 5", "gridlines and headings", "centred on the page", "notes at the end", "errors printed as dashes"], [16] + [12] * 11, tab=10)
pt.row("A4", ["Row"] + [f"Column {i}" for i in range(1, 12)], HDR)
for i in range(1, 61):
    pt.row(f"A{4 + i}", [f"Row {i}"] + [i * j for j in range(1, 12)])
pt.set("C6", Err("#N/A"), f="NA()")
pt.set("N4", "Outside the print area")
pt.fit = False
pt.x["printOptions"] = '<printOptions horizontalCentered="1" verticalCentered="1" headings="1" gridLines="1"/>'
pt.x["pageMargins"] = '<pageMargins left="0.4" right="0.4" top="1" bottom="0.9" header="0.3" footer="0.3"/>'
pt.x["pageSetup"] = '<pageSetup paperSize="9" scale="85" firstPageNumber="5" pageOrder="overThenDown" orientation="landscape" cellComments="atEnd" useFirstPageNumber="1" errors="dash"/>'
hf = lambda k, s_: f"<{k}>{escape(s_)}</{k}>"
pt.x["headerFooter"] = ('<headerFooter differentOddEven="1" differentFirst="1">' + hf("oddHeader", "&LOdd page&C&\"Arial,Bold\"&14Print setup&R&G") + hf("oddFooter", "&L&F&CPage &P of &N&R&D &T") + hf("evenHeader", "&L&IEven page&I&C&U&A&U&R&KC8553DRed text")
                        + hf("evenFooter", "&CNext page is &P+1, a && sign") + hf("firstHeader", "&CFirst page only, H&Y2&YO, x&X2&X") + hf("firstFooter", "&C&SDraft&S") + "</headerFooter>")
pt.x["rowBreaks"] = '<rowBreaks count="2" manualBreakCount="2"><brk id="24" max="16383" man="1"/><brk id="44" max="16383" man="1"/></rowBreaks>'
pt.x["colBreaks"] = '<colBreaks count="1" manualBreakCount="1"><brk id="7" max="1048575" man="1"/></colBreaks>'
name("_xlnm.Print_Area", "'Print setup'!$A$1:$L$64", pt.n - 1), name("_xlnm.Print_Titles", "'Print setup'!$A:$A,'Print setup'!$4:$4", pt.n - 1)
rel("xl/drawings/vmlDrawingHF.vml", "image", "../media/plate.png")
part("xl/drawings/vmlDrawingHF.vml", (VML_HEAD + '<o:shapelayout v:ext="edit"><o:idmap v:ext="edit" data="90"/></o:shapelayout><v:shapetype id="_x0000_t75" coordsize="21600,21600" o:spt="75" o:preferrelative="t" path="m@4@5l@4@11@9@11@9@5xe" filled="f" stroked="f"><v:stroke joinstyle="miter"/><v:formulas>'
     + "".join(f'<v:f eqn="{e_}"/>' for e_ in ("if lineDrawn pixelLineWidth 0", "sum @0 1 0", "sum 0 0 @1", "prod @2 1 2", "prod @3 21600 pixelWidth", "prod @3 21600 pixelHeight", "sum @0 0 1", "prod @6 1 2", "prod @7 21600 pixelWidth", "sum @8 21600 0", "prod @7 21600 pixelHeight", "sum @10 21600 0"))
     + '</v:formulas><v:path o:extrusionok="f" gradientshapeok="t" o:connecttype="rect"/><o:lock v:ext="edit" aspectratio="t"/></v:shapetype><v:shape id="RH" o:spid="_x0000_s92161" type="#_x0000_t75" style="position:absolute;margin-left:0;margin-top:0;width:36pt;height:36pt;z-index:1"><v:imagedata o:relid="rId1" o:title="plate"/><o:lock v:ext="edit" rotation="t"/></v:shape></xml>').encode())
pt.x["legacyDrawingHF"] = f'<legacyDrawingHF r:id="{pt.rel("vmlDrawing", "../drawings/vmlDrawingHF.vml")}"/>'

# ---------------------------------------------------------------- views
fz = Sheet("Frozen panes", "Frozen panes", ["frozen rows and columns", "a scrolled start position", "zoom 120%", "a selection of several ranges"], [14] + [11] * 14, span=8, tab=10)
fz.row("B4", [f"Head {i}" for i in range(1, 15)], HDR)
for i in range(1, 41):
    fz.row(f"A{4 + i}", [f"Line {i}"] + [i + j for j in range(1, 15)], [BOLD] + [0] * 14)
fz.view = dict(zoomScale=120, zoomScaleNormal=120)
fz.view_inner = ('<pane xSplit="1" ySplit="4" topLeftCell="D11" activePane="bottomRight" state="frozen"/><selection pane="topRight" activeCell="D1" sqref="D1"/><selection pane="bottomLeft" activeCell="A11" sqref="A11"/>'
                 '<selection pane="bottomRight" activeCell="E13" activeCellId="1" sqref="H12:I14 E13"/>')
sl = Sheet("Split panes", "Split panes", ["a split without freezing", "four panes", "no gridlines", "no headings", "zeros hidden", "zoom 80%"], [14] * 8, tab=10)
sl.table("A4", [[(i * j) % 5 for j in range(8)] for i in range(40)])
sl.view = dict(showGridLines=0, showRowColHeaders=0, showZeros=0, zoomScale=80, zoomScaleNormal=80)
sl.view_inner = '<pane xSplit="4000" ySplit="3000" topLeftCell="D12" activePane="bottomRight"/><selection pane="topRight" activeCell="D1" sqref="D1"/><selection pane="bottomLeft" activeCell="A12" sqref="A12"/><selection pane="bottomRight" activeCell="D12" sqref="D12"/>'
pb = Sheet("Page break view", "Page break preview", ["page break preview", "its own zoom levels", "a manual break inside a fitted width", "a coloured gridline"], [14] * 6, tab=10)
pb.table("A4", [[i * 10 + j for j in range(6)] for i in range(60)])
pb.view = dict(defaultGridColor=0, view="pageBreakPreview", colorId=12, zoomScale=60, zoomScaleNormal=100, zoomScaleSheetLayoutView=60)
pb.x["rowBreaks"] = '<rowBreaks count="1" manualBreakCount="1"><brk id="30" max="16383" man="1"/></rowBreaks>'
pl = Sheet("Page layout view", "Page layout view", ["page layout view", "a header shown on the sheet", "formulas shown instead of results"], [14] * 6, tab=10)
pl.table("A4", [[1, 2, 3], [4, 5, 6]])
for i in (4, 5):
    pl.set(f"D{i}", sum(pl.value(i, c_) for c_ in (1, 2, 3)), f=f"SUM(A{i}:C{i})")
pl.view = dict(showFormulas=1, view="pageLayout", zoomScaleNormal=100)
pl.x["headerFooter"] = "<headerFooter><oddHeader>&amp;CPage layout header</oddHeader><oddFooter>&amp;RPage &amp;P</oddFooter></headerFooter>"

rt = Sheet("Right to left", "\u05d2\u05d9\u05dc\u05d9\u05d5\u05df \u05de\u05d9\u05de\u05d9\u05df \u05dc\u05e9\u05de\u05d0\u05dc", ["a right-to-left sheet", "Hebrew and Arabic text", "mixed direction text", "a picture and a chart on a mirrored sheet"], [22, 14, 14, 30, 11, 11], tab=10)
rt.view = dict(rightToLeft=1)
rt.row("A4", ["\u05e4\u05e8\u05d9\u05d8", "\u05db\u05de\u05d5\u05ea", "\u05de\u05d7\u05d9\u05e8", "\u0645\u0644\u0627\u062d\u0638\u0629"], HDR)
for i, (it, qty, pr, nt) in enumerate([("\u05db\u05e3", 12, 4.5, "\u0645\u0644\u0639\u0642\u0629"), ("\u05de\u05d6\u05dc\u05d2", 8, 3, "\u0634\u0648\u0643\u0629"), ("\u05e1\u05db\u05d9\u05df (knife)", 5, 7.25, "\u0633\u0643\u064a\u0646 123")], 5):
    rt.row(f"A{i}", [it, qty, pr, nt])
rt.set("A8", "\u05e1\u05da \u05d4\u05db\u05d5\u05dc", BOLD), rt.set("B8", 25, BOLD, f="SUM(B5:B7)"), rt.set("C8", 12 * 4.5 + 24 + 36.25, BOLD, f="SUMPRODUCT(B5:B7,C5:C7)")
dr = Drawing(rt)
IMG = dr.rel("image", "../media/plate.png")
dr.one("A10", 72, 72, picture("Plate on a mirrored sheet", geom="rect", w=72, h=72))
dr.two("B10", "E24", dr.chart(chart("\u05db\u05de\u05d5\u05ea", bars([ser("bar", 0, rt, "B4", "A5:A7", "B5:B7")]) + axis("cat", 101, 102, "b", rev_=True) + axis("val", 102, 101, "r"), ""), "Quantities, first item on the right"))

# ---------------------------------------------------------------- scenarios and consolidation
sn = Sheet("Scenarios", "Scenarios", ["three scenarios", "locked and hidden flags", "a result cell", "scenario comments and users", "watched cell"], [30, 16, 40], tab=10)
sn.table("A4", [["Guests", 20], ["Price per guest", 15], ["Fixed cost", 120]])
sn.set("A7", "Result", BOLD), sn.set("B7", 180, BOLD, f="B4*B5-B6"), sn.set("C7", "Best case 480, worst case 0", NOTE)
sn.x["scenarios"] = '<scenarios current="0" show="0" sqref="B7">' + "".join(
    f'<scenario name="{n_}" locked="1"{att(hidden=h_)} count="2" user="{u_}" comment="{c_}"><inputCells r="B4" val="{a_}"/><inputCells r="B5" val="{b_}"/></scenario>' for n_, h_, u_, c_, a_, b_ in (
        ("Expected", None, "Alice Example", "Same as the sheet", 20, 15), ("Best case", None, "Alice Example", "Full house", 40, 15), ("Worst case", 1, "Bob Example", "Rain", 10, 12))) + "</scenarios>"
sn.x["cellWatches"] = '<cellWatches><cellWatch r="B7"/></cellWatches>'
cn = Sheet("Consolidation", "Consolidation", ["consolidation settings with two source ranges", "row and column labels", "the consolidated result as values"], [24, 14, 14, 40], tab=10)
STOCKS = {"North stock": [("Spoon", 30, 3), ("Fork", 12, 4), ("Pan", 7, 25)], "South stock": [("Spoon", 45, 3), ("Fork", 9, 4), ("Pan", 21, 25)]}
cn.row("A4", ["", "Pieces", "Price"], HDR)
for i in range(3):
    nn, ss = (STOCKS[k][i] for k in STOCKS)
    cn.row(f"A{5 + i}", [nn[0], nn[1] + ss[1], nn[2] + ss[2]])
cn.set("D5", "Sums of North stock and South stock", NOTE)
cn.x["dataConsolidate"] = '<dataConsolidate leftLabels="1" topLabels="1"><dataRefs count="2"><dataRef ref="A4:C7" sheet="North stock"/><dataRef ref="A4:C7" sheet="South stock"/></dataRefs></dataConsolidate>'
for k, rows_ in STOCKS.items():
    st_ = Sheet(k, k, ["source of the consolidation and the 3D formula"], [24, 14, 14, 20], tab=10)
    st_.row("A4", ["Item", "Pieces", "Price"], HDR), st_.table("A5", rows_)

# ---------------------------------------------------------------- properties, custom XML, hidden sheets
cu = Sheet("Properties and custom XML", "Document properties and custom XML", ["title, subject, keywords, category, status and version", "custom properties of five types", "a property linked to a name", "a custom XML part with its own schema reference"], [30, 30, 50], tab=10)
cu.row("A4", ["Property", "Type", "Value"], HDR)
cu.table("A5", [["Recipe", "text", "Kitchen sink soup"], ["Servings", "whole number", "4"], ["Weight", "decimal", "1.25"], ["Vegetarian", "yes or no", "yes"], ["Cooked on", "date", "2026-01-02"], ["Linked value", "linked to the name Local_Value", "12"]])
cu.set("A12", "The custom XML part customXml/item1.xml holds a small recipe in the namespace https://example.org/recipe", NOTE)
lk = Sheet("Lookup data", "Lookup data", ["a hidden sheet", "source of the validation lists"], [20, 20, 40], state="hidden")
lk.row("A4", ["Colour"], HDR), lk.table("A5", [["Red"], ["Green"], ["Blue"], ["Yellow"]])
name("Colours", "'Lookup data'!$A$5:$A$8")
vh = Sheet("Very hidden", "Very hidden sheet", ["a very hidden sheet, listed only in the VBA editor or the file itself"], [40, 20], state="veryHidden")
vh.set("A4", "The answer"), vh.set("B4", 42)

# ---------------------------------------------------------------- overview
overview.row("A4", ["No.", "Sheet", "Features", "State", "Covers"], HDR)
HYPER_TOP = S.xf(f=font(c=10, u="single"), align=dict(vertical="top"), style=next(i for i, x_ in enumerate(S.named) if '"Hyperlink"' in x_))
r = 5
total = 0
for s_ in SHEETS[1:]:
    overview.set(f"A{r}", s_.n - 1, TOP)
    if s_.state or s_.kind == "chartsheet":
        overview.set(f"B{r}", s_.name, TOP)
    else:
        overview.set(f"B{r}", s_.name, HYPER_TOP), overview.link(f"B{r}", location=f"{s_.q}!A1", display=s_.name)
    overview.set(f"C{r}", len(s_.covers), TOP), overview.set(f"D{r}", {"hidden": "hidden", "veryHidden": "very hidden"}.get(s_.state, "chart sheet" if s_.kind == "chartsheet" else "visible"), S.xf(align=dict(vertical="top", horizontal="left", indent=1)))
    text = ", ".join(s_.covers)
    overview.set(f"E{r}", text, WRAP)
    overview.rows[r] = dict(ht=15 * math.ceil(len(text) / 92), customHeight=1)
    total += len(s_.covers)
    r += 1
overview.set(f"B{r}", "Total", BOLD), overview.set(f"C{r}", total, BOLD, f=f"SUM(C5:C{r - 1})")
overview.set(f"B{r + 1}", "Pivot source, revenue"), overview.set(f"C{r + 1}", rev(), f=f"SUM('Pivot source'!F5:F{END})")
overview.set(f"B{r + 2}", "Formula cells in the workbook"), overview.set(f"C{r + 2}", sum(1 for s_ in SHEETS for c_ in s_.cells.values() if c_[2] is not None) + 0)
overview.view = dict(tabSelected=1)
overview.view_inner = '<pane ySplit="4" topLeftCell="A5" activePane="bottomLeft" state="frozen"/><selection pane="bottomLeft" activeCell="A5" sqref="A5"/>'

# ================================================================ package parts

THEME = [("dk1", '<a:sysClr val="windowText" lastClr="000000"/>'), ("lt1", '<a:sysClr val="window" lastClr="FFFFFF"/>')] + [(k, f'<a:srgbClr val="{c_}"/>') for k, c_ in (
    ("dk2", "23404A"), ("lt2", "F3EFE6"), ("accent1", "0B6E69"), ("accent2", "C8553D"), ("accent3", "FF9A3C"), ("accent4", "7F6BB3"), ("accent5", "5B9E48"), ("accent6", "3C78A8"), ("hlink", "1A5FB4"), ("folHlink", "7A3E9D"))]
ph = '<a:solidFill><a:schemeClr val="phClr"/></a:solidFill>'
tone = lambda a_, b_: f'<a:gradFill rotWithShape="1"><a:gsLst><a:gs pos="0"><a:schemeClr val="phClr"><a:tint val="{a_}"/></a:schemeClr></a:gs><a:gs pos="100000"><a:schemeClr val="phClr"><a:shade val="{b_}"/></a:schemeClr></a:gs></a:gsLst><a:lin ang="5400000" scaled="0"/></a:gradFill>'
fonts_ = lambda k, f_: f'<a:{k}Font><a:latin typeface="{f_}"/><a:ea typeface=""/><a:cs typeface=""/></a:{k}Font>'
part("xl/theme/theme1.xml", f'<a:theme xmlns:a="{A}" name="Kitchen sink"><a:themeElements><a:clrScheme name="Kitchen sink">' + "".join(f"<a:{k}>{x_}</a:{k}>" for k, x_ in THEME) + '</a:clrScheme><a:fontScheme name="Kitchen sink">' + fonts_("major", "Cambria") + fonts_("minor", "Calibri")
     + f'</a:fontScheme><a:fmtScheme name="Kitchen sink"><a:fillStyleLst>{ph}{tone(60000, 95000)}{tone(90000, 80000)}</a:fillStyleLst><a:lnStyleLst>' + "".join(f'<a:ln w="{w_}" cap="flat" cmpd="sng" algn="ctr">{ph}<a:prstDash val="solid"/></a:ln>' for w_ in (6350, 12700, 19050))
     + "</a:lnStyleLst><a:effectStyleLst>" + "<a:effectStyle><a:effectLst/></a:effectStyle>" * 3 + f"</a:effectStyleLst><a:bgFillStyleLst>{ph}{ph}{tone(90000, 90000)}</a:bgFillStyleLst></a:fmtScheme></a:themeElements><a:objectDefaults/><a:extraClrSchemeLst/></a:theme>", CT_DML + "theme+xml")

for s_ in SHEETS:
    s_.finish()

WB = "xl/workbook.xml"
wb = f'<workbook xmlns="{NS}" xmlns:r="{R}"><fileVersion appName="xl" lastEdited="7" lowestEdited="7"/><workbookPr defaultThemeVersion="166925"/><workbookProtection lockStructure="1"/><bookViews><workbookView xWindow="0" yWindow="0" windowWidth="28800" windowHeight="15000" tabRatio="800" firstSheet="0" activeTab="0"/></bookViews><sheets>'
for s_ in SHEETS:
    wb += f'<sheet{att(name=s_.name, sheetId=s_.n, state=s_.state, r__id=rel(WB, s_.kind, s_.path[3:]))}/>'
wb += "</sheets><definedNames>" + "".join(x_ for _, x_ in sorted(NAMES)) + "</definedNames>"
wb += '<calcPr calcId="191029" iterate="1" iterateCount="100" iterateDelta="1E-9"/>'
wb += f'<pivotCaches><pivotCache cacheId="1" r:id="{rel(WB, "pivotCacheDefinition", "pivotCache/pivotCacheDefinition1.xml")}"/></pivotCaches></workbook>'
part(WB, wb, CT_SML + "sheet.main+xml")
rel(WB, "theme", "theme/theme1.xml"), rel(WB, "styles", "styles.xml"), rel(WB, "sharedStrings", "sharedStrings.xml")
rel(WB, "sheetMetadata", "metadata.xml"), rel(WB, "customXml", "../customXml/item1.xml")
rel(WB, "http://schemas.microsoft.com/office/2017/10/relationships/person", "persons/person.xml")
part("xl/styles.xml", S.xml(TABLE_STYLES), CT_SML + "styles+xml")
part("xl/sharedStrings.xml", f'<sst xmlns="{NS}" count="{next(SST_COUNT)}" uniqueCount="{len(SST)}">' + "".join(f"<si>{x_}</si>" for x_ in SST) + "</sst>", CT_SML + "sharedStrings+xml")
part("xl/metadata.xml", f'<metadata xmlns="{NS}" xmlns:xda="http://schemas.microsoft.com/office/spreadsheetml/2017/dynamicarray"><metadataTypes count="1"><metadataType name="XLDAPR" minSupportedVersion="120000" copy="1" pasteAll="1" pasteValues="1" merge="1" splitFirst="1" rowColShift="1" clearFormats="1" clearComments="1" assign="1" coerce="1" cellMeta="1"/></metadataTypes>'
     '<futureMetadata name="XLDAPR" count="1"><bk><extLst><ext uri="{bdbb8cdc-fa1e-496e-a857-3c3f30c029c3}"><xda:dynamicArrayProperties fDynamic="1" fCollapsed="0"/></ext></extLst></bk></futureMetadata><cellMetadata count="1"><bk><rc t="1" v="0"/></bk></cellMetadata></metadata>', CT_SML + "sheetMetadata+xml")

part("customXml/item1.xml", '<recipe xmlns="https://example.org/recipe" servings="4"><title>Kitchen sink soup</title><step n="1">Add everything.</step><step n="2">Stir.</step></recipe>')
part("customXml/itemProps1.xml", f'<ds:datastoreItem ds:itemID="{guid("custom xml")}" xmlns:ds="http://schemas.openxmlformats.org/officeDocument/2006/customXml"><ds:schemaRefs><ds:schemaRef ds:uri="https://example.org/recipe"/></ds:schemaRefs></ds:datastoreItem>', CT_DML + "customXmlProperties+xml")
rel("customXml/item1.xml", "customXmlProps", "itemProps1.xml")
part("docProps/core.xml", f'<cp:coreProperties xmlns:cp="{PKG}/metadata/core-properties" xmlns:dc="http://purl.org/dc/elements/1.1/" xmlns:dcterms="http://purl.org/dc/terms/" xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance"><dc:title>OOXML kitchen-sink test: Spreadsheet Editor</dc:title><dc:subject>Test file</dc:subject><dc:creator>{GENERATOR}</dc:creator>'
     f'<cp:keywords>test; xlsx; kitchen sink</cp:keywords><dc:description>One workbook with one feature group per sheet</dc:description><cp:lastModifiedBy>{GENERATOR}</cp:lastModifiedBy><cp:revision>1</cp:revision><dcterms:created xsi:type="dcterms:W3CDTF">{STAMP}</dcterms:created><dcterms:modified xsi:type="dcterms:W3CDTF">{STAMP}</dcterms:modified>'
     "<cp:category>Testing</cp:category><cp:contentStatus>Final</cp:contentStatus><cp:version>1.0</cp:version></cp:coreProperties>", "application/vnd.openxmlformats-package.core-properties+xml")
VT = "http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes"
part("docProps/app.xml", '<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties"><Application>' + GENERATOR + "</Application><Manager>Alice Example</Manager><Company>Example</Company><AppVersion>16.0300</AppVersion></Properties>", CT_DML + "extended-properties+xml")
props = [("Recipe", "<vt:lpwstr>Kitchen sink soup</vt:lpwstr>", ""), ("Servings", "<vt:i4>4</vt:i4>", ""), ("Weight", "<vt:r8>1.25</vt:r8>", ""), ("Vegetarian", "<vt:bool>true</vt:bool>", ""), ("Cooked on", f"<vt:filetime>{STAMP}</vt:filetime>", ""), ("Linked value", "<vt:lpwstr>12</vt:lpwstr>", ' linkTarget="Local_Value"')]
part("docProps/custom.xml", f'<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/custom-properties" xmlns:vt="{VT}">' + "".join(f'<property fmtid="{{D5CDD505-2E9C-101B-9397-08002B2CF9AE}}" pid="{i}" name="{n_}"{l_}>{x_}</property>' for i, (n_, x_, l_) in enumerate(props, 2)) + "</Properties>", CT_DML + "custom-properties+xml")
rel("", "officeDocument", WB), rel("", "custom-properties", "docProps/custom.xml"), rel("", "extended-properties", "docProps/app.xml")
rel("", PKG + "/relationships/metadata/core-properties", "docProps/core.xml")

if __name__ == "__main__":
    out = sys.argv[1] if len(sys.argv) > 1 else OUT
    write(out)
    print(f"{out}: {len(SHEETS)} sheets, {total + len(overview.covers)} features, {FUNCS_N} functions, {len(FILES)} parts")
