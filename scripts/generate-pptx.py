#!/usr/bin/env python3
"""Writes presentation-editor-ooxml-kitchen-sink-test.pptx. Standard library only, same bytes on every run.

Coordinates in this script are points (1 pt = 12700 EMU), the slide is 960 x 540 pt.
"""
import io, itertools, math, os, struct, sys, zipfile, zlib
from xml.sax.saxutils import escape

OUT = sys.argv[1] if len(sys.argv) > 1 else os.path.join(
    os.path.dirname(os.path.abspath(__file__)), "presentation-editor-ooxml-kitchen-sink-test.pptx")
A = "http://schemas.openxmlformats.org/drawingml/2006/main"
P = "http://schemas.openxmlformats.org/presentationml/2006/main"
R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
C = "http://schemas.openxmlformats.org/drawingml/2006/chart"
DGM = "http://schemas.openxmlformats.org/drawingml/2006/diagram"
MC = "http://schemas.openxmlformats.org/markup-compatibility/2006"
A14 = "http://schemas.microsoft.com/office/drawing/2010/main"
P14 = "http://schemas.microsoft.com/office/powerpoint/2010/main"
P15 = "http://schemas.microsoft.com/office/powerpoint/2012/main"
P159 = "http://schemas.microsoft.com/office/powerpoint/2015/09/main"
M = "http://schemas.openxmlformats.org/officeDocument/2006/math"
NS = f'xmlns:a="{A}" xmlns:r="{R}" xmlns:p="{P}"'
HEAD = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
RT = R + "/"
CT = "application/vnd.openxmlformats-officedocument."
PM = CT + "presentationml."
DATE = "2024-01-15T10:00:00"


def E(pt):
    return int(round(pt * 12700))


def guid(n):
    return "{%08X-1111-4222-8333-%012X}" % (0xC0DE0000 + n, n)


# ---------------------------------------------------------------- package
class Package:
    def __init__(self):
        self.parts, self.types, self.rels = {}, {}, {}

    def add(self, name, data, ctype=None):
        assert name not in self.parts, name
        self.parts[name] = data
        if ctype:
            self.types[name] = ctype

    def rel(self, src, rtype, target, external=False):
        """Relate part src to target, returns the relationship id. The same pair is related once."""
        lst = self.rels.setdefault(src, [])
        if not external:
            target = os.path.relpath(target, os.path.dirname(src) or ".")
        item = (rtype if rtype.startswith("http") else RT + rtype, target, external)
        if item not in lst:
            lst.append(item)
        return "rId%d" % (lst.index(item) + 1)

    def save(self, path):
        for src, lst in self.rels.items():
            d, b = os.path.split(src)
            body = "".join('<Relationship Id="rId%d" Type="%s" Target="%s"%s/>' % (
                i + 1, t, escape(tg), ' TargetMode="External"' if ext else "") for i, (t, tg, ext) in enumerate(lst))
            self.parts[os.path.join(d, "_rels", b + ".rels")] = HEAD + (
                '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">%s</Relationships>' % body)
        defaults = {"rels": "application/vnd.openxmlformats-package.relationships+xml", "xml": "application/xml",
                    "png": "image/png", "svg": "image/svg+xml", "wav": "audio/wav", "xlsx": CT + "spreadsheetml.sheet"}
        used = {n.rsplit(".", 1)[1] for n in self.parts}
        ct = HEAD + '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">' + "".join(
            f'<Default Extension="{k}" ContentType="{v}"/>' for k, v in defaults.items() if k in used) + "".join(
            f'<Override PartName="/{k}" ContentType="{v}"/>' for k, v in sorted(self.types.items())) + "</Types>"
        with open(path, "wb") as f:
            f.write(zip_bytes([("[Content_Types].xml", ct)] + sorted(self.parts.items())))


def zip_bytes(items):
    buf = io.BytesIO()
    with zipfile.ZipFile(buf, "w") as z:
        for name, data in items:
            zi = zipfile.ZipInfo(name, (2024, 1, 15, 10, 0, 0))
            zi.compress_type, zi.create_system, zi.external_attr = zipfile.ZIP_DEFLATED, 0, 0
            z.writestr(zi, data.encode() if isinstance(data, str) else data, compresslevel=9)
    return buf.getvalue()


pkg = Package()


# ---------------------------------------------------------------- generated media
def png(w, h, pixel):
    raw = b"".join(b"\0" + b"".join(bytes(pixel(x, y)) for x in range(w)) for y in range(h))
    ch = lambda t, d: struct.pack(">I", len(d)) + t + d + struct.pack(">I", zlib.crc32(t + d))
    return (b"\x89PNG\r\n\x1a\n" + ch(b"IHDR", struct.pack(">IIBBBBB", w, h, 8, 6, 0, 0, 0))
            + ch(b"pHYs", struct.pack(">IIB", 3780, 3780, 1)) + ch(b"IDAT", zlib.compress(raw, 9)) + ch(b"IEND", b""))


def scene(x, y):
    if (x - 235) ** 2 + (y - 50) ** 2 < 26 ** 2:
        return 250, 214, 90, 255
    if y > 120 + 22 * math.sin(x / 38):
        return 58, 122 - (y - 100) // 3, 78, 255
    if y > 88 + 30 * abs(math.sin(x / 55 + 1)):
        return 104, 128, 158, 255
    return 150 + y // 2, 196 + y // 4, 236, 255


def ring(x, y):
    d = math.hypot(x - 60, y - 60)
    return (47, 109, 181, 255) if 30 < d < 55 else (217, 114, 46, 128) if d <= 30 else (0, 0, 0, 0)


SVG = ('<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 120 120" width="120" height="120">'
       '<circle cx="60" cy="60" r="42.5" fill="none" stroke="#2F6DB5" stroke-width="25"/>'
       '<circle cx="60" cy="60" r="30" fill="#D9722E" fill-opacity="0.5"/></svg>')
RATE = 8000
TONE = b"".join(struct.pack("<h", int(9000 * math.sin(2 * math.pi * (440 if i < 2000 else 660) * i / RATE)
                                     * min(1, i / 200, (4000 - i) / 200))) for i in range(4000))
WAV = (b"RIFF" + struct.pack("<I", 36 + len(TONE)) + b"WAVEfmt " + struct.pack("<IHHIIHH", 16, 1, 1, RATE, RATE * 2, 2, 16)
       + b"data" + struct.pack("<I", len(TONE)) + TONE)
MEDIA = {k: "ppt/media/" + k for k in ("scene.png", "ring.png", "tile.png", "bullet.png", "ring.svg", "tone.wav")}
pkg.add(MEDIA["scene.png"], png(300, 180, scene))
pkg.add(MEDIA["ring.png"], png(120, 120, ring))
pkg.add(MEDIA["tile.png"], png(24, 24, lambda x, y: (47, 109, 181, 255) if (x // 12 + y // 12) % 2 else (230, 236, 245, 255)))
pkg.add(MEDIA["bullet.png"], png(16, 16, lambda x, y: (75, 155, 90, 255) if abs(x - 7.5) + abs(y - 7.5) < 8 else (0, 0, 0, 0)))
pkg.add(MEDIA["ring.svg"], SVG)
pkg.add(MEDIA["tone.wav"], WAV)


# ---------------------------------------------------------------- DrawingML helpers
def clr(c, mods=""):
    """'accent1', 'FF0000' or either with '+lumMod=75000+alpha=50000' transforms."""
    c, *t = c.split("+")
    mods += "".join("<a:%s%s/>" % (m.split("=")[0], ' val="%s"' % m.split("=")[1] if "=" in m else "") for m in t)
    tag = "srgbClr" if len(c) == 6 and all(x in "0123456789ABCDEF" for x in c) else "schemeClr"
    return f'<a:{tag} val="{c}">{mods}</a:{tag}>' if mods else f'<a:{tag} val="{c}"/>'


def solid(c):
    return f"<a:solidFill>{clr(c)}</a:solidFill>"


def grad(stops, tail='<a:lin ang="5400000" scaled="0"/>', attrs='rotWithShape="1"'):
    return f"<a:gradFill {attrs}><a:gsLst>" + "".join(
        f'<a:gs pos="{p}">{clr(c)}</a:gs>' for p, c in stops) + f"</a:gsLst>{tail}</a:gradFill>"


def patt(prst, fg="accent1", bg="bg1"):
    return f'<a:pattFill prst="{prst}"><a:fgClr>{clr(fg)}</a:fgClr><a:bgClr>{clr(bg)}</a:bgClr></a:pattFill>'


def ln(c="tx1", w=1, inner="", attrs=""):
    return f'<a:ln w="{E(w)}"{" " + attrs if attrs else ""}>{solid(c) if c else "<a:noFill/>"}{inner}</a:ln>'


NOFILL = "<a:noFill/>"


def run(text, sz=None, inner="", lang="en-GB", **attrs):
    if sz:
        attrs["sz"] = int(sz * 100)
    at = "".join(f' {k}="{v}"' for k, v in attrs.items())
    return f'<a:r><a:rPr lang="{lang}"{at}>{inner}</a:rPr><a:t>{escape(text)}</a:t></a:r>'


def para(runs="", ppr="", inner="", sz=None):
    """ppr: attributes, inner: children of a:pPr. Plain text without markup becomes one run."""
    if runs and not runs.startswith("<"):
        runs = run(runs, sz)
    pp = f"<a:pPr{' ' + ppr if ppr else ''}>{inner}</a:pPr>" if ppr or inner else ""
    return f"<a:p>{pp}{runs}</a:p>"


def paras(x, sz, algn=None):
    if not x:
        return '<a:p><a:endParaRPr lang="en-GB"/></a:p>'
    if x.startswith("<a:p>") or x.startswith("<a:p/>"):
        return x
    return "".join(para(l, f'algn="{algn}"' if algn else "", sz=sz) for l in x.split("\n"))


def geom(g):
    if g.startswith("<"):
        return g
    name, *adj = g.split("|")
    gd = "".join('<a:gd name="%s" fmla="val %s"/>' % tuple(a.split("=")) for a in adj)
    return f'<a:prstGeom prst="{name}"><a:avLst>{gd}</a:avLst></a:prstGeom>' if gd else f'<a:prstGeom prst="{name}"><a:avLst/></a:prstGeom>'


def xfrm(x, y, w, h, attrs="", tag="a:xfrm", child=""):
    return f'<{tag}{" " + attrs if attrs else ""}><a:off x="{E(x)}" y="{E(y)}"/><a:ext cx="{E(w)}" cy="{E(h)}"/>{child}</{tag}>'


def alt(choice, fallback, req, ns):
    decl = "".join(f' xmlns:{p}="{u}"' for p, u in ns.items())
    return (f'<mc:AlternateContent xmlns:mc="{MC}"><mc:Choice{decl} Requires="{req}">{choice}</mc:Choice>'
            f'<mc:Fallback>{fallback}</mc:Fallback></mc:AlternateContent>')


class Tree:
    """A shape tree that belongs to one part and hands out shape ids."""
    def __init__(self, part):
        self.part, self.x, self.id = part, [], 1

    def rel(self, t, target, ext=False):
        return pkg.rel(self.part, t, target, ext)

    def img(self, name):
        return self.rel("image", MEDIA[name])

    def nid(self):
        self.id += 1
        return self.id

    def cnv(self, name, descr="", inner="", hidden=False):
        i = self.nid()
        d = f' descr="{escape(descr, {chr(34): "&quot;"})}"' if descr else ""
        return i, f'<p:cNvPr id="{i}" name="{escape(name)}"{d}{" hidden=" + chr(34) + "1" + chr(34) if hidden else ""}' + (
            f">{inner}</p:cNvPr>" if inner else "/>")

    def add(self, xml):
        self.x.append(xml)

    def sp(self, x, y, w, h, text="", g="rect", fill="", line="", eff="", sz=12, body="", bodyin="", name=None, descr="",
           xf="", algn=None, nv="", style="", tb=False, lst="", emit=True, locks=""):
        """Shape. Text without markup is split at newlines; fill/line/eff are raw XML."""
        i, c = self.cnv(name or ("Text" if tb else "Shape") + f" {self.id + 1}", descr, nv)
        t = ""
        if text or not tb:
            t = f'<p:txBody><a:bodyPr{" " + body if body else ""}>{bodyin}</a:bodyPr><a:lstStyle>{lst}</a:lstStyle>{paras(text, sz, algn)}</p:txBody>'
        xml = (f'<p:sp><p:nvSpPr>{c}<p:cNvSpPr{" txBox=" + chr(34) + "1" + chr(34) if tb else ""}>{locks}</p:cNvSpPr><p:nvPr/></p:nvSpPr>'
               f'<p:spPr>{xfrm(x, y, w, h, xf)}{geom(g)}{fill}{line}{eff}</p:spPr>{style}{t}</p:sp>')
        if emit:
            self.add(xml)
            return i
        return xml

    def tb(self, x, y, w, h, text, sz=12, body='wrap="square" lIns="36000" tIns="18000" rIns="36000" bIns="18000"', **k):
        return self.sp(x, y, w, h, text, sz=sz, body=body, tb=True, fill=k.pop("fill", NOFILL), **k)

    def ph(self, typ, idx=None, text=None, pos=None, name=None, attrs="", body="", bodyin="", lst="", extra="", sz=None):
        i, c = self.cnv(name or f"{typ or 'Content'} Placeholder {self.id + 1}")
        t = f' type="{typ}"' if typ else ""
        ix = f' idx="{idx}"' if idx is not None else ""
        xf = xfrm(*pos) if pos else ""
        tx = "" if text is None else (f'<p:txBody><a:bodyPr{" " + body if body else ""}>{bodyin}</a:bodyPr>'
                                      f'<a:lstStyle>{lst}</a:lstStyle>{paras(text, sz)}</p:txBody>')
        self.add(f'<p:sp><p:nvSpPr>{c}<p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr><p:nvPr><p:ph{t}{attrs}{ix}/></p:nvPr></p:nvSpPr>'
                 f'<p:spPr>{xf}{extra}</p:spPr>{tx}</p:sp>')
        return i

    def pic(self, x, y, w, h, img="scene.png", blip="", tail=None, g="rect", xf="", more="", descr="", src="", name=None,
            nv="", nvpr="", ph="", attrs="", emit=True):
        i, c = self.cnv(name or f"Picture {self.id + 1}", descr, nv)
        tail = tail if tail is not None else "<a:stretch><a:fillRect/></a:stretch>"
        xml = (f'<p:pic><p:nvPicPr>{c}<p:cNvPicPr><a:picLocks noChangeAspect="1"/></p:cNvPicPr><p:nvPr>{ph}{nvpr}</p:nvPr></p:nvPicPr>'
               f'<p:blipFill{attrs}><a:blip r:embed="{self.img(img)}">{blip}</a:blip>{src}{tail}</p:blipFill>'
               f'<p:spPr>{xfrm(x, y, w, h, xf)}{geom(g)}{more}</p:spPr></p:pic>')
        if emit:
            self.add(xml)
            return i
        return xml

    def frame(self, x, y, w, h, uri, data, name, descr="", ph=""):
        i, c = self.cnv(name, descr)
        self.add(f'<p:graphicFrame><p:nvGraphicFramePr>{c}<p:cNvGraphicFramePr><a:graphicFrameLocks noGrp="1"/></p:cNvGraphicFramePr>'
                 f'<p:nvPr>{ph}</p:nvPr></p:nvGraphicFramePr>{xfrm(x, y, w, h, tag="p:xfrm")}'
                 f'<a:graphic><a:graphicData uri="{uri}">{data}</a:graphicData></a:graphic></p:graphicFrame>')
        return i

    def cxn(self, x, y, w, h, g="straightConnector1", st=None, end=None, line="", xf="", name=None):
        i, c = self.cnv(name or f"Connector {self.id + 1}")
        s = "".join(f'<a:{t} id="{v[0]}" idx="{v[1]}"/>' for t, v in (("stCxn", st), ("endCxn", end)) if v)
        self.add(f'<p:cxnSp><p:nvCxnSpPr>{c}<p:cNvCxnSpPr>{s}</p:cNvCxnSpPr><p:nvPr/></p:nvCxnSpPr>'
                 f'<p:spPr>{xfrm(x, y, w, h, xf)}{geom(g)}{line or ln("tx1", 1.5)}</p:spPr></p:cxnSp>')
        return i

    def group(self, x, y, w, h, ch, make, name="Group", xf="", fill="", eff="", emit=True):
        """ch: child coordinate box, make: called to add children."""
        i, c = self.cnv(name)
        outer, self.x = self.x, []
        make()
        inner, self.x = "".join(self.x), outer
        kid = f'<a:chOff x="{E(ch[0])}" y="{E(ch[1])}"/><a:chExt cx="{E(ch[2])}" cy="{E(ch[3])}"/>'
        self.add(f'<p:grpSp><p:nvGrpSpPr>{c}<p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>'
                 f'<p:grpSpPr>{xfrm(x, y, w, h, xf, child=kid)}{fill}{eff}</p:grpSpPr>{inner}</p:grpSp>')
        return i

    def csld(self, bg="", name=""):
        n = f' name="{escape(name)}"' if name else ""
        return (f'<p:cSld{n}>{"<p:bg>" + bg + "</p:bg>" if bg else ""}<p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/>'
                f'</p:nvGrpSpPr><p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/>'
                f'</a:xfrm></p:grpSpPr>{"".join(self.x)}</p:spTree></p:cSld>')


# ---------------------------------------------------------------- themes
def theme(n, name, colors, major, minor):
    keys = "dk1 lt1 dk2 lt2 accent1 accent2 accent3 accent4 accent5 accent6 hlink folHlink".split()
    cs = "".join(f'<a:{k}><a:srgbClr val="{v}"/></a:{k}>' for k, v in zip(keys, colors.split()))
    font = lambda t, f: (f'<a:{t}><a:latin typeface="{f}"/><a:ea typeface=""/><a:cs typeface=""/>'
                         f'<a:font script="Jpan" typeface="MS Gothic"/><a:font script="Arab" typeface="Arial"/><a:font script="Hebr" typeface="Arial"/></a:{t}>')
    line = lambda w: (f'<a:ln w="{E(w)}" cap="flat" cmpd="sng" algn="ctr"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill>'
                      f'<a:prstDash val="solid"/><a:miter lim="800000"/></a:ln>')
    ph = lambda a, b: grad([(0, "phClr+" + a), (100000, "phClr+" + b)])
    shadow = ('<a:effectStyle><a:effectLst><a:outerShdw blurRad="50800" dist="25400" dir="5400000" rotWithShape="0">'
              '<a:srgbClr val="000000"><a:alpha val="45000"/></a:srgbClr></a:outerShdw></a:effectLst></a:effectStyle>')
    none = "<a:effectStyle><a:effectLst/></a:effectStyle>"
    part = f"ppt/theme/theme{n}.xml"
    pkg.add(part, HEAD + f'<a:theme xmlns:a="{A}" name="{name}"><a:themeElements><a:clrScheme name="{name}">{cs}</a:clrScheme>'
            f'<a:fontScheme name="{name}">{font("majorFont", major)}{font("minorFont", minor)}</a:fontScheme>'
            f'<a:fmtScheme name="{name}"><a:fillStyleLst>{solid("phClr")}{ph("tint=60000", "tint=85000")}{ph("tint=95000", "shade=75000")}</a:fillStyleLst>'
            f'<a:lnStyleLst>{line(.5)}{line(1)}{line(2)}</a:lnStyleLst><a:effectStyleLst>{none}{none}{shadow}</a:effectStyleLst>'
            f'<a:bgFillStyleLst>{solid("phClr")}{solid("phClr+tint=90000")}{ph("tint=90000", "shade=80000")}</a:bgFillStyleLst></a:fmtScheme>'
            f'</a:themeElements><a:objectDefaults/><a:extraClrSchemeLst><a:extraClrScheme><a:clrScheme name="Spare">'
            + "".join(f'<a:{k}><a:srgbClr val="{v}"/></a:{k}>' for k, v in zip(keys, SPARE.split()))
            + f'</a:clrScheme>{CLRMAP.replace("p:clrMap", "a:clrMap")}</a:extraClrScheme></a:extraClrSchemeLst></a:theme>', CT + "theme+xml")
    return part


ACC = "".join(f' accent{i}="accent{i}"' for i in range(1, 7)) + ' hlink="hlink" folHlink="folHlink"'
CLRMAP = f'<p:clrMap bg1="lt1" tx1="dk1" bg2="lt2" tx2="dk2"{ACC}/>'
CLRMAP_DARK = f'<p:clrMap bg1="dk1" tx1="lt1" bg2="dk2" tx2="lt2"{ACC}/>'
LIGHT = "1C2230 FFFFFF 2B3A55 EDF0F5 2F6DB5 D9722E 4B9B5A B8404F 7A58A8 C9A227 1F5FBF 6B4A94"
DARK = "14202B F6F3EC 24404F D8E4E2 3FA7A0 E8A33D D65F5F 86B049 9C7FC9 5B8DD6 8FD0F0 C9B6E8"
SPARE = "202020 FAFAFA 404040 E6E6E6 305080 805030 508030 803050 503080 808030 204080 602080"

# ---------------------------------------------------------------- masters and layouts
TITLE, NOTE, BODY = (40, 18, 880, 44), (40, 62, 880, 18), (40, 92, 880, 396)


def levels(sizes, bullets, font="+mn-lt", color="tx1"):
    out = ""
    for i in range(9):
        sz, bu = sizes[min(i, len(sizes) - 1)], bullets[i % len(bullets)]
        out += (f'<a:lvl{i + 1}pPr marL="{E(18 * (i + 1))}" indent="{-E(18)}" algn="l" defTabSz="914400" rtl="0" eaLnBrk="1" latinLnBrk="0" hangingPunct="1">'
                f'<a:lnSpc><a:spcPct val="95000"/></a:lnSpc><a:spcBef><a:spcPts val="400"/></a:spcBef><a:buFont typeface="Arial"/><a:buChar char="{bu}"/>'
                f'<a:defRPr sz="{sz * 100}" kern="1200">{solid(color)}<a:latin typeface="{font}"/><a:ea typeface="+mn-ea"/><a:cs typeface="+mn-cs"/></a:defRPr></a:lvl{i + 1}pPr>')
    return out


def other(sz=1800):
    return "<a:defPPr><a:defRPr lang=\"en-GB\"/></a:defPPr>" + "".join(
        f'<a:lvl{i + 1}pPr marL="{457200 * i}" algn="l" defTabSz="914400" rtl="0" eaLnBrk="1" latinLnBrk="0" hangingPunct="1"><a:defRPr sz="{sz}" kern="1200">'
        f'{solid("tx1")}<a:latin typeface="+mn-lt"/><a:ea typeface="+mn-ea"/><a:cs typeface="+mn-cs"/></a:defRPr></a:lvl{i + 1}pPr>' for i in range(9))


def fld(typ, text, n=1, sz=None):
    s = f' sz="{sz * 100}"' if sz else ""
    return f'<a:fld id="{guid(900 + n)}" type="{typ}"><a:rPr lang="en-GB"{s}/><a:t>{escape(text)}</a:t></a:fld>'


FOOTERS = [("dt", "half", 2, (40, 506, 200, 22), "l"), ("ftr", "quarter", 3, (300, 506, 360, 22), "ctr"), ("sldNum", "quarter", 4, (720, 506, 200, 22), "r")]


def footers(t, dt=None, master=False, base=10):
    """Date, footer and slide number placeholders. On slides and layouts the position is inherited."""
    for typ, size, idx, pos, algn in FOOTERS:
        text = {"dt": para(dt or fld("datetime1", "15/01/2024")), "ftr": para(run("Kitchen-sink test")),
                "sldNum": para(fld("slidenum", "‹#›", 2))}[typ]
        if master:
            t.ph(typ, idx, text, pos, attrs=f' sz="{size}"', body='anchor="ctr"',
                 lst=f'<a:lvl1pPr algn="{algn}"><a:defRPr sz="1000">{solid("tx1+tint=65000")}</a:defRPr></a:lvl1pPr>')
        else:
            t.ph(typ, base + idx - 2, text, attrs=f' sz="{size}"')


GREY = ('<a:lvl1pPr marL="0" indent="0"><a:spcBef><a:spcPts val="0"/></a:spcBef><a:buNone/>'
        f'<a:defRPr sz="900">{solid("tx1+tint=65000")}</a:defRPr></a:lvl1pPr>')
FIVE = "".join(para(t, f'lvl="{i}"' if i else "") for i, t in enumerate(
    ["Click to edit text", "Second level", "Third level", "Fourth level", "Fifth level"]))
SMALL = lambda n: "".join(f'<a:lvl{i}pPr><a:defRPr sz="{(n - i) * 100}"/></a:lvl{i}pPr>' for i in range(1, 6))
HIDE_BU = lambda sz, more="": f'<a:lvl1pPr marL="0" indent="0"{more}><a:buNone/><a:defRPr sz="{sz * 100}"/></a:lvl1pPr>'

# name, type, list of (ph type, idx, position, attributes, list style, prompt)
LAYOUTS = {
    "title": ("Title slide", "title", [("ctrTitle", None, (80, 150, 800, 110), "", '<a:lvl1pPr algn="ctr"><a:defRPr sz="4400"/></a:lvl1pPr>', "Title"),
                                      ("subTitle", 1, (140, 275, 680, 90), "", HIDE_BU(20, ' algn="ctr"'), "Subtitle")]),
    "content": ("Title and content", "obj", [("title",), ("", 1, None, "", "", FIVE)]),
    "section": ("Section header", "secHead", [("title", None, (60, 200, 840, 80), "", '<a:lvl1pPr><a:defRPr sz="3600" cap="all"/></a:lvl1pPr>', "Section"),
                                              ("body", 1, (60, 285, 840, 60), "", HIDE_BU(16), "Text")]),
    "two": ("Two content", "twoObj", [("title",), ("", 1, (40, 92, 430, 396), ' sz="half"', SMALL(17), FIVE), ("", 2, (490, 92, 430, 396), ' sz="half"', SMALL(17), FIVE)]),
    "compare": ("Comparison", "twoTxTwoObj", [("title",), ("body", 1, (40, 92, 430, 34), "", HIDE_BU(16), "Heading"), ("", 2, (40, 130, 430, 358), ' sz="half"', SMALL(15), FIVE),
                                              ("body", 3, (490, 92, 430, 34), ' sz="quarter"', HIDE_BU(16), "Heading"), ("", 4, (490, 130, 430, 358), ' sz="quarter"', SMALL(15), FIVE)]),
    "only": ("Title only", "titleOnly", [("title",)]),
    "blank": ("Blank", "blank", []),
    "caption": ("Picture with caption", "picTx", [("title", None, (40, 92, 300, 70), "", '<a:lvl1pPr><a:defRPr sz="2000"/></a:lvl1pPr>', "Title"), ("pic", 1, (370, 92, 550, 390), "", HIDE_BU(16), "Picture"),
                                                  ("body", 2, (40, 170, 300, 300), ' sz="half"', HIDE_BU(12), "Text")]),
    "vertical": ("Vertical title and text", "vertTitleAndTx", [("title", None, (790, 92, 110, 396), ' orient="vert"', "", "Title"), ("body", 1, (40, 92, 730, 396), ' orient="vert"', "", FIVE)]),
    "objects": ("Object placeholders", None, [("title",), ("chart", 14, (40, 92, 280, 190), ' sz="quarter"', HIDE_BU(12), "Chart"), ("tbl", 15, (340, 92, 280, 190), ' sz="quarter"', HIDE_BU(12), "Table"),
                                              ("dgm", 16, (640, 92, 280, 190), ' sz="quarter"', HIDE_BU(12), "Diagram"), ("media", 17, (40, 298, 280, 190), ' sz="quarter"', HIDE_BU(12), "Media"),
                                              ("pic", 18, (340, 298, 280, 190), ' sz="quarter"', HIDE_BU(12), "Picture"), ("clipArt", 19, (640, 298, 280, 190), ' sz="quarter"', HIDE_BU(12), "Clip art")]),
}
NO_NOTE = ("title", "section", "blank")
layout_parts, master_rel, prs_ids = {}, {}, 2147483648


def make_master(n, keys, theme_part, clrmap, bg, deco, font_title, bullets):
    global prs_ids
    part = f"ppt/slideMasters/slideMaster{n}.xml"
    prs_ids += 1
    my_id, lst = prs_ids - 1, ""
    t = Tree(part)
    lay = []
    for k in keys:
        name, typ, phs = LAYOUTS[k]
        lp = f"ppt/slideLayouts/slideLayout{len(layout_parts) + 1}.xml"
        layout_parts[(n, k)] = lp
        lay.append((k, name, typ, phs, lp))
        lst += f'<p:sldLayoutId id="{prs_ids}" r:id="{t.rel("slideLayout", lp)}"/>'
        prs_ids += 1
    th = t.rel("theme", theme_part)
    deco(t)
    t.ph("title", None, "Click to edit the title", TITLE, body='lIns="0" tIns="0" rIns="0" bIns="0" anchor="b"', bodyin="<a:normAutofit/>")
    t.ph("body", 1, FIVE, BODY, body='lIns="0" tIns="0" rIns="0" bIns="0"', bodyin="<a:normAutofit/>")
    footers(t, master=True)
    guides = (f'<p:extLst><p:ext uri="{{27BBF7A9-308A-43DC-89C8-2F10F3537804}}"><p15:sldGuideLst xmlns:p15="{P15}">'
              f'<p15:guide id="1" orient="horz" pos="{92 * 8}"><p15:clr><a:srgbClr val="F26B43"/></p15:clr></p15:guide>'
              f'<p15:guide id="2" pos="{40 * 8}"><p15:clr><a:srgbClr val="F26B43"/></p15:clr></p15:guide></p15:sldGuideLst></p:ext></p:extLst>')
    pkg.add(part, HEAD + f'<p:sldMaster {NS}>{t.csld(bg)}{clrmap}<p:sldLayoutIdLst>{lst}</p:sldLayoutIdLst><p:hf hdr="0"/>'
            f'<p:txStyles><p:titleStyle><a:lvl1pPr algn="l" defTabSz="914400" rtl="0" eaLnBrk="1" latinLnBrk="0" hangingPunct="1"><a:lnSpc><a:spcPct val="90000"/></a:lnSpc>'
            f'<a:spcBef><a:spcPct val="0"/></a:spcBef><a:buNone/><a:defRPr sz="2600" b="1" kern="1200">{solid("tx2")}<a:latin typeface="{font_title}"/><a:ea typeface="+mj-ea"/><a:cs typeface="+mj-cs"/></a:defRPr></a:lvl1pPr></p:titleStyle>'
            f'<p:bodyStyle>{levels([20, 18, 16, 14, 13], bullets)}</p:bodyStyle><p:otherStyle>{other()}</p:otherStyle></p:txStyles>{guides if n == 1 else ""}</p:sldMaster>', PM + "slideMaster+xml")
    for k, name, typ, phs, lp in lay:
        t = Tree(lp)
        t.rel("slideMaster", part)
        for ph in phs:
            ptyp, idx, pos, attrs, lstyle, prompt = ph if len(ph) > 1 else (ph[0], None, None, "", "", "Click to edit the title")
            t.ph(ptyp, idx, prompt, pos, attrs=attrs, lst=lstyle, body='vert="eaVert"' if "vert" in attrs else "",
                 bodyin="<a:normAutofit/>" if ptyp in ("", "body") else "")
        if k not in NO_NOTE:
            t.ph("body", 20, "Features on this slide", NOTE, name="Feature line", attrs=' sz="quarter"', lst=GREY, body='lIns="0" tIns="0" rIns="0" bIns="0"', bodyin="<a:noAutofit/>")
        if k != "blank":
            footers(t)
        else:
            t.sp(0, 0, 12, 540, fill=solid("accent2"), line=ln(None), name="Layout-only bar")
        a = f' type="{typ}"' if typ else ' userDrawn="1"'
        lbg = f'<p:bgPr>{solid("bg2")}<a:effectLst/></p:bgPr>' if k == "section" else ""
        a += ' showMasterSp="0"' if k in ("section", "blank") else ""
        pkg.add(lp, HEAD + f'<p:sldLayout {NS}{a} preserve="1">{t.csld(lbg, name)}<p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr></p:sldLayout>', PM + "slideLayout+xml")
    return part, my_id


def deco1(t):
    t.sp(0, 0, 960, 8, fill=grad([(0, "accent1"), (60000, "accent1"), (100000, "accent2")], '<a:lin ang="0" scaled="0"/>'), line=ln(None), name="Top bar")


def deco2(t):
    t.sp(0, 0, 18, 540, fill=solid("accent1"), line=ln(None), name="Side bar")
    t.sp(880, 440, 160, 160, g="ellipse", fill=solid("accent2+alpha=25000"), line=ln(None), name="Corner disc")


th1 = theme(1, "Kitchen light", LIGHT, "Arial", "Arial")
th2 = theme(2, "Kitchen dark", DARK, "Cambria", "Calibri")
bgref = lambda i, c: f'<p:bgRef idx="{i}">{clr(c)}</p:bgRef>'
m1 = make_master(1, list(LAYOUTS), th1, CLRMAP, bgref(1001, "bg1"), deco1, "+mj-lt", "•–▪›»")
m2 = make_master(2, ["title", "content", "only"], th2, CLRMAP_DARK, bgref(1003, "bg1"), deco2, "+mj-lt", "■○◆")

# ---------------------------------------------------------------- transitions, one kind per slide
CLASSIC = [("blinds", 'dir="vert"'), ("checker", 'dir="horz"'), ("circle", ""), ("dissolve", ""), ("comb", 'dir="vert"'), ("cover", 'dir="rd"'),
           ("cut", 'thruBlk="1"'), ("diamond", ""), ("fade", 'thruBlk="1"'), ("newsflash", ""), ("plus", ""), ("pull", 'dir="lu"'), ("push", 'dir="u"'),
           ("random", ""), ("randomBar", 'dir="vert"'), ("split", 'orient="vert" dir="in"'), ("strips", 'dir="ld"'), ("wedge", ""), ("wheel", 'spokes="3"'),
           ("wipe", 'dir="r"'), ("zoom", 'dir="in"')]
NEW14 = [("vortex", 'dir="r"'), ("switch", 'dir="r"'), ("flip", 'dir="r"'), ("ripple", ""), ("honeycomb", ""), ("prism", ""), ("doors", 'dir="vert"'),
         ("window", 'dir="vert"'), ("ferris", 'dir="l"'), ("gallery", 'dir="l"'), ("conveyor", 'dir="l"'), ("pan", 'dir="u"'), ("glitter", 'pattern="hexagon"'),
         ("warp", 'dir="in"'), ("flythrough", ""), ("flash", ""), ("shred", ""), ("reveal", ""), ("wheelReverse", 'spokes="1"')]
NEW15 = ["curtains", "fallOver", "drape", "wind", "prestige", "fracture", "crush", "peelOff", "pageCurlDouble", "airplane", "origami"]


def transitions():
    for i, (n, a) in enumerate(CLASSIC):
        yield n, f'<p:transition spd="{["slow", "med", "fast"][i % 3]}"{" advTm=" + chr(34) + "15000" + chr(34) if n == "circle" else ""}><p:{n}{" " + a if a else ""}/></p:transition>'
    fb = '<p:transition spd="slow"><p:fade/></p:transition>'
    for n, a in NEW14:
        yield "p14 " + n, alt(f'<p:transition spd="slow" p14:dur="1600"><p14:{n}{" " + a if a else ""}/></p:transition>', fb, "p14", {"p14": P14})
    yield "p159 morph", alt('<p:transition spd="slow"><p159:morph option="byObject"/></p:transition>', fb, "p159", {"p159": P159})
    for n in NEW15:
        yield "p15 " + n, alt(f'<p:transition spd="slow"><p15:prstTrans prst="{n}"/></p:transition>', fb, "p15", {"p15": P15})


TRANS = transitions()
slides, sections = [], []


class Slide(Tree):
    def __init__(self, title, note, lay="only", master=1, bg="", ovr="", hidden=False, title_ph="title", foot=True, dt=None):
        super().__init__(f"ppt/slides/slide{len(slides) + 1}.xml")
        self.bg, self.ovr, self.hidden, self.timing, self.title = bg, ovr, hidden, "", title
        self.notes = self.comments = None
        self.rel("slideLayout", layout_parts[(master, lay)])
        self.tname, self.trans = next(TRANS, ("", ""))
        if title_ph:
            self.ph(title_ph, None, title, name="Title")
        note += f" | transition: {self.tname}" if self.tname else ""
        if lay not in NO_NOTE:
            self.ph("body", 20, note, name="Feature line", attrs=' sz="quarter"')
        else:
            self.tb(40, 480, 880, 18, para(run(note, 9, solid("808080"))), name="Feature line")
        if foot and lay != "blank":
            footers(self, dt)
        slides.append(self)

    def write(self):
        pkg.add(self.part, HEAD + f'<p:sld {NS}{" show=" + chr(34) + "0" + chr(34) if self.hidden else ""}>{self.csld(self.bg)}'
                f'<p:clrMapOvr>{self.ovr or "<a:masterClrMapping/>"}</p:clrMapOvr>{self.trans}{self.timing}</p:sld>', PM + "slide+xml")


def section(name):
    sections.append((name, len(slides)))


# ---------------------------------------------------------------- animation timing
def tgt(spid, sub=""):
    return f'<p:tgtEl><p:spTgt spid="{spid}">{sub}</p:spTgt></p:tgtEl>' if sub else f'<p:tgtEl><p:spTgt spid="{spid}"/></p:tgtEl>'


def bhv(tg, dur, attrs=(), cat="", delay=0, extra=""):
    an = "<p:attrNameLst>" + "".join(f"<p:attrName>{a}</p:attrName>" for a in attrs) + "</p:attrNameLst>" if attrs else ""
    st = f"<p:stCondLst><p:cond delay=\"{delay}\"/></p:stCondLst>" if delay is not None else ""
    return f'<p:cBhvr{cat}><p:cTn id="@" dur="{dur}"{extra or " fill=" + chr(34) + "hold" + chr(34)}>{st}</p:cTn>{tg}{an}</p:cBhvr>'


def setv(tg, attr, val, delay=0):
    return f'<p:set>{bhv(tg, 1, [attr], delay=delay)}<p:to><p:strVal val="{val}"/></p:to></p:set>'


def anim(tg, attr, a, b, dur=500):
    return (f'<p:anim calcmode="lin" valueType="num">{bhv(tg, dur, [attr], " additive=" + chr(34) + "base" + chr(34), None)}<p:tavLst>'
            f'<p:tav tm="0"><p:val><p:strVal val="{a}"/></p:val></p:tav><p:tav tm="100000"><p:val><p:strVal val="{b}"/></p:val></p:tav></p:tavLst></p:anim>')


def filt(tg, f, way="in", dur=500):
    return f'<p:animEffect transition="{way}" filter="{f}">{bhv(tg, dur, delay=None, extra=" ")}</p:animEffect>'.replace('"  ', '" ').replace('" >', '">')


VIS = "style.visibility"
FX = {  # name: (presetID, class, subtype, behaviours for a target)
    "appear": (1, "entr", 0, lambda t: setv(t, VIS, "visible")),
    "fly in": (2, "entr", 4, lambda t: setv(t, VIS, "visible") + anim(t, "ppt_x", "#ppt_x", "#ppt_x") + anim(t, "ppt_y", "1+#ppt_h/2", "#ppt_y")),
    "fade": (10, "entr", 0, lambda t: setv(t, VIS, "visible") + filt(t, "fade")),
    "wipe": (22, "entr", 8, lambda t: setv(t, VIS, "visible") + filt(t, "wipe(left)")),
    "wheel": (21, "entr", 1, lambda t: setv(t, VIS, "visible") + filt(t, "wheel(1)", dur=2000)),
    "zoom": (23, "entr", 16, lambda t: setv(t, VIS, "visible") + anim(t, "ppt_w", "0", "#ppt_w") + anim(t, "ppt_h", "0", "#ppt_h")),
    "spin": (8, "emph", 0, lambda t: f'<p:animRot by="21600000">{bhv(t, 2000, ["r"], delay=None)}</p:animRot>'),
    "grow": (6, "emph", 0, lambda t: f'<p:animScale>{bhv(t, 2000, delay=None)}<p:by x="150000" y="150000"/></p:animScale>'),
    "fill colour": (1, "emph", 2, lambda t: f'<p:animClr clrSpc="rgb" dir="cw">{bhv(t, 2000, ["fillcolor"], delay=None)}<p:to>{clr("accent2")}</p:to></p:animClr>'
                    + setv(t, "fill.type", "solid") + setv(t, "fill.on", "true")),
    "fade out": (10, "exit", 0, lambda t: filt(t, "fade", "out") + setv(t, VIS, "hidden", 499)),
    "fly out": (2, "exit", 4, lambda t: anim(t, "ppt_x", "ppt_x", "ppt_x") + anim(t, "ppt_y", "ppt_y", "1+ppt_h/2") + setv(t, VIS, "hidden", 499)),
    "motion path": (0, "path", 0, lambda t: f'<p:animMotion origin="layout" path="M 0 0 C 0.1 -0.2 0.2 0.2 0.3 0 L 0.4 0 E" pathEditMode="relative" rAng="0" ptsTypes="">{bhv(t, 2000, ["ppt_x", "ppt_y"], delay=None)}</p:animMotion>'),
    "play": (2, "mediacall", 0, lambda t: f'<p:cmd type="call" cmd="togglePause">{bhv(t, 1, delay=None)}</p:cmd>'),
}


class Timing:
    """clicks: list of click steps, a step is a list of (fx, spid, node type, sub target, options)."""
    def __init__(self):
        self.main, self.inter, self.bld, self.grp, self.media = [], [], [], {}, ""

    def effect(self, fx, spid, node, sub="", rep="", iterate="", build='animBg="1"', delay=0):
        pid, cls, st, f = FX[fx]
        g = ""
        if build:
            key = self.grp.setdefault((spid, sub and "sub"), {})
            n = key.setdefault(fx, len(key))
            g = f' grpId="{n}"'
            b = build if build.startswith("<") else f'<p:bldP spid="{spid}" grpId="{n}" {build}/>'
            if b not in self.bld:
                self.bld.append(b)
        it = f"<p:iterate type=\"{iterate}\"><p:tmPct val=\"10000\"/></p:iterate>" if iterate else ""
        return (f'<p:par><p:cTn id="@" presetID="{pid}" presetClass="{cls}" presetSubtype="{st}"{rep} fill="hold"{g} nodeType="{node}">'
                f'<p:stCondLst><p:cond delay="{delay}"/></p:stCondLst>{it}<p:childTnLst>{f(tgt(spid, sub))}</p:childTnLst></p:cTn></p:par>')

    @staticmethod
    def step(groups, delay="indefinite"):
        """One click: groups of (offset in ms, effects)."""
        inner = "".join(f'<p:par><p:cTn id="@" fill="hold"><p:stCondLst><p:cond delay="{d}"/></p:stCondLst><p:childTnLst>{e}</p:childTnLst></p:cTn></p:par>' for d, e in groups)
        return f'<p:par><p:cTn id="@" fill="hold"><p:stCondLst><p:cond delay="{delay}"/></p:stCondLst><p:childTnLst>{inner}</p:childTnLst></p:cTn></p:par>'

    def click(self, *a, **k):
        self.main.append(self.step([(0, self.effect(*a, **k))]))

    def on(self, trigger, body):
        c = f'<p:cond evt="onClick" delay="0">{tgt(trigger)}</p:cond>'
        self.inter.append(f'<p:seq concurrent="1" nextAc="seek"><p:cTn id="@" restart="whenNotActive" fill="hold" evtFilter="cancelBubble" nodeType="interactiveSeq">'
                          f'<p:stCondLst>{c}</p:stCondLst><p:endSync evt="end" delay="0"><p:rtn val="all"/></p:endSync><p:childTnLst>{self.step([(0, body)], "0")}</p:childTnLst></p:cTn>'
                          f'<p:nextCondLst>{c}</p:nextCondLst></p:seq>')

    def xml(self):
        nav = lambda t, e: f'<p:{t}><p:cond evt="{e}" delay="0"><p:tgtEl><p:sldTgt/></p:tgtEl></p:cond></p:{t}>'
        main = (f'<p:seq concurrent="1" nextAc="seek"><p:cTn id="@" dur="indefinite" nodeType="mainSeq"><p:childTnLst>{"".join(self.main)}</p:childTnLst></p:cTn>'
                f'{nav("prevCondLst", "onPrev")}{nav("nextCondLst", "onNext")}</p:seq>') if self.main else ""
        x = (f'<p:timing><p:tnLst><p:par><p:cTn id="@" dur="indefinite" restart="never" nodeType="tmRoot"><p:childTnLst>{main}{"".join(self.inter)}{self.media}'
             f'</p:childTnLst></p:cTn></p:par></p:tnLst>{"<p:bldLst>" + "".join(self.bld) + "</p:bldLst>" if self.bld else ""}</p:timing>')
        head, *rest = x.split('id="@"')
        return head + "".join(f'id="{i + 1}"{s}' for i, s in enumerate(rest))


# ---------------------------------------------------------------- charts
charts = 0


def workbook(rows):
    """A small xlsx for the chart data and the embedded object."""
    S = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
    cell = lambda r, c, v: "" if v is None else (f'<c r="{chr(65 + c)}{r + 1}" t="inlineStr"><is><t>{escape(v)}</t></is></c>'
                                                if isinstance(v, str) else f'<c r="{chr(65 + c)}{r + 1}"><v>{v}</v></c>')
    data = "".join(f'<row r="{r + 1}">{"".join(cell(r, c, v) for c, v in enumerate(row))}</row>' for r, row in enumerate(rows))
    rels = lambda t: HEAD + f'<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">{t}</Relationships>'
    return zip_bytes([
        ("[Content_Types].xml", HEAD + '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
         f'<Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="{CT}spreadsheetml.sheet.main+xml"/>'
         f'<Override PartName="/xl/worksheets/sheet1.xml" ContentType="{CT}spreadsheetml.worksheet+xml"/><Override PartName="/xl/styles.xml" ContentType="{CT}spreadsheetml.styles+xml"/></Types>'),
        ("_rels/.rels", rels(f'<Relationship Id="rId1" Type="{RT}officeDocument" Target="xl/workbook.xml"/>')),
        ("xl/_rels/workbook.xml.rels", rels(f'<Relationship Id="rId1" Type="{RT}worksheet" Target="worksheets/sheet1.xml"/><Relationship Id="rId2" Type="{RT}styles" Target="styles.xml"/>')),
        ("xl/styles.xml", HEAD + f'<styleSheet xmlns="{S}"><fonts count="1"><font><sz val="11"/><name val="Calibri"/></font></fonts><fills count="2"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill></fills>'
         '<borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders><cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>'
         '<cellXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/></cellXfs><cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles></styleSheet>'),
        ("xl/workbook.xml", HEAD + f'<workbook xmlns="{S}" xmlns:r="{R}"><sheets><sheet name="Sheet1" sheetId="1" r:id="rId1"/></sheets></workbook>'),
        ("xl/worksheets/sheet1.xml", HEAD + f'<worksheet xmlns="{S}"><sheetData>{data}</sheetData></worksheet>')])


CATS = ["Spring", "Summer", "Autumn", "Winter"]


def cspr(fill="", line=""):
    return f"<c:spPr>{fill}{line}</c:spPr>" if fill or line else ""


def ctx(sz=1000, rot="", c="tx1"):
    return f'<c:txPr><a:bodyPr{rot}/><a:lstStyle/><a:p><a:pPr><a:defRPr sz="{sz}">{solid(c)}</a:defRPr></a:pPr><a:endParaRPr lang="en-GB"/></a:p></c:txPr>'


def dl(show="val", pos="", extra="", fmt=""):
    on = show.split()
    f = "".join(f'<c:{t} val="{int(k in on)}"/>' for t, k in (("showLegendKey", "key"), ("showVal", "val"), ("showCatName", "cat"), ("showSerName", "ser"), ("showPercent", "pct"), ("showBubbleSize", "bub")))
    nf = f'<c:numFmt formatCode="{fmt}" sourceLinked="0"/>' if fmt else ""
    return f'<c:dLbls>{extra}{nf}{ctx(900)}{f"<c:dLblPos val={chr(34)}{pos}{chr(34)}/>" if pos else ""}{f}{"<c:separator>; </c:separator>" if len(on) > 1 else ""}</c:dLbls>'


class Data:
    """Chart data in columns of Sheet1: column A categories or x values, then one column per series."""
    def __init__(self, cats, **ser):
        self.cats, self.ser = cats, ser
        self.rows = [[""] + [k.replace("_", " ") for k in ser]] + [[c] + [v[i] for v in ser.values()] for i, c in enumerate(cats)]
        self.rows[0][0] = "Category"

    def num(self, tag, col, vals, fmt="General"):
        r = f"Sheet1!${chr(65 + col)}$2:${chr(65 + col)}${len(vals) + 1}"
        pts = "".join(f'<c:pt idx="{i}"><c:v>{v}</c:v></c:pt>' for i, v in enumerate(vals) if v is not None)
        return f'<c:{tag}><c:numRef><c:f>{r}</c:f><c:numCache><c:formatCode>{fmt}</c:formatCode><c:ptCount val="{len(vals)}"/>{pts}</c:numCache></c:numRef></c:{tag}>'

    def cat(self, fmt="yyyy-mm-dd"):
        if not isinstance(self.cats[0], str):
            return self.num("cat", 0, self.cats, fmt)
        pts = "".join(f'<c:pt idx="{i}"><c:v>{escape(v)}</c:v></c:pt>' for i, v in enumerate(self.cats))
        return f'<c:cat><c:strRef><c:f>Sheet1!$A$2:$A${len(self.cats) + 1}</c:f><c:strCache><c:ptCount val="{len(self.cats)}"/>{pts}</c:strCache></c:strRef></c:cat>'

    def one(self, i, mid="", tail="", xy=False, vals=True):
        """Series i; mid goes between the name and the data, tail after the data."""
        k = list(self.ser)[i]
        col = chr(66 + i)
        name = f'<c:tx><c:strRef><c:f>Sheet1!${col}$1</c:f><c:strCache><c:ptCount val="1"/><c:pt idx="0"><c:v>{k.replace("_", " ")}</c:v></c:pt></c:strCache></c:strRef></c:tx>'
        d = (self.num("xVal", 0, self.cats) + self.num("yVal", i + 1, self.ser[k])) if xy else self.cat() + self.num("val", i + 1, self.ser[k])
        return f'<c:ser><c:idx val="{i}"/><c:order val="{i}"/>{name}{mid}{d}{tail}</c:ser>'


def axis(kind, i, cross, pos, title="", extra="", grid=False, delete=0, scale="", fmt="General", crosses="autoZero", head="", tick="nextTo"):
    t = ctitle(title, 1000) if title else ""
    g = f'<c:majorGridlines>{cspr(line=ln("tx1+lumMod=25000+lumOff=75000", .5))}</c:majorGridlines>' if grid else ""
    return (f'<c:{kind}><c:axId val="{i}"/><c:scaling>{scale or "<c:orientation val=" + chr(34) + "minMax" + chr(34) + "/>"}</c:scaling><c:delete val="{delete}"/><c:axPos val="{pos}"/>{g}{t}'
            f'<c:numFmt formatCode="{fmt}" sourceLinked="0"/><c:majorTickMark val="out"/><c:minorTickMark val="none"/><c:tickLblPos val="{tick}"/>{cspr(line=ln("tx1+lumMod=50000+lumOff=50000", .75))}{ctx(900)}'
            f'<c:crossAx val="{cross}"/><c:crosses val="{crosses}"/>{extra}</c:{kind}>')


def ctitle(t, sz=1200):
    return (f'<c:title><c:tx><c:rich><a:bodyPr/><a:lstStyle/><a:p><a:pPr><a:defRPr sz="{sz}" b="1"/></a:pPr><a:r><a:rPr lang="en-GB" sz="{sz}" b="1"/><a:t>{escape(t)}</a:t></a:r></a:p></c:rich></c:tx>'
            f'<c:overlay val="0"/></c:title>')


CATVAL = axis("catAx", 1, 2, "b", extra='<c:auto val="1"/><c:lblAlgn val="ctr"/><c:lblOffset val="100"/><c:noMultiLvlLbl val="0"/>') + axis("valAx", 2, 1, "l", grid=True, extra='<c:crossBetween val="between"/>')
IDS = '<c:axId val="1"/><c:axId val="2"/>'


def chart(s, x, y, w, h, title, data, plot, legend="b", v3d="", after="", blanks="gap", user=False, ph=""):
    global charts
    charts += 1
    part = f"ppt/charts/chart{charts}.xml"
    book = f"ppt/embeddings/Microsoft_Excel_Sheet{charts}.xlsx"
    pkg.add(book, workbook(data.rows))
    ext = pkg.rel(part, "package", book)
    us = ""
    if user:
        up = f"ppt/drawings/drawing{charts}.xml"
        CDR = "http://schemas.openxmlformats.org/drawingml/2006/chartDrawing"
        pkg.add(up, HEAD + f'<c:userShapes xmlns:c="{C}" xmlns:a="{A}"><cdr:relSizeAnchor xmlns:cdr="{CDR}"><cdr:from><cdr:x>0.68</cdr:x><cdr:y>0.14</cdr:y></cdr:from><cdr:to><cdr:x>0.96</cdr:x><cdr:y>0.24</cdr:y></cdr:to>'
                f'<cdr:sp macro="" textlink=""><cdr:nvSpPr><cdr:cNvPr id="2" name="Note in chart"/><cdr:cNvSpPr txBox="1"/></cdr:nvSpPr><cdr:spPr>{xfrm(0, 0, 100, 20)}{geom("rect")}{solid("accent6+lumMod=40000+lumOff=60000")}</cdr:spPr>'
                f'<cdr:txBody><a:bodyPr anchor="ctr"/><a:lstStyle/>{para(run("Shape in the chart", 9))}</cdr:txBody></cdr:sp></cdr:relSizeAnchor></c:userShapes>', CT + "drawingml.chartshapes+xml")
        us = f'<c:userShapes r:id="{pkg.rel(part, "chartUserShapes", up)}"/>'
    lg = f'<c:legend><c:legendPos val="{legend}"/><c:overlay val="0"/>{ctx(900)}</c:legend>' if legend else ""
    pkg.add(part, HEAD + f'<c:chartSpace xmlns:c="{C}" xmlns:a="{A}" xmlns:r="{R}"><c:date1904 val="0"/><c:roundedCorners val="{int(user)}"/><c:chart>{ctitle(title)}<c:autoTitleDeleted val="0"/>{v3d}'
            f'<c:plotArea><c:layout/>{plot}{after}</c:plotArea>{lg}<c:plotVisOnly val="1"/><c:dispBlanksAs val="{blanks}"/></c:chart>{cspr(solid("bg1"), ln("bg2+lumMod=75000", .75))}'
            f'<c:txPr><a:bodyPr/><a:lstStyle/><a:p><a:pPr><a:defRPr sz="1000"/></a:pPr><a:endParaRPr lang="en-GB"/></a:p></c:txPr>'
            f'<c:externalData r:id="{ext}"><c:autoUpdate val="0"/></c:externalData>{us}</c:chartSpace>', CT + "drawingml.chart+xml")
    return s.frame(x, y, w, h, C, f'<c:chart xmlns:c="{C}" r:id="{s.rel("chart", part)}"/>', f"Chart {title}", f"Chart: {title}", ph)


def grouping(g, vary=0):
    return f'<c:grouping val="{g}"/><c:varyColors val="{vary}"/>'


# ================================================================ slides
LAB = dict(body='wrap="square" lIns="0" tIns="0" rIns="0" bIns="0"')


def label(s, x, y, w, text, sz=8, algn="ctr"):
    s.sp(x, y, w, sz + 4, para(run(text, sz, solid("tx1+lumMod=65000+lumOff=35000")), f'algn="{algn}"'), tb=True, fill=NOFILL, **LAB)


def grid(items, cols, x0, y0, cw, ch):
    for i, it in enumerate(items):
        yield x0 + i % cols * cw, y0 + i // cols * ch, it


# 0
section("Start")
s = Slide("Presentation kitchen sink", "Title layout, centred title, subtitle, sections", "title", title_ph="ctrTitle", foot=False)
s.ph("subTitle", 1, "OOXML features of PresentationML and DrawingML\nGenerated test file, all content is made up")
S_START = s
s = Slide("Chapters", "Text in two columns, a link to the first slide of each chapter")
S_TOC = s

# 1
section("1 Masters and backgrounds")
s = Slide("1 Master pages: background by style reference", "bgRef index 1003 with accent colour, first master, first theme", bg=bgref(1003, "accent1+tint=40000"))
S_BG = s
s.tb(40, 100, 700, 60, "The background is the third background fill of the theme, tinted from accent 1.\nThe bar at the top comes from the slide master.", 16)
s = Slide("1 Solid background, colour map override", "bgPr solidFill, overrideClrMapping swaps text and background colours", bg=f'<p:bgPr>{solid("bg1")}<a:effectLst/></p:bgPr>',
          ovr=f'<a:overrideClrMapping bg1="dk1" tx1="lt1" bg2="dk2" tx2="lt2"{ACC}/>')
s.tb(40, 100, 700, 60, "This slide uses the light theme with a swapped colour map: light text on a dark background.", 16)
s = Slide("1 Gradient background", "bgPr gradFill with three stops, path rect with fillToRect",
          bg="<p:bgPr>" + grad([(0, "FFFFFF"), (55000, "accent6+lumMod=40000+lumOff=60000"), (100000, "accent2+lumMod=60000+lumOff=40000")],
                               '<a:path path="rect"><a:fillToRect l="50000" t="50000" r="50000" b="50000"/></a:path>') + "<a:effectLst/></p:bgPr>")
s = Slide("1 Picture background", "bgPr blipFill stretched, semi-transparent text panel")
s.bg = f'<p:bgPr><a:blipFill dpi="0" rotWithShape="1"><a:blip r:embed="{s.img("scene.png")}"><a:lum/></a:blip><a:srcRect/><a:stretch><a:fillRect/></a:stretch></a:blipFill><a:effectLst/></p:bgPr>'
s.tb(40, 100, 500, 50, "The picture is generated by the script.", 16, fill=solid("bg1+alpha=70000"))
s = Slide("1 Pattern background", "bgPr pattFill", bg=f'<p:bgPr>{patt("ltUpDiag", "accent3+lumMod=40000+lumOff=60000")}<a:effectLst/></p:bgPr>')
s = Slide("1 Second slide master", "second master and theme, dark colour map (bg1 = dk1), other fonts, gradient background from the theme", "content", 2)
S_M2 = s
s.ph("", 1, "".join(para(t, f'lvl="{i}"' if i else "") for i, t in enumerate(["Title font Cambria, body font Calibri", "Bullets of the second master", "Third level", "Fourth level"])))

# 2
section("2 Layouts and placeholders")
s = Slide("2 Inherited placeholders", "two content layout: position, size and text styles from layout and master, five levels", "two")
s.ph("", 1, FIVE.replace("Click to edit text", "Everything here is inherited"), attrs=' sz="half"')
s.ph("", 2, para("Placeholder on the right") + para("Second level, bold override", 'lvl="1"').replace('lang="en-GB"', 'lang="en-GB" b="1"'), attrs=' sz="half"')
s = Slide("2 Overrides in placeholders", "comparison layout: own position, fill, outline, list style, insets and bullets on the slide, normAutofit scale", "compare")
s.ph("body", 1, "Heading with own fill", extra=solid("accent6+lumMod=40000+lumOff=60000"))
s.ph("", 2, "Own position and size\nOwn outline\nOwn list style with another bullet", (60, 150, 390, 150), attrs=' sz="half"', extra=ln("accent2", 2),
     lst=f'<a:lvl1pPr><a:buClr>{clr("accent2")}</a:buClr><a:buFont typeface="Arial"/><a:buChar char="+"/><a:defRPr sz="1800" i="1"/></a:lvl1pPr>', body='lIns="180000" anchor="ctr"')
s.ph("body", 3, "Heading, inherited", attrs=' sz="quarter"')
s.ph("", 4, "\n".join(f"Line {i} of a text that is scaled down to fit" for i in range(1, 19)), attrs=' sz="quarter"', bodyin='<a:normAutofit fontScale="70000" lnSpcReduction="20000"/>')
s = Slide("2 Empty placeholders", "empty chart, table, diagram, media and clip art placeholders (prompts show in the editor only), filled picture placeholder", "objects")
for t, i in (("chart", 14), ("tbl", 15), ("dgm", 16), ("media", 17), ("pic", 18), ("clipArt", 19)):
    if t == "pic":
        s.pic(340, 298, 280, 190, ph='<p:ph type="pic" sz="quarter" idx="18"/>', src='<a:srcRect l="6000" r="6000"/>', descr="Generated landscape in a picture placeholder")
    else:
        s.ph(t, i, "", attrs=' sz="quarter"')
s = Slide("2 Picture with caption", "picTx layout, picture placeholder that inherits its position", "caption")
i, c = s.cnv("Picture placeholder", "Generated landscape")
s.add(f'<p:pic><p:nvPicPr>{c}<p:cNvPicPr><a:picLocks noGrp="1" noChangeAspect="1"/></p:cNvPicPr><p:nvPr><p:ph type="pic" idx="1"/></p:nvPr></p:nvPicPr>'
      f'<p:blipFill><a:blip r:embed="{s.img("scene.png")}"/><a:srcRect l="7700" r="7700"/><a:stretch><a:fillRect/></a:stretch></p:blipFill><p:spPr/></p:pic>')
s.ph("body", 2, "The picture has no position of its own.\nThe crop fills the placeholder.", attrs=' sz="half"')
s = Slide("2 Vertical title and text", "vertTitleAndTx layout, orient vert placeholders with eaVert text", "vertical")
s.x[0] = s.x[0].replace('type="title"', 'type="title" orient="vert"')
s.ph("body", 1, "縦書きのテキスト\n二番目の段落\nLatin text in a vertical placeholder", attrs=' orient="vert"')
s = Slide("2 Section header", "secHead layout: own background, master shapes hidden", "section")
s.ph("body", 1, "The layout hides the bar of the master and sets its own background")
s = Slide("", "blank layout without any placeholder, bar from the layout, no title on this slide", "blank", title_ph=None)
s.tb(60, 60, 600, 40, "2 Blank layout", 24)

# 3
section("3 Characters")
s = Slide("3 Character formatting", "bold, italic, 17 underline types, strike, caps, baseline, spacing, kerning, highlight, language, line break, tab, end paragraph size")
UND = "words sng dbl heavy dotted dottedHeavy dash dashHeavy dashLong dashLongHeavy dotDash dotDashHeavy dotDotDash dotDotDashHeavy wavy wavyHeavy wavyDbl".split()
q = lambda t, **k: run(t + "  ", 13, **k)
s.tb(40, 90, 430, 400, para(q("Bold", b=1) + q("Italic", i=1) + q("Bold italic", b=1, i=1)) + para(q("Single strike", strike="sngStrike") + q("Double strike", strike="dblStrike")) +
     para(q("Small caps", cap="small") + q("All caps", cap="all")) + para(q("Normal") + run("superscript", 13, baseline=30000) + q("") + run("subscript", 13, baseline=-25000)) +
     para(q("Spacing wide", spc=300) + q("Spacing tight", spc=-100)) + para(q("Kerning from 12 pt AVAWA", kern=1200) + q("No kerning AVAWA", kern=0)) +
     para(run("Highlighted", 13, f'<a:highlight>{clr("FFF176")}</a:highlight>') + q("") + run("Coloured", 13, solid("accent2"))) +
     para("".join(run(f"{z} pt ", z) for z in (6, 8, 10.5, 14, 20, 28))) + para(q("English") + run("Deutsch ", 13, lang="de-DE") + run("français ", 13, lang="fr-FR") + run("no proofing", 13, noProof=1)) +
     para(run("Before the break", 13) + '<a:br><a:rPr lang="en-GB" sz="1300"/></a:br>' + run("after the break\tand a tab", 13)) + '<a:p><a:endParaRPr lang="en-GB" sz="2800"/></a:p>' + para("After an empty 28 pt paragraph", sz=13))
s.tb(490, 90, 430, 400, "".join(para(run(f"Underline {u}", 12, u=u)) for u in UND) +
     para(run("Underline with own line and colour", 12, f'<a:uLn w="19050">{solid("accent4")}</a:uLn>', u="sng")) + para(run("Underline fill", 12, f'<a:uFill>{solid("accent3")}</a:uFill>', u="heavy")))
s = Slide("3 Fonts and text fills", "latin, east asian, complex and symbol fonts, theme fonts, gradient, pattern and picture text fill, outline, no fill, shadow, glow, reflection on text")
s.tb(40, 90, 430, 200, "".join(para(run(f"{f}: The quick brown fox", 15, f'<a:latin typeface="{f}"/>')) for f in ("Arial", "Times New Roman", "Calibri", "Cambria", "Courier New")) +
     para(run("Theme heading font", 15, '<a:latin typeface="+mj-lt"/>') + run(" and theme body font", 15, '<a:latin typeface="+mn-lt"/>')) +
     para(run("Latin ABC 漢字 かな عربي", 15, '<a:latin typeface="Times New Roman"/><a:ea typeface="MS Gothic"/><a:cs typeface="Arial"/>')) +
     para(run("Symbol font: ", 15) + run("\uf0e0\uf0fc", 15, '<a:latin typeface="Wingdings"/><a:sym typeface="Wingdings"/>')))
big = lambda t, inner: para(run(t, 32, inner, b=1))
s.tb(490, 90, 430, 400, big("Gradient text", grad([(0, "accent1"), (100000, "accent2")], '<a:lin ang="0" scaled="1"/>')) + big("Pattern text", patt("dkHorz", "accent4", "bg1")) +
     big("Picture text", f'<a:blipFill><a:blip r:embed="{s.img("tile.png")}"/><a:tile tx="0" ty="0" sx="100000" sy="100000" flip="none" algn="tl"/></a:blipFill>') +
     big("Outline only", ln("accent1", 1.25) + NOFILL) + big("Fill and outline", ln("accent2", 1, '<a:prstDash val="solid"/>') + solid("accent6")) +
     big("Text shadow", solid("accent1") + f'<a:effectLst><a:outerShdw blurRad="38100" dist="38100" dir="2700000" algn="tl">{clr("000000+alpha=50000")}</a:outerShdw></a:effectLst>') +
     big("Text reflection", solid("accent3") + '<a:effectLst><a:reflection blurRad="6350" stA="55000" endA="300" endPos="45500" dir="5400000" sy="-100000" algn="bl" rotWithShape="0"/></a:effectLst>') +
     big("Half transparent", solid("tx1+alpha=40000")))
s.tb(40, 320, 430, 60, big("Text glow", solid("accent4") + f'<a:effectLst><a:glow rad="101600">{clr("accent6+alpha=60000")}</a:glow></a:effectLst>'))

# 4
section("4 Paragraphs")
s = Slide("4 Paragraph formatting", "alignment (6 kinds), line spacing in percent and points, space before and after, indents, tab stops, font alignment, line break rules")
LONG = "This paragraph is long enough to wrap over more than one line, so that the alignment and the spacing can be compared."
s.tb(40, 90, 430, 400, "".join(para(run(f"{n}: {LONG}", 11), f'algn="{a}"') + para(sz=5) for a, n in (("l", "Left"), ("ctr", "Centred"), ("r", "Right"), ("just", "Justified"), ("justLow", "Low justified"), ("dist", "Distributed"))), line=ln("bg2+lumMod=75000", .5))
sp_ = lambda t, v: f'<a:{t}><a:{"spcPct" if v > 3000 else "spcPts"} val="{v}"/></a:{t}>'
s.tb(490, 90, 430, 400, para(run("Line spacing 80 %. " + LONG, 11), inner=sp_("lnSpc", 80000)) + para(run("Line spacing 150 %. " + LONG, 11), inner=sp_("lnSpc", 150000)) +
     para(run("Line spacing exactly 20 pt. " + LONG, 11), inner=sp_("lnSpc", 2000)) + para(run("12 pt before, 100 % after", 11), inner=sp_("spcBef", 1200) + sp_("spcAft", 100000)) +
     para(run("First line indent. " + LONG, 11), f'indent="{E(30)}"') + para(run("Hanging indent and right margin. " + LONG, 11), f'marL="{E(40)}" marR="{E(60)}" indent="{-E(40)}"') +
     "".join(para(run("Left\tcentre\tright\t12.50" if i else "Tab\tstops\tof all\tkinds", 11), 'defTabSz="457200"', "<a:tabLst>" + "".join(f'<a:tab pos="{E(p)}" algn="{a}"/>' for p, a in ((60, "l"), (160, "ctr"), (280, "r"), (360, "dec"))) + "</a:tabLst>") for i in range(2)) +
     "".join(para(run("Aa", 22) + run(f" fontAlgn {f}", 9), f'fontAlgn="{f}"') for f in ("t", "ctr", "b", "base")) + para(run("Latin line break inside words and hanging punctuation off", 11), 'latinLnBrk="1" eaLnBrk="0" hangingPunct="0"'), line=ln("bg2+lumMod=75000", .5))

# 5
section("5 Bullets and numbering")
s = Slide("5 Bullets", "character bullets, bullet colour, size in percent and points, bullet font, picture bullets, no bullet, nine levels")
bu = lambda t, inner, lvl=0, sz=14: para(run(t, sz), f'marL="{E(20 + 20 * lvl)}" indent="{-E(20)}" lvl="{lvl}"', inner)
ch = lambda c: f'<a:buFont typeface="Arial"/><a:buChar char="{c}"/>'
s.tb(40, 90, 430, 380, bu("Round bullet", ch("•")) + bu("Dash", ch("–")) + bu("Bullet colour", f'<a:buClr>{clr("accent2")}</a:buClr>' + ch("■")) + bu("Size 150 %", '<a:buSzPct val="150000"/>' + ch("•")) +
     bu("Size 8 pt", '<a:buSzPts val="800"/>' + ch("•")) + bu("Colour, size and font follow the text", "<a:buClrTx/><a:buSzTx/><a:buFontTx/><a:buChar char=\"-\"/>") +
     bu("Symbol font bullet", '<a:buFont typeface="Wingdings" pitchFamily="2" charset="2"/><a:buChar char="\u00fc"/>') + bu("Picture bullet", f'<a:buBlip><a:blip r:embed="{s.img("bullet.png")}"/></a:buBlip>') +
     bu("Large picture bullet", f'<a:buSzPct val="150000"/><a:buBlip><a:blip r:embed="{s.img("bullet.png")}"/></a:buBlip>') + bu("No bullet, same indent", "<a:buNone/>") + bu("Emoji as bullet", ch("★")))
s.tb(490, 90, 430, 380, "".join(bu(f"Level {i + 1}", ch("•–▪›»"[i % 5]), i) for i in range(9)) + "".join(bu(t, '<a:buFont typeface="+mj-lt"/><a:buAutoNum type="%s"/>' % f, l) for t, f, l in (
    ("Outline one", "romanUcPeriod", 0), ("Sub item", "alphaLcPeriod", 1), ("Sub item", "alphaLcPeriod", 1), ("Sub sub item", "arabicPeriod", 2), ("Sub item goes on", "alphaLcPeriod", 1), ("Outline two", "romanUcPeriod", 0))))
AUTO = """alphaLcParenBoth alphaUcParenBoth alphaLcParenR alphaUcParenR alphaLcPeriod alphaUcPeriod arabicParenBoth arabicParenR arabicPeriod arabicPlain romanLcParenBoth romanUcParenBoth
romanLcParenR romanUcParenR romanLcPeriod romanUcPeriod circleNumDbPlain circleNumWdBlackPlain circleNumWdWhitePlain arabicDbPeriod arabicDbPlain ea1ChsPeriod ea1ChsPlain ea1ChtPeriod ea1ChtPlain
ea1JpnChsDbPeriod ea1JpnKorPlain ea1JpnKorPeriod arabic1Minus arabic2Minus hebrew2Minus thaiAlphaPeriod thaiAlphaParenR thaiAlphaParenBoth thaiNumPeriod thaiNumParenR thaiNumParenBoth
hindiAlphaPeriod hindiNumPeriod hindiNumParenR hindiAlpha1Period""".split()
s = Slide("5 Automatic numbering", f"all {len(AUTO)} auto number types, two items each, start value 9 in the last column")
for i in range(4):
    s.tb(40 + 222 * i, 88, 214, 410, "".join(para(run(f"{a}{' (next)' if j else ''}", 10), f'marL="{E(34)}" indent="{-E(34)}"', f'<a:buFont typeface="+mj-lt"/><a:buAutoNum type="{a}"{" startAt=" + chr(34) + "9" + chr(34) if i == 3 else ""}/>')
                                                   for a in AUTO[i * 11:i * 11 + 11] for j in range(2)))

# 6
section("6 Text boxes and WordArt")
s = Slide("6 Text boxes", "no autofit, shrink on overflow, resize shape, wrap off, anchors top, middle, bottom, centred anchor, insets, columns, overflow, rotated text")
box = dict(line=ln("accent1", 1), sz=11)
s.tb(40, 90, 200, 60, "noAutofit: " + LONG, body='wrap="square" vertOverflow="clip" horzOverflow="clip"', bodyin="<a:noAutofit/>", **box)
s.tb(260, 90, 200, 60, "normAutofit: " + LONG, body='wrap="square"', bodyin='<a:normAutofit fontScale="77500" lnSpcReduction="20000"/>', **box)
s.tb(480, 90, 200, 60, "spAutoFit: the shape grows with its text.", body='wrap="square"', bodyin="<a:spAutoFit/>", **box)
s.tb(700, 90, 220, 24, "wrap none: one single line, no wrap", body='wrap="none"', bodyin="<a:spAutoFit/>", **box)
for i, (a, x) in enumerate((("t", 0), ("ctr", 0), ("b", 0), ("t", 1), ("ctr", 1), ("b", 1))):
    s.tb(40 + 148 * i, 170, 138, 80, f"anchor {a}{', centred' if x else ''}", body=f'wrap="square" anchor="{a}" anchorCtr="{x}"', **box)
s.tb(40, 266, 210, 90, "Insets: 1 cm left, 0.5 cm top, none on the right and at the bottom. " + LONG[:60], body='wrap="square" lIns="360000" tIns="180000" rIns="0" bIns="0"', **box)
s.tb(270, 266, 650, 90, "Three columns with a gap." + f" {LONG}" * 5, body='wrap="square" numCol="3" spcCol="182880"', **box)
s.tb(40, 376, 210, 100, "Two columns, from right to left. " + LONG, body='wrap="square" numCol="2" spcCol="91440" rtlCol="1"', **box)
s.tb(290, 390, 160, 60, "Body rotated by 15 degrees", body='wrap="square" rot="900000" anchor="ctr"', algn="ctr", **box)
s.tb(490, 390, 160, 60, "Shape rotated, text upright", body='wrap="square" upright="1" anchor="ctr"', xf='rot="1200000"', algn="ctr", **box)
s.sp(700, 376, 200, 110, "Text in an ellipse uses the text rectangle of the shape", "ellipse", solid("accent1+lumMod=20000+lumOff=80000"), sz=11, algn="ctr", body='anchor="ctr"')
s = Slide("6 Vertical text", "text directions: horz, vert, vert270, eaVert, mongolianVert, wordArtVert, wordArtVertRtl")
for i, v in enumerate("horz vert vert270 eaVert mongolianVert wordArtVert wordArtVertRtl".split()):
    s.tb(40 + 127 * i, 110, 117, 340, f"{v}\n縦書き text 123" if "ordArt" not in v else "Word 縦", body=f'wrap="square" vert="{v}"', line=ln("accent1", 1), sz=14)
WARPS = """textPlain textStop textTriangle textTriangleInverted textChevron textChevronInverted textRingInside textRingOutside textArchUp textArchDown textCircle textButton textArchUpPour textArchDownPour
textCirclePour textButtonPour textCurveUp textCurveDown textCanUp textCanDown textWave1 textWave2 textDoubleWave1 textWave4 textInflate textDeflate textInflateBottom textDeflateBottom textInflateTop textDeflateTop
textDeflateInflate textDeflateInflateDeflate textFadeRight textFadeLeft textFadeUp textFadeDown textSlantUp textSlantDown textCascadeUp textCascadeDown""".split()
s = Slide("6 WordArt", f"all {len(WARPS)} text warp presets, some with adjust values")
ADJ = {"textWave1": '<a:gd name="adj1" fmla="val 20000"/><a:gd name="adj2" fmla="val 0"/>', "textChevron": '<a:gd name="adj" fmla="val 40000"/>', "textInflate": '<a:gd name="adj" fmla="val 18750"/>'}
for x, y, w in grid(WARPS, 8, 40, 88, 111, 82):
    s.tb(x + 6, y, 96, 58, para(run("Kitchen" if "Cir" not in w and "But" not in w else "Round and round", 20, solid("accent1"), b=1), 'algn="ctr"'), body='wrap="none" lIns="0" tIns="0" rIns="0" bIns="0"', bodyin=f'<a:prstTxWarp prst="{w}"><a:avLst>{ADJ.get(w, "")}</a:avLst></a:prstTxWarp>', name=w)
    label(s, x, y + 62, 108, w[4:], 7)

# 7
section("7 Scripts and directions")
s = Slide("7 Right-to-left and East Asian text", "rtl paragraphs, Arabic, Hebrew, mixed runs, right-to-left bullets, Chinese, Japanese, Korean, Hindi, Thai, combined characters, emoji")
ar = lambda t, lang, inner="", ppr="": para(run(t, 16, '<a:cs typeface="Arial"/>', lang=lang), f'algn="r" rtl="1"{ppr}', inner)
s.tb(490, 90, 430, 210, ar("هذا نص عربي للاختبار ١٢٣", "ar-SA") + ar("זהו טקסט לבדיקה 123", "he-IL") + para(run("نص عربي مع ", 16, lang="ar-SA") + run("English words", 16) + run(" في الوسط", 16, lang="ar-SA"), 'algn="r" rtl="1"') +
     ar("نقطة أولى", "ar-SA", ch("•"), f' marL="0" marR="{E(24)}" indent="{-E(24)}"') + ar("نقطة ثانية", "ar-SA", '<a:buFont typeface="+mj-lt"/><a:buAutoNum type="arabicPeriod"/>', f' marL="0" marR="{E(24)}" indent="{-E(24)}"'), line=ln("accent1", .75))
ea = lambda t, lang, f: para(run(t, 16, f'<a:ea typeface="{f}"/>', lang=lang, altLang="en-GB"))
s.tb(40, 90, 430, 210, ea("这是用于测试的中文文本。", "zh-CN", "SimSun") + ea("這是用於測試的中文文字。", "zh-TW", "PMingLiU") + ea("これはテスト用の文章です。", "ja-JP", "MS Gothic") + ea("이것은 테스트용 텍스트입니다.", "ko-KR", "Malgun Gothic") +
     para(run("全角 half width ｶﾅ", 16, lang="ja-JP", kumimoji=1)), line=ln("accent1", .75))
s.tb(40, 316, 430, 160, para(run("यह परीक्षण के लिए पाठ है", 16, lang="hi-IN")) + para(run("นี่คือข้อความสำหรับทดสอบ", 16, lang="th-TH")) + para(run("Это текст для проверки", 16, lang="ru-RU")) + para(run("Αυτό είναι ένα δοκιμαστικό κείμενο", 16, lang="el-GR")), line=ln("accent1", .75))
s.tb(490, 316, 430, 160, para(run("Combined: e\u0301 a\u0308 n\u0303 o\u0302\u0323 fi ffi", 16)) + para(run("Precomposed: é ä ñ ộ", 16)) + para(run("Emoji: 🙂 👩‍🍳 🍲 🏳️‍🌈", 16)) + para(run("No-break\u00a0space, soft\u00adhyphen, zero\u200bwidth space", 16)), line=ln("accent1", .75))

# 8
section("8 Tables")
A16 = "http://schemas.microsoft.com/office/drawing/2014/main"


def tc(t="", at="", pa="", inner="", algn=""):
    return (f'<a:tc{" " + at if at else ""}><a:txBody><a:bodyPr/><a:lstStyle/>{paras(t, 11, algn or None)}</a:txBody>'
            f'<a:tcPr{" " + pa if pa else ""}>{inner}</a:tcPr></a:tc>')


def table(s, x, y, cols, rows, style, flags='firstRow="1" bandRow="1"', name="Table", rh=24, ids=False, descr="", eff=""):
    ex = lambda u, t, i: f'<a:extLst><a:ext uri="{u}"><a16:{t} xmlns:a16="{A16}" val="{10000 + i}"/></a:ext></a:extLst>' if ids else ""
    gc = "".join(f'<a:gridCol w="{E(w)}">{ex("{9D8B030D-6E8A-4147-A177-3AD203B41FA5}", "colId", i)}</a:gridCol>' for i, w in enumerate(cols))
    rh = rh if isinstance(rh, list) else [rh] * len(rows)
    tr = "".join(f'<a:tr h="{E(rh[i])}">{"".join(c if c.startswith("<") else tc(c) for c in r)}{ex("{0D108BD9-81ED-4DB2-BD59-A6C34878D82A}", "rowId", 50 + i)}</a:tr>' for i, r in enumerate(rows))
    return s.frame(x, y, sum(cols), sum(rh), "http://schemas.openxmlformats.org/drawingml/2006/table",
                   f'<a:tbl><a:tblPr {flags}>{eff}<a:tableStyleId>{style}</a:tableStyleId></a:tblPr><a:tblGrid>{gc}</a:tblGrid>{tr}</a:tbl>', name, descr)


OWN, MEDIUM, PLAIN = guid(1), "{5C22544A-7EE6-4342-B048-85BDC9FD1C3A}", "{2D5ABB26-0587-4C30-8999-92F81FD0307C}"
s = Slide("8 Table styles", "own table style from tableStyles.xml, built-in style by id, header, total, banded rows and columns, first and last column")
DATA = [["Dish", "Spring", "Summer", "Total"], ["Soup", "12", "18", "30"], ["Bread", "20", "25", "45"], ["Salad", "8", "31", "39"], ["All", "40", "74", "114"]]
for i, (st, fl, t) in enumerate(((OWN, 'firstRow="1" lastRow="1" bandRow="1"', "Own style: header, total, banded rows"), (OWN, 'firstCol="1" lastCol="1" bandCol="1"', "Own style: columns"),
                                 (MEDIUM, 'firstRow="1" firstCol="1" bandRow="1"', "Built-in style, only its id is in the file"), (PLAIN, "", "Built-in: no style, no grid"))):
    x, y = 40 + 450 * (i % 2), 92 + 200 * (i // 2)
    s.tb(x, y, 420, 20, t, 11)
    table(s, x, y + 24, [120, 100, 100, 100], DATA, st, fl, ids=i == 0, name=t, descr="Meals per season")
s = Slide("8 Cells", "merged cells across and down, own borders with dashes, diagonal borders, cell fills (solid, gradient, pattern, picture, none), margins, anchors, vertical text")
B = lambda t, c="accent2", w=2, d="solid", cmpd="sng": f'<a:{t} w="{E(w)}" cap="flat" cmpd="{cmpd}" algn="ctr">{solid(c)}<a:prstDash val="{d}"/><a:round/><a:headEnd type="none"/><a:tailEnd type="none"/></a:{t}>'
GL = "".join(B(t, "tx1+lumMod=50000+lumOff=50000", .75) for t in ("lnL", "lnR", "lnT", "lnB"))
rows = [[tc("Three columns merged", 'gridSpan="3"', 'anchor="ctr"', GL + solid("accent1+lumMod=40000+lumOff=60000"), "ctr"), tc("", 'hMerge="1"'), tc("", 'hMerge="1"'), tc("Two by two merged", 'rowSpan="2" gridSpan="2"', 'anchor="ctr"', GL + solid("accent6+lumMod=40000+lumOff=60000"), "ctr"), tc("", 'rowSpan="2" hMerge="1"')],
        [tc("Two rows merged", 'rowSpan="2"', 'anchor="b"', GL), tc("Dashed", "", "", B("lnL", d="dash") + B("lnR", d="dash") + B("lnT", d="sysDot") + B("lnB", d="lgDashDot")), tc("Double line", "", "", B("lnL", "accent3", 4, cmpd="dbl") + B("lnR", "accent3", 4, cmpd="dbl") + B("lnT", "accent3", 4, cmpd="dbl") + B("lnB", "accent3", 4, cmpd="dbl")),
         tc("", 'gridSpan="2" vMerge="1"'), tc("", 'hMerge="1" vMerge="1"')],
        [tc("", 'vMerge="1"'), tc("Diagonals", "", "", GL + B("lnTlToBr", "accent4", 1) + B("lnBlToTr", "accent4", 1)), tc("Gradient", "", "", GL + grad([(0, "accent2+tint=40000"), (100000, "accent2")])), tc("Pattern", "", "", GL + patt("wdDnDiag", "accent3+tint=50000")),
         tc("Picture", "", "", GL + f'<a:blipFill><a:blip r:embed="{s.img("tile.png")}"><a:alphaModFix amt="50000"/></a:blip><a:tile tx="0" ty="0" sx="100000" sy="100000" flip="none" algn="tl"/></a:blipFill>')],
        [tc("Turned 90", "", 'vert="vert" anchor="ctr"', GL, "ctr"), tc("Turned 270", "", 'vert="vert270" anchor="ctr"', GL, "ctr"), tc("縦書き", "", 'vert="eaVert"', GL), tc("Large margins", "", f'marL="{E(24)}" marR="{E(24)}" marT="{E(18)}" marB="{E(4)}"', GL), tc("No fill, centred", "", 'anchor="ctr" anchorCtr="1"', GL + NOFILL)],
        [tc("• in cell\nSecond paragraph", "", "", GL), tc("Right", "", 'anchor="t"', GL, "r"), tc("Right to left نص", "", 'horzOverflow="overflow"', GL, "r"), tc("", "", "", GL), tc("Empty on the left", "", "", GL)]]
table(s, 40, 92, [176] * 5, rows, PLAIN, "", "Cell formatting", [36, 50, 50, 110, 60], descr="Table with merged cells, borders and fills")
s = Slide("8 Right-to-left table", "tblPr rtl, table effect on the whole table, uneven rows and columns")
table(s, 40, 100, [300, 80, 160, 60], [["Column one is on the right", "Two", "Three", "Four"], ["1", "2", "3", "4"], ["Tall row", "", "", ""]], OWN, 'rtl="1" firstRow="1" bandRow="1"', "RTL table", [24, 24, 90],
      eff=f'<a:effectLst><a:outerShdw blurRad="76200" dist="50800" dir="2700000" algn="tl" rotWithShape="0">{clr("000000+alpha=40000")}</a:outerShdw></a:effectLst>')

# 9
section("9 Charts")
L, RI = (40, 90, 430, 400), (490, 90, 430, 400)
d2 = Data(CATS, Soup=[12, 18, 25, 31], Bread=[20, 25, 22, 19], Salad=[14, 31, 16, 6])
fc = lambda i: cspr(solid(f"accent{i}"))
s = Slide("9 Bar charts", "clustered columns with labels, data point formats, trend line, error bars, stacked 100 % horizontal bars, overlap, gap, a shape in the chart, embedded workbooks")
S_CHART = s
C_ANIM = chart(s, *L, "Clustered columns", d2, f'<c:barChart><c:barDir val="col"/>{grouping("clustered")}' + d2.one(0, fc(1) + '<c:invertIfNegative val="0"/>' + f'<c:dPt><c:idx val="2"/><c:invertIfNegative val="0"/><c:bubble3D val="0"/>{cspr(patt("wdUpDiag", "accent4"), ln("accent4", 1))}</c:dPt>' + dl("val", "outEnd", fmt="0.0")
      + f'<c:trendline><c:name>Trend</c:name>{cspr(line=ln("accent4", 1.5, "<a:prstDash val=" + chr(34) + "dash" + chr(34) + "/>"))}<c:trendlineType val="linear"/><c:forward val="0.5"/><c:dispRSqr val="1"/><c:dispEq val="1"/></c:trendline>')
      + d2.one(1, fc(2) + '<c:invertIfNegative val="0"/><c:errBars><c:errBarType val="both"/><c:errValType val="percentage"/><c:noEndCap val="0"/><c:val val="15"/></c:errBars>')
      + f'<c:gapWidth val="80"/><c:overlap val="-10"/>{IDS}</c:barChart>' + CATVAL, user=True)
chart(s, *RI, "Stacked to 100 %", d2, f'<c:barChart><c:barDir val="bar"/>{grouping("percentStacked")}' + "".join(d2.one(i, fc(i + 1) + '<c:invertIfNegative val="0"/>' + dl("val ser" if i == 0 else "val", "ctr")) for i in range(3)) + f'<c:gapWidth val="50"/><c:overlap val="100"/>{IDS}</c:barChart>'
      + axis("catAx", 1, 2, "l", scale='<c:orientation val="maxMin"/>') + axis("valAx", 2, 1, "b", grid=True, fmt="0%", crosses="max"), legend="r")
s = Slide("9 Line and area charts", "markers, smoothed line, gap in the data, drop lines, high-low lines, data table, date axis, stacked areas, gradient series, axis titles")
dg = Data(CATS, Soup=[12, 18, None, 31], Bread=[20, 25, 22, 19])
mk = lambda sym, c, z=8: f'<c:marker><c:symbol val="{sym}"/><c:size val="{z}"/>{cspr(solid(c), ln("bg1", .75))}</c:marker>'
chart(s, *L, "Lines with a gap", dg, f'<c:lineChart>{grouping("standard")}' + dg.one(0, cspr(line=ln("accent1", 2.25, attrs='cap="rnd"')) + mk("diamond", "accent1", 10) + dl("val", "t"), '<c:smooth val="0"/>') + dg.one(1, cspr(line=ln("accent2", 2.25, '<a:prstDash val="sysDash"/>')) + mk("triangle", "accent2"), '<c:smooth val="1"/>')
      + f'<c:dropLines>{cspr(line=ln("808080", .5))}</c:dropLines><c:hiLowLines>{cspr(line=ln("accent4", 1))}</c:hiLowLines><c:marker val="1"/>{IDS}</c:lineChart>' + axis("catAx", 1, 2, "b", "Season") + axis("valAx", 2, 1, "l", "Portions", grid=True),
      after='<c:dTable><c:showHorzBorder val="1"/><c:showVertBorder val="1"/><c:showOutline val="1"/><c:showKeys val="1"/></c:dTable>', legend=None)
dd = Data([45292, 45323, 45352, 45383, 45413], Visits=[10, 14, 9, 17, 21], Orders=[6, 8, 7, 9, 12])
chart(s, *RI, "Areas on a date axis", dd, f'<c:areaChart>{grouping("stacked")}' + dd.one(0, cspr(grad([(0, "accent1"), (100000, "accent1+tint=40000")]))) + dd.one(1, cspr(solid("accent3+alpha=70000"))) + f'{IDS}</c:areaChart>'
      + axis("dateAx", 1, 2, "b", fmt="mmm yy", extra='<c:auto val="1"/><c:lblOffset val="100"/><c:baseTimeUnit val="months"/><c:majorUnit val="1"/><c:majorTimeUnit val="months"/>') + axis("valAx", 2, 1, "l", grid=True), blanks="zero")
s = Slide("9 Pie and doughnut charts", "varied colours, exploded slice, first slice angle, labels with name and percent, leader lines, two rings, hole size")
dp = Data(CATS, Meals=[35, 25, 22, 18], Last_year=[30, 30, 20, 20])
pt = lambda i, c, ex="": f'<c:dPt><c:idx val="{i}"/><c:bubble3D val="0"/>{ex}{cspr(solid(c), ln("bg1", 1))}</c:dPt>'
P1 = Data(CATS, Meals=dp.ser["Meals"])
chart(s, *L, "Pie", P1, '<c:pieChart><c:varyColors val="1"/>' + P1.one(0, "".join(pt(i, f"accent{i + 1}", '<c:explosion val="14"/>' if i == 1 else "") for i in range(4)) + dl("cat pct", "outEnd").replace("</c:dLbls>", '<c:showLeaderLines val="1"/></c:dLbls>')) + '<c:firstSliceAng val="40"/></c:pieChart>', legend=None)
chart(s, *RI, "Doughnut", dp, '<c:doughnutChart><c:varyColors val="1"/>' + "".join(dp.one(j, "".join(pt(i, f"accent{i + 1}" + ("+tint=60000" if j else "")) for i in range(4)) + (dl("pct") if not j else "")) for j in range(2)) + '<c:firstSliceAng val="0"/><c:holeSize val="45"/></c:doughnutChart>', legend="r")
s = Slide("9 Scatter and bubble charts", "XY data, logarithmic axis, polynomial trend line, custom error bars, bubble sizes, transparent bubbles, fixed axis range")
dx = Data([1, 2, 3.5, 5, 7, 9], Measured=[2, 5, 14, 40, 160, 700])
VV = lambda a="", b="": axis("valAx", 1, 2, "b", "x", scale=a, extra='<c:crossBetween val="midCat"/>') + axis("valAx", 2, 1, "l", "y", grid=True, scale=b, extra='<c:crossBetween val="midCat"/>')
chart(s, *L, "Scatter, log scale", dx, '<c:scatterChart><c:scatterStyle val="lineMarker"/><c:varyColors val="0"/>' + dx.one(0, cspr(line=ln(None)) + mk("circle", "accent1", 9) + f'<c:trendline>{cspr(line=ln("accent2", 1.5))}<c:trendlineType val="poly"/><c:order val="2"/><c:dispRSqr val="0"/><c:dispEq val="0"/></c:trendline>'
      '<c:errBars><c:errDir val="y"/><c:errBarType val="plus"/><c:errValType val="cust"/><c:noEndCap val="1"/><c:plus><c:numLit><c:formatCode>General</c:formatCode><c:ptCount val="6"/>' + "".join(f'<c:pt idx="{i}"><c:v>{v}</c:v></c:pt>' for i, v in enumerate((1, 2, 5, 20, 60, 200))) + '</c:numLit></c:plus></c:errBars>', '<c:smooth val="0"/>', xy=True)
      + f'{IDS}</c:scatterChart>' + VV(b='<c:logBase val="10"/><c:orientation val="minMax"/>'))
db = Data([1, 3, 5, 7], Price=[4, 7, 3, 8], Size=[10, 30, 18, 45])
bub = db.one(0, cspr(solid("accent5+alpha=60000"), ln("accent5", 1)) + '<c:invertIfNegative val="0"/>' + dl("bub", "ctr"), db.num("bubbleSize", 2, db.ser["Size"]) + '<c:bubble3D val="0"/>', xy=True)
chart(s, *RI, "Bubbles", db, f'<c:bubbleChart><c:varyColors val="0"/>{bub}<c:bubbleScale val="80"/><c:showNegBubbles val="0"/><c:sizeRepresents val="area"/>{IDS}</c:bubbleChart>' + VV('<c:orientation val="minMax"/><c:max val="9"/><c:min val="0"/>', '<c:orientation val="minMax"/><c:max val="12"/><c:min val="0"/>'))
s = Slide("9 Radar and stock charts", "radar with markers, open, high, low, close with up and down bars")
chart(s, *L, "Radar", d2, '<c:radarChart><c:radarStyle val="marker"/><c:varyColors val="0"/>' + "".join(d2.one(i, cspr(line=ln(f"accent{i + 1}", 2)) + mk("square", f"accent{i + 1}", 6)) for i in range(2)) + f'{IDS}</c:radarChart>' + axis("catAx", 1, 2, "b", grid=True) + axis("valAx", 2, 1, "l", grid=True, extra='<c:crossBetween val="between"/>'))
dk = Data([45292, 45293, 45294, 45295, 45296], Open=[20, 22, 25, 23, 24], High=[24, 27, 26, 26, 29], Low=[18, 21, 22, 20, 23], Close=[22, 25, 23, 24, 28])
chart(s, *RI, "Stock", dk, "<c:stockChart>" + "".join(dk.one(i, cspr(line=ln(None)) + '<c:marker><c:symbol val="none"/></c:marker>', '<c:smooth val="0"/>') for i in range(4)) + f'<c:hiLowLines>{cspr(line=ln("tx1", 1))}</c:hiLowLines><c:upDownBars><c:gapWidth val="120"/><c:upBars>{fc(3)}</c:upBars><c:downBars>{fc(4)}</c:downBars></c:upDownBars>{IDS}</c:stockChart>'
      + axis("dateAx", 1, 2, "b", fmt="dd/mm", extra='<c:auto val="1"/><c:lblOffset val="100"/><c:baseTimeUnit val="days"/>') + axis("valAx", 2, 1, "l", grid=True, scale='<c:orientation val="minMax"/><c:min val="15"/>', extra='<c:crossBetween val="between"/>'))
s = Slide("9 Combined and 3D charts", "columns and line with a secondary axis, moving average, 3D columns with view, walls and floor")
dc = Data(CATS, Portions=[120, 180, 160, 140], Share=[0.2, 0.35, 0.3, 0.15])
chart(s, *L, "Columns and line", dc, f'<c:barChart><c:barDir val="col"/>{grouping("clustered")}' + dc.one(0, fc(1) + '<c:invertIfNegative val="0"/>') + f'<c:gapWidth val="100"/>{IDS}</c:barChart><c:lineChart>{grouping("standard")}'
      + dc.one(1, cspr(line=ln("accent2", 2.5)) + mk("circle", "accent2") + f'<c:trendline>{cspr(line=ln("accent4", 1))}<c:trendlineType val="movingAvg"/><c:period val="2"/><c:dispRSqr val="0"/><c:dispEq val="0"/></c:trendline>', '<c:smooth val="0"/>') + '<c:marker val="1"/><c:axId val="3"/><c:axId val="4"/></c:lineChart>'
      + CATVAL + axis("catAx", 3, 4, "b", delete=1) + axis("valAx", 4, 3, "r", "Share", fmt="0%", crosses="max", extra='<c:crossBetween val="between"/>'))
wall = lambda t: f'<c:{t}><c:thickness val="0"/>{cspr(solid("bg2"))}</c:{t}>'
chart(s, *RI, "3D columns", d2, f'<c:bar3DChart><c:barDir val="col"/>{grouping("standard")}' + "".join(d2.one(i, fc(i + 1) + '<c:invertIfNegative val="0"/>') for i in range(3)) + '<c:gapWidth val="100"/><c:shape val="cylinder"/><c:axId val="1"/><c:axId val="2"/><c:axId val="3"/></c:bar3DChart>'
      + axis("catAx", 1, 2, "b") + axis("valAx", 2, 1, "l", grid=True) + axis("serAx", 3, 1, "b"), v3d='<c:view3D><c:rotX val="15"/><c:rotY val="20"/><c:rAngAx val="0"/><c:perspective val="30"/></c:view3D>' + wall("floor") + wall("sideWall") + wall("backWall"))

# 10
section("10 SmartArt")
s = Slide("10 SmartArt", "diagram data, own layout definition, quick style, colours and the fallback drawing part")
STEPS = ["Collect", "Prepare", "Cook", "Serve"]
dn = lambda k, body, ct: (pkg.add(f"ppt/diagrams/{k}1.xml", HEAD + body, ct), f"ppt/diagrams/{k}1.xml")[1]
DD = "http://schemas.microsoft.com/office/drawing/2008/diagram"
LO, QS, CO = "urn:example-org:kitchen-sink:layout", "urn:example-org:kitchen-sink:style", "urn:example-org:kitchen-sink:colors"
dt_ = lambda t: f'<dgm:t><a:bodyPr/><a:lstStyle/>{para(run(t)) if t else "<a:p><a:endParaRPr lang=" + chr(34) + "en-GB" + chr(34) + "/></a:p>"}</dgm:t>'
pts = f'<dgm:pt modelId="{guid(100)}" type="doc"><dgm:prSet loTypeId="{LO}" loCatId="process" qsTypeId="{QS}" qsCatId="simple" csTypeId="{CO}" csCatId="accent1" phldr="0"/><dgm:spPr/>{dt_("")}</dgm:pt>'
cx = ""
for i, t in enumerate(STEPS):
    a, p1, s1, c1 = (guid(110 + i * 10 + j) for j in range(4))
    pts += (f'<dgm:pt modelId="{a}"><dgm:prSet/><dgm:spPr/>{dt_(t)}</dgm:pt><dgm:pt modelId="{p1}" type="parTrans" cxnId="{c1}"><dgm:prSet/><dgm:spPr/>{dt_("")}</dgm:pt>'
            f'<dgm:pt modelId="{s1}" type="sibTrans" cxnId="{c1}"><dgm:prSet/><dgm:spPr/>{dt_("")}</dgm:pt>')
    cx += f'<dgm:cxn modelId="{c1}" srcId="{guid(100)}" destId="{a}" srcOrd="{i}" destOrd="0" parTransId="{p1}" sibTransId="{s1}"/>'
DN = f'xmlns:dgm="{DGM}" xmlns:a="{A}"'
dspst = '<dsp:style><a:lnRef idx="2"><a:scrgbClr r="0" g="0" b="0"/></a:lnRef><a:fillRef idx="1"><a:scrgbClr r="0" g="0" b="0"/></a:fillRef><a:effectRef idx="0"><a:scrgbClr r="0" g="0" b="0"/></a:effectRef><a:fontRef idx="minor"><a:schemeClr val="lt1"/></a:fontRef></dsp:style>'
dsp = ""
for i, t in enumerate(STEPS):
    x = 230 * i
    dsp += (f'<dsp:sp modelId="{guid(200 + i)}"><dsp:nvSpPr><dsp:cNvPr id="0" name=""/><dsp:cNvSpPr/></dsp:nvSpPr><dsp:spPr>{xfrm(x, 130, 170, 100)}{geom("roundRect|adj=10000")}{solid("accent1")}{ln("lt1", 1)}</dsp:spPr>{dspst}'
            f'<dsp:txBody><a:bodyPr lIns="91440" tIns="91440" rIns="91440" bIns="91440" anchor="ctr" anchorCtr="0"><a:noAutofit/></a:bodyPr><a:lstStyle/>{para(run(t, 22), chr(97) + "lgn=" + chr(34) + "ctr" + chr(34))}</dsp:txBody><dsp:txXfrm>{xfrm(x + 3, 133, 164, 94)[8:-9]}</dsp:txXfrm></dsp:sp>')
    if i < 3:
        dsp += (f'<dsp:sp modelId="{guid(210 + i)}"><dsp:nvSpPr><dsp:cNvPr id="0" name=""/><dsp:cNvSpPr/></dsp:nvSpPr><dsp:spPr>{xfrm(x + 182, 162, 36, 36)}{geom("rightArrow|adj1=60000|adj2=50000")}{solid("accent1+tint=60000")}{ln(None)}</dsp:spPr>{dspst}</dsp:sp>')
part = dn("drawing", f'<dsp:drawing xmlns:dgm="{DGM}" xmlns:dsp="{DD}" xmlns:a="{A}"><dsp:spTree><dsp:nvGrpSpPr><dsp:cNvPr id="0" name=""/><dsp:cNvGrpSpPr/></dsp:nvGrpSpPr><dsp:grpSpPr/>{dsp}</dsp:spTree></dsp:drawing>', "application/vnd.ms-office.drawingml.diagramDrawing+xml")
r_dr = s.rel("http://schemas.microsoft.com/office/2007/relationships/diagramDrawing", part)
r_dm = s.rel("diagramData", dn("data", f'<dgm:dataModel {DN}><dgm:ptLst>{pts}</dgm:ptLst><dgm:cxnLst>{cx}</dgm:cxnLst><dgm:bg/><dgm:whole/><dgm:extLst><a:ext uri="http://schemas.microsoft.com/office/drawing/2008/diagram">'
                                       f'<dsp:dataModelExt xmlns:dsp="{DD}" relId="{r_dr}" minVer="http://schemas.openxmlformats.org/drawingml/2006/diagram"/></a:ext></dgm:extLst></dgm:dataModel>', CT + "drawingml.diagramData+xml"))
smp = "".join(f'<dgm:{t}{u}><dgm:dataModel><dgm:ptLst><dgm:pt modelId="0" type="doc"/><dgm:pt modelId="1"/><dgm:pt modelId="2"/></dgm:ptLst><dgm:cxnLst><dgm:cxn modelId="3" srcId="0" destId="1" srcOrd="0" destOrd="0"/><dgm:cxn modelId="4" srcId="0" destId="2" srcOrd="1" destOrd="0"/></dgm:cxnLst><dgm:bg/><dgm:whole/></dgm:dataModel></dgm:{t}>'
              for t, u in (("sampData", ""), ("styleData", ""), ("clrData", "")))
shp = lambda t: f'<dgm:shape xmlns:r="{R}"{" type=" + chr(34) + t + chr(34) if t else ""} r:blip=""><dgm:adjLst/></dgm:shape>'
r_lo = s.rel("diagramLayout", dn("layout", f'<dgm:layoutDef {DN} uniqueId="{LO}"><dgm:title val="Kitchen steps"/><dgm:desc val="Steps in a row with arrows"/><dgm:catLst><dgm:cat type="process" pri="500"/></dgm:catLst>{smp}'
    f'<dgm:layoutNode name="diagram"><dgm:varLst><dgm:dir/><dgm:resizeHandles val="exact"/></dgm:varLst><dgm:alg type="lin"/>{shp("")}<dgm:presOf/><dgm:constrLst><dgm:constr type="w" for="ch" ptType="node" refType="w"/>'
    '<dgm:constr type="h" for="ch" ptType="node" refType="w" refFor="ch" refPtType="node" fact="0.6"/><dgm:constr type="w" for="ch" ptType="sibTrans" refType="w" refFor="ch" refPtType="node" fact="0.3"/>'
    '<dgm:constr type="primFontSz" for="ch" ptType="node" op="equ" val="65"/></dgm:constrLst><dgm:ruleLst/><dgm:forEach name="nodes" axis="ch" ptType="node">'
    f'<dgm:layoutNode name="node" styleLbl="node1"><dgm:varLst><dgm:bulletEnabled val="1"/></dgm:varLst><dgm:alg type="tx"/>{shp("roundRect")}<dgm:presOf axis="desOrSelf" ptType="node"/><dgm:constrLst><dgm:constr type="lMarg" refType="primFontSz" fact="0.3"/><dgm:constr type="rMarg" refType="primFontSz" fact="0.3"/></dgm:constrLst>'
    f'<dgm:ruleLst><dgm:rule type="primFontSz" val="5" fact="NaN" max="NaN"/></dgm:ruleLst></dgm:layoutNode><dgm:forEach name="arrows" axis="followSib" ptType="sibTrans" cnt="1"><dgm:layoutNode name="sibTrans" styleLbl="sibTrans2D1"><dgm:alg type="conn"><dgm:param type="begPts" val="auto"/><dgm:param type="endPts" val="auto"/></dgm:alg>'
    f'{shp("conn")}<dgm:presOf axis="self"/><dgm:constrLst><dgm:constr type="h" refType="w" fact="0.62"/><dgm:constr type="connDist"/><dgm:constr type="begPad" refType="connDist" fact="0.25"/><dgm:constr type="endPad" refType="connDist" fact="0.22"/></dgm:constrLst><dgm:ruleLst/></dgm:layoutNode></dgm:forEach></dgm:forEach></dgm:layoutNode></dgm:layoutDef>', CT + "drawingml.diagramLayout+xml"))
scr = '<a:scrgbClr r="0" g="0" b="0"/>'
sty = lambda n, l, f, c: (f'<dgm:styleLbl name="{n}"><dgm:scene3d><a:camera prst="orthographicFront"/><a:lightRig rig="threePt" dir="t"/></dgm:scene3d><dgm:sp3d/><dgm:txPr/><dgm:style><a:lnRef idx="{l}">{scr}</a:lnRef><a:fillRef idx="{f}">{scr}</a:fillRef><a:effectRef idx="0">{scr}</a:effectRef>'
                          f'<a:fontRef idx="minor">{clr(c)}</a:fontRef></dgm:style></dgm:styleLbl>')
r_qs = s.rel("diagramQuickStyle", dn("quickStyle", f'<dgm:styleDef {DN} uniqueId="{QS}"><dgm:title val="Kitchen style"/><dgm:desc val=""/><dgm:catLst><dgm:cat type="simple" pri="10500"/></dgm:catLst><dgm:scene3d><a:camera prst="orthographicFront"/><a:lightRig rig="threePt" dir="t"/></dgm:scene3d>'
    + sty("node0", 2, 1, "lt1") + sty("node1", 2, 1, "lt1") + sty("sibTrans2D1", 0, 1, "lt1") + "</dgm:styleDef>", CT + "drawingml.diagramStyle+xml"))
cl = lambda n, f, l: f'<dgm:styleLbl name="{n}"><dgm:fillClrLst meth="repeat">{clr(f)}</dgm:fillClrLst><dgm:linClrLst meth="repeat">{clr(l)}</dgm:linClrLst><dgm:effectClrLst/><dgm:txLinClrLst/><dgm:txFillClrLst/><dgm:txEffectClrLst/></dgm:styleLbl>'
r_cs = s.rel("diagramColors", dn("colors", f'<dgm:colorsDef {DN} uniqueId="{CO}"><dgm:title val="Kitchen colours"/><dgm:desc val=""/><dgm:catLst><dgm:cat type="accent1" pri="11500"/></dgm:catLst>' + cl("node0", "accent1", "lt1") + cl("node1", "accent1", "lt1") + cl("sibTrans2D1", "accent1+tint=60000", "accent1+tint=60000") + "</dgm:colorsDef>", CT + "drawingml.diagramColors+xml"))
s.frame(40, 100, 880, 360, DGM, f'<dgm:relIds xmlns:dgm="{DGM}" r:dm="{r_dm}" r:lo="{r_lo}" r:qs="{r_qs}" r:cs="{r_cs}"/>', "SmartArt steps", "Four steps: collect, prepare, cook, serve")

# 11
section("11 Pictures")
s = Slide("11 Pictures", "crop, negative crop, crop to shape, outline, rotation, flips, tile, PNG transparency, SVG with PNG fallback, alt text, decorative flag")
DECO = '<a:extLst><a:ext uri="{C183D7F6-B498-43B3-948B-1728B52AA6E4}"><adec:decorative xmlns:adec="http://schemas.microsoft.com/office/drawing/2017/decorative" val="1"/></a:ext></a:extLst>'
PICS = [("Original", {}), ("Cropped", dict(src='<a:srcRect l="40000" t="10000" r="5000" b="30000"/>')), ("Negative crop", dict(src='<a:srcRect l="-15000" t="-15000" r="-15000" b="-15000"/>', more=ln("808080", .5))), ("Cropped to a shape", dict(g="ellipse")),
        ("Rounded, thick outline", dict(g="roundRect|adj=20000", more=ln("accent2", 4))), ("Rotated by 20 degrees", dict(small=1, xf='rot="1200000"')), ("Flipped sideways", dict(xf='flipH="1"')), ("Flipped upside down, rotated", dict(small=1, xf='rot="600000" flipV="1"')),
        ("Tiled in a picture", dict(img="tile.png", tail='<a:tile tx="0" ty="0" sx="60000" sy="60000" flip="xy" algn="ctr"/>')), ("PNG with transparency", dict(img="ring.png", sq=1, more=solid("accent6+lumMod=40000+lumOff=60000"))),
        ("SVG with PNG fallback", dict(img="ring.png", sq=1, blip=f'<a:extLst><a:ext uri="{{96DAC541-7B7A-43D3-8B79-37D633B846F1}}"><asvg:svgBlip xmlns:asvg="http://schemas.microsoft.com/office/drawing/2016/SVG/main" r:embed="{s.img("ring.svg")}"/></a:ext></a:extLst>')), ("Marked as decorative", dict(nv=DECO))]
for x, y, (t, k) in grid(PICS, 4, 40, 92, 224, 136):
    k = dict(k)
    w = 104 if k.pop("sq", 0) else 174
    h = 104
    if k.pop("small", 0):
        w, h, y = 120, 72, y + 16
    s.pic(x + (200 - w) / 2, y, w, h, name=t, descr="" if "nv" in k else f"{t}: generated test picture", **k)
    label(s, x, y + (112 if h == 104 else 96), 200, t, 9)
s = Slide("11 Picture effects", "brightness and contrast, greyscale, duotone, black and white, transparency, colour change, frame and shadow, soft edge, reflection, perspective, bevel")
FXP = [("Brightness, contrast", dict(blip='<a:lum bright="20000" contrast="-30000"/>')), ("Greyscale", dict(blip="<a:grayscl/>")), ("Duotone", dict(blip=f'<a:duotone>{clr("accent1+shade=45000")}{clr("accent6+tint=40000")}</a:duotone>')),
       ("Black and white 50 %", dict(blip='<a:biLevel thresh="50000"/>')), ("Transparency 50 %", dict(blip='<a:alphaModFix amt="50000"/>')), ("Colour change: sun clear", dict(blip=f'<a:clrChange><a:clrFrom>{clr("FAD65A")}</a:clrFrom><a:clrTo>{clr("FAD65A+alpha=0")}</a:clrTo></a:clrChange>')),
       ("Two effects", dict(blip='<a:grayscl/><a:lum bright="30000"/>')), ("Shadow and frame", dict(more=ln("FFFFFF", 5) + f'<a:effectLst><a:outerShdw blurRad="63500" dist="38100" dir="2700000" algn="tl" rotWithShape="0">{clr("000000+alpha=50000")}</a:outerShdw></a:effectLst>')),
       ("Soft edge", dict(more='<a:effectLst><a:softEdge rad="127000"/></a:effectLst>')), ("Reflection", dict(more='<a:effectLst><a:reflection blurRad="6350" stA="50000" endPos="30000" dir="5400000" sy="-100000" algn="bl" rotWithShape="0"/></a:effectLst>')),
       ("Perspective", dict(more='<a:scene3d><a:camera prst="perspectiveContrastingRightFacing"/><a:lightRig rig="threePt" dir="t"/></a:scene3d>')), ("Bevel", dict(g="roundRect", more='<a:scene3d><a:camera prst="orthographicFront"/><a:lightRig rig="threePt" dir="t"/></a:scene3d><a:sp3d><a:bevelT w="101600" h="63500"/></a:sp3d>'))]
for x, y, (t, k) in grid(FXP, 4, 40, 92, 224, 136):
    s.pic(x + 13, y, 174, 104, name=t, descr=f"{t}: generated test picture", **k)
    label(s, x, y + 112, 200, t, 9)

# 12
section("12 Shapes")
SHAPES = """rect roundRect round1Rect round2SameRect round2DiagRect snip1Rect snip2SameRect snip2DiagRect snipRoundRect ellipse triangle rtTriangle diamond parallelogram trapezoid nonIsoscelesTrapezoid pentagon hexagon heptagon octagon decagon dodecagon
star4 star5 star6 star7 star8 star10 star12 star16 star24 star32 teardrop homePlate chevron pieWedge pie blockArc donut noSmoking plaque frame halfFrame corner diagStripe plus cube can bevel foldedCorner smileyFace heart lightningBolt sun moon cloud arc chord
bracketPair bracePair leftBracket rightBracket leftBrace rightBrace line lineInv
rightArrow leftArrow upArrow downArrow leftRightArrow upDownArrow quadArrow leftUpArrow leftRightUpArrow bentArrow bentUpArrow uturnArrow circularArrow leftCircularArrow leftRightCircularArrow curvedRightArrow curvedLeftArrow curvedUpArrow curvedDownArrow swooshArrow stripedRightArrow notchedRightArrow
rightArrowCallout leftArrowCallout upArrowCallout downArrowCallout leftRightArrowCallout upDownArrowCallout quadArrowCallout wedgeRectCallout wedgeRoundRectCallout wedgeEllipseCallout cloudCallout borderCallout1 borderCallout2 borderCallout3 accentCallout1 accentCallout2 accentCallout3 callout1 callout2 callout3 accentBorderCallout1 accentBorderCallout2 accentBorderCallout3
ribbon ribbon2 ellipseRibbon ellipseRibbon2 leftRightRibbon verticalScroll horizontalScroll wave doubleWave
flowChartProcess flowChartDecision flowChartInputOutput flowChartPredefinedProcess flowChartInternalStorage flowChartDocument flowChartMultidocument flowChartTerminator flowChartPreparation flowChartManualInput flowChartManualOperation flowChartConnector flowChartPunchedCard flowChartPunchedTape flowChartSummingJunction flowChartOr flowChartCollate flowChartSort flowChartExtract flowChartMerge flowChartOfflineStorage flowChartOnlineStorage flowChartMagneticTape flowChartMagneticDisk flowChartMagneticDrum flowChartDisplay flowChartDelay flowChartAlternateProcess flowChartOffpageConnector
actionButtonBlank actionButtonHome actionButtonHelp actionButtonInformation actionButtonForwardNext actionButtonBackPrevious actionButtonEnd actionButtonBeginning actionButtonReturn actionButtonDocument actionButtonSound actionButtonMovie
irregularSeal1 irregularSeal2 gear6 gear9 funnel mathPlus mathMinus mathMultiply mathDivide mathEqual mathNotEqual cornerTabs squareTabs plaqueTabs chartX chartStar chartPlus""".split()
STYLE = '<p:style><a:lnRef idx="1"><a:schemeClr val="accent%d"/></a:lnRef><a:fillRef idx="%d"><a:schemeClr val="accent%d"/></a:fillRef><a:effectRef idx="%d"><a:schemeClr val="accent%d"/></a:effectRef><a:fontRef idx="minor"><a:schemeClr val="lt1"/></a:fontRef></p:style>'
for n in range(3):
    s = Slide(f"12 Preset shapes, part {n + 1} of 3", "preset geometries with default adjust values, colours from the shape style (lnRef, fillRef, effectRef, fontRef)")
    for x, y, g in grid(SHAPES[n * 66:n * 66 + 66], 11, 40, 88, 80, 68):
        s.sp(x + 14, y, 52, 42, g=g, style=STYLE % ((1 + n, 2, 1 + n, 0, 1 + n)), name=g)
        label(s, x, y + 46, 80, g.replace("flowChart", "flow").replace("actionButton", "action"), 6)
s = Slide("12 Adjust values", "the same preset with different adjust values, rotated and flipped shapes with text")
for x, y, (g, xf) in grid([("roundRect|adj=0", ""), ("roundRect|adj=16667", ""), ("roundRect|adj=50000", ""), ("rightArrow|adj1=20000|adj2=100000", ""), ("rightArrow|adj1=80000|adj2=20000", ""), ("star5|adj=10000|hf=105146|vf=110557", ""), ("star5|adj=35000|hf=105146|vf=110557", ""), ("blockArc|adj1=0|adj2=16200000|adj3=10000", ""),
                          ("pie|adj1=2700000|adj2=18900000", ""), ("wedgeRectCallout|adj1=60000|adj2=-90000", ""), ("trapezoid|adj=45000", ""), ("gear6|adj1=25000|adj2=6000", ""), ("homePlate|adj=30000", 'flipH="1"'), ("homePlate|adj=30000", 'rot="5400000"'), ("homePlate|adj=30000", 'rot="10800000" flipV="1"'), ("homePlate|adj=30000", 'rot="2700000" flipH="1"')], 4, 60, 110, 215, 100):
    s.sp(x, y, 130, 56, "Text", g, style=STYLE % (1, 1, 1, 0, 1), xf=xf, algn="ctr", body='anchor="ctr"', name=g.split("|")[0])
s = Slide("12 Custom geometry", "paths with lines, arcs, cubic and quadratic curves, guides, adjust handles, connection sites, text rectangle, several paths with own fill modes")
cg = lambda paths, gd="", av="", ah="", cx="", rect='l="l" t="t" r="r" b="b"': f'<a:custGeom><a:avLst>{av}</a:avLst><a:gdLst>{gd}</a:gdLst><a:ahLst>{ah}</a:ahLst><a:cxnLst>{cx}</a:cxnLst><a:rect {rect}/><a:pathLst>{paths}</a:pathLst></a:custGeom>'
pp = lambda x, y: f'<a:pt x="{x}" y="{y}"/>'
mv, li = lambda x, y: f"<a:moveTo>{pp(x, y)}</a:moveTo>", lambda x, y: f"<a:lnTo>{pp(x, y)}</a:lnTo>"
CUST = [("Straight lines", cg(f'<a:path w="100" h="100">{mv(0, 100)}{li(20, 20)}{li(50, 60)}{li(80, 0)}{li(100, 100)}<a:close/></a:path>')),
        ("Cubic curves", cg(f'<a:path w="100" h="100">{mv(0, 50)}<a:cubicBezTo>{pp(20, -30)}{pp(80, 130)}{pp(100, 50)}</a:cubicBezTo>{li(100, 100)}{li(0, 100)}<a:close/></a:path>')),
        ("Quadratic curves", cg(f'<a:path w="100" h="100">{mv(0, 100)}<a:quadBezTo>{pp(50, -80)}{pp(100, 100)}</a:quadBezTo><a:close/></a:path>')),
        ("Arcs", cg(f'<a:path w="100" h="100">{mv(0, 50)}<a:arcTo wR="50" hR="50" stAng="10800000" swAng="10800000"/><a:arcTo wR="25" hR="25" stAng="0" swAng="10800000"/><a:arcTo wR="25" hR="25" stAng="0" swAng="-10800000"/><a:close/></a:path>')),
        ("Guides, handle, connection sites", cg(f'<a:path>{mv("l", "vc")}{li("x1", "t")}{li("r", "vc")}{li("x1", "b")}<a:close/></a:path>', '<a:gd name="x1" fmla="*/ w adj 100000"/>', '<a:gd name="adj" fmla="val 30000"/>',
         f'<a:ahXY gdRefX="adj" minX="0" maxX="100000">{pp("x1", "t").replace("a:pt", "a:pos")}</a:ahXY>', f'<a:cxn ang="cd2">{pp("l", "vc").replace("a:pt", "a:pos")}</a:cxn><a:cxn ang="0">{pp("r", "vc").replace("a:pt", "a:pos")}</a:cxn>', 'l="x1" t="t" r="r" b="b"')),
        ("Several paths", cg(f'<a:path w="100" h="100" stroke="0">{mv(0, 0)}{li(100, 0)}{li(100, 100)}{li(0, 100)}<a:close/></a:path><a:path w="100" h="100" fill="darkenLess">{mv(10, 10)}{li(50, 10)}{li(50, 90)}{li(10, 90)}<a:close/></a:path><a:path w="100" h="100" fill="lighten">{mv(60, 10)}{li(90, 10)}{li(90, 90)}{li(60, 90)}<a:close/></a:path><a:path w="100" h="100" fill="none">{mv(0, 0)}{li(100, 100)}</a:path>')),
        ("Hole by winding", cg(f'<a:path w="100" h="100">{mv(0, 0)}{li(100, 0)}{li(100, 100)}{li(0, 100)}<a:close/>{mv(30, 30)}{li(30, 70)}{li(70, 70)}{li(70, 30)}<a:close/></a:path>')), ("Open path", cg(f'<a:path w="100" h="100" fill="none">{mv(0, 80)}{li(25, 20)}{li(50, 80)}{li(75, 20)}{li(100, 80)}</a:path>'))]
for x, y, (t, g) in grid(CUST, 4, 50, 110, 225, 190):
    s.sp(x, y, 160, 120, "Text" if "Guides" in t else "", g, solid("accent3"), ln("tx2", 2), name=t)
    label(s, x, y + 134, 160, t, 10)

# 13
section("13 Fills and lines")
s = Slide("13 Fills", "gradients linear, scaled, circle, rect, shape path, mirrored tiles, transparent stops, picture fill stretched with offsets and tiled, no fill, theme fill, group fill")
G3 = [(0, "accent1"), (50000, "FFFFFF"), (100000, "accent2")]
pth = lambda k, l=50000, t=50000: f'<a:path path="{k}"><a:fillToRect l="{l}" t="{t}" r="{100000 - l}" b="{100000 - t}"/></a:path>'
bl = lambda tail, blip="": f'<a:blipFill dpi="0" rotWithShape="1"><a:blip r:embed="%s">{blip}</a:blip><a:srcRect/>{tail}</a:blipFill>'
FILLS = [("Linear 0", grad(G3, '<a:lin ang="0" scaled="0"/>')), ("Linear 45, scaled", grad(G3, '<a:lin ang="2700000" scaled="1"/>')), ("Circle", grad(G3, pth("circle"))), ("Circle, corner", grad(G3, pth("circle", 0, 0))), ("Rectangle", grad(G3, pth("rect"))), ("Shape path", grad(G3, pth("shape"))),
         ("Five stops", grad([(0, "accent1"), (25000, "accent2"), (25000, "accent3"), (70000, "accent4"), (100000, "accent5")], '<a:lin ang="0" scaled="0"/>')), ("Transparent stop", grad([(0, "accent1"), (100000, "accent1+alpha=0")])), ("Mirrored tile", grad([(0, "accent1"), (100000, "accent6")], '<a:lin ang="0" scaled="0"/><a:tileRect r="-50000"/>', 'flip="x" rotWithShape="1"')),
         ("Picture stretched", bl("<a:stretch><a:fillRect/></a:stretch>") % s.img("scene.png")), ("Picture with offsets", bl('<a:stretch><a:fillRect l="10000" t="10000" r="10000" b="10000"/></a:stretch>') % s.img("scene.png")), ("Picture tiled", bl('<a:tile tx="0" ty="0" sx="100000" sy="100000" flip="none" algn="tl"/>') % s.img("tile.png")),
         ("Tiled, transparent", bl('<a:tile tx="63500" ty="0" sx="50000" sy="150000" flip="x" algn="ctr"/>', '<a:alphaModFix amt="40000"/>') % s.img("tile.png")), ("No fill", NOFILL), ("Solid, 50 % alpha", solid("accent4+alpha=50000"))]
for x, y, (t, f) in grid(FILLS, 5, 40, 92, 178, 104):
    s.sp(x, y, 160, 76, fill=f, line=ln("tx1", .75), name=t, g="roundRect" if "Shape" not in t else "star5")
    label(s, x, y + 80, 160, t, 9)
s.group(40, 410, 338, 60, (0, 0, 338, 60), lambda: [s.sp(x, 0, 160, 60, fill="<a:grpFill/>", g="ellipse", line=ln("tx1", .75), name="Group fill") for x in (0, 178)], "Group with a gradient fill", fill=grad(G3, '<a:lin ang="0" scaled="0"/>'))
label(s, 40, 474, 338, "One gradient over a group (grpFill)", 9)
s.sp(396, 410, 160, 60, style=STYLE % (2, 3, 2, 3, 2), name="Theme fill"), label(s, 396, 474, 160, "Third theme fill and effect", 9)
PATTS = """pct5 pct10 pct20 pct25 pct30 pct40 pct50 pct60 pct70 pct75 pct80 pct90 horz vert ltHorz ltVert dkHorz dkVert narHorz narVert dashHorz dashVert cross dnDiag upDiag ltDnDiag ltUpDiag dkDnDiag dkUpDiag wdDnDiag wdUpDiag dashDnDiag dashUpDiag diagCross
smCheck lgCheck smGrid lgGrid dotGrid smConfetti lgConfetti horzBrick diagBrick solidDmnd openDmnd dotDmnd plaid sphere weave divot shingle wave trellis zigZag""".split()
s = Slide("13 Pattern fills", f"all {len(PATTS)} pattern presets")
for x, y, t in grid(PATTS, 11, 40, 92, 80, 78):
    s.sp(x, y, 70, 50, fill=patt(t, "tx2", "bg2"), line=ln("tx1", .5), name=t)
    label(s, x, y + 53, 70, t, 7)
s = Slide("13 Colours", "colour kinds: RGB, theme, preset, system, HSL, percent RGB, and transforms: tint, shade, lumMod, satMod, hueOff, alpha, comp, inv, gray, gamma")
raw = lambda x: f"<a:solidFill>{x}</a:solidFill>"
COL = [("srgbClr", solid("2F6DB5")), ("schemeClr", solid("accent2")), ("prstClr", raw('<a:prstClr val="cornflowerBlue"/>')), ("sysClr", raw('<a:sysClr val="highlight" lastClr="3399FF"/>')), ("hslClr", raw('<a:hslClr hue="7200000" sat="60000" lum="45000"/>')), ("scrgbClr", raw('<a:scrgbClr r="80000" g="20000" b="10000"/>'))] + [
    (t, solid("accent1+" + t)) for t in ("tint=40000", "shade=50000", "lumMod=50000", "lumMod=40000+lumOff=60000", "satMod=30000", "satMod=200000", "hueOff=7200000", "hueMod=50000", "alpha=30000", "comp", "inv", "gray", "gamma", "invGamma", "red=100000", "green=0", "blueOff=-30000", "lum=80000")]
for x, y, (t, f) in grid(COL, 6, 40, 92, 148, 98):
    s.sp(x, y, 130, 64, fill=f, name=t), label(s, x, y + 68, 130, t.replace("=", " "), 8)
s = Slide("13 Lines", "widths, 11 preset dashes, own dash, caps, joins, compound lines, arrow heads in three sizes, gradient and pattern lines, pen alignment inset")
for i, d in enumerate("solid dot dash lgDash dashDot lgDashDot lgDashDotDot sysDash sysDot sysDashDot sysDashDotDot".split()):
    s.cxn(40, 104 + 20 * i, 180, 0, "line", line=ln("accent1", 2.5, f'<a:prstDash val="{d}"/>')), label(s, 228, 98 + 20 * i, 80, d, 8, "l")
s.cxn(40, 330, 180, 0, "line", line=ln("accent1", 3, '<a:custDash><a:ds d="600000" sp="200000"/><a:ds d="100000" sp="200000"/></a:custDash>')), label(s, 228, 324, 80, "custDash", 8, "l")
for i, w in enumerate((0, .25, .75, 1.5, 3, 6)):
    s.cxn(40, 354 + 18 * i, 180, 0, "line", line=ln("tx1", w)), label(s, 228, 348 + 18 * i, 80, f"{w} pt", 8, "l")
for i, h in enumerate("triangle stealth diamond oval arrow none".split()):
    for j, z in enumerate(("sm", "med", "lg")):
        s.cxn(330 + 100 * j, 104 + 24 * i, 80, 0, line=ln("accent4", 2.5, f'<a:headEnd type="{"oval" if h == "none" else "none"}"/><a:tailEnd type="{h}" w="{z}" len="{z}"/>'))
    label(s, 630, 98 + 24 * i, 70, h, 8, "l")
for i, c in enumerate("sng dbl thickThin thinThick tri".split()):
    s.cxn(710, 106 + 24 * i, 130, 0, "line", line=ln("accent3", 8, attrs=f'cmpd="{c}"')), label(s, 850, 100 + 24 * i, 80, c, 8, "l")
for i, (c, j) in enumerate((("flat", '<a:miter lim="800000"/>'), ("sq", "<a:bevel/>"), ("rnd", "<a:round/>"))):
    s.sp(340 + 120 * i, 280, 80, 70, g="triangle", fill=NOFILL, line=ln("accent5", 10, j, f'cap="{c}"'), name=f"cap {c}"), label(s, 330 + 120 * i, 362, 100, ["flat, miter", "square, bevel", "round, round"][i], 8)
for i, (t, x_) in enumerate((("gradient line", f'<a:ln w="{E(8)}">{grad(G3, "<a:lin ang=" + chr(34) + "0" + chr(34) + " scaled=" + chr(34) + "0" + chr(34) + "/>")}</a:ln>'), ("pattern line", f'<a:ln w="{E(8)}">{patt("dkUpDiag", "accent2")}</a:ln>'), ("inset pen", ln("accent1", 8, attrs='algn="in"')), ("no line", ln(None)))):
    s.sp(340 + 140 * i, 400, 110, 60, fill=solid("bg2"), line=x_, name=t), label(s, 340 + 140 * i, 468, 110, t, 8)

# 14
section("14 Effects")
ef = lambda x: f"<a:effectLst>{x}</a:effectLst>"
SH = clr("000000+alpha=50000")
s = Slide("14 Effects", "outer, inner, preset and perspective shadows, glow, soft edge, reflection, blur, fill overlay, several effects together")
EFF = [("Outer shadow", ef(f'<a:outerShdw blurRad="63500" dist="63500" dir="2700000" algn="tl" rotWithShape="0">{SH}</a:outerShdw>')), ("Hard shadow", ef(f'<a:outerShdw dist="76200" dir="0" algn="l">{clr("accent2")}</a:outerShdw>')), ("Perspective shadow", ef(f'<a:outerShdw blurRad="76200" dir="18900000" sy="23000" kx="-1200000" algn="bl" rotWithShape="0">{SH}</a:outerShdw>')),
       ("Scaled shadow", ef(f'<a:outerShdw blurRad="63500" sx="110000" sy="110000" algn="ctr" rotWithShape="0">{SH}</a:outerShdw>')), ("Inner shadow", ef(f'<a:innerShdw blurRad="63500" dist="63500" dir="13500000">{SH}</a:innerShdw>')), ("Preset shadow", ef(f'<a:prstShdw prst="shdw13" dist="53882" dir="13500000">{SH}</a:prstShdw>')),
       ("Glow", ef(f'<a:glow rad="139700">{clr("accent6+alpha=50000")}</a:glow>')), ("Soft edge", ef('<a:softEdge rad="112500"/>')), ("Reflection", ef('<a:reflection blurRad="6350" stA="50000" endA="300" endPos="55000" dir="5400000" sy="-100000" algn="bl" rotWithShape="0"/>')),
       ("Blur", ef('<a:blur rad="63500" grow="1"/>')), ("Fill overlay", ef(f'<a:fillOverlay blend="mult">{solid("accent6")}</a:fillOverlay>')), ("Glow, shadow, reflection", ef(f'<a:glow rad="63500">{clr("accent4+alpha=40000")}</a:glow><a:outerShdw blurRad="50800" dist="50800" dir="5400000" algn="t">{SH}</a:outerShdw><a:reflection stA="40000" endPos="30000" dist="50800" dir="5400000" sy="-100000" algn="bl"/>'))]
for x, y, (t, e) in grid(EFF, 4, 60, 104, 220, 132):
    s.sp(x, y, 150, 66, "Text", "roundRect", solid("accent1"), eff=e, algn="ctr", body='anchor="ctr"', name=t), label(s, x, y + 104, 150, t, 9)
s = Slide("14 3D", "bevels top and bottom, extrusion, contour, materials, camera presets and rotation, light rigs, 3D text")
D3 = lambda cam, sp, rig="threePt", rot="": f'<a:scene3d><a:camera prst="{cam}">{rot}</a:camera><a:lightRig rig="{rig}" dir="t"/></a:scene3d><a:sp3d{sp}'
THREE = [("Bevel circle", D3("orthographicFront", '><a:bevelT w="127000" h="63500" prst="circle"/></a:sp3d>')), ("Bevel art deco, metal", D3("orthographicFront", ' prstMaterial="metal"><a:bevelT w="127000" h="63500" prst="artDeco"/></a:sp3d>', "balanced")), ("Extrusion, isometric", D3("isometricTopUp", f' extrusionH="381000" prstMaterial="matte"><a:extrusionClr>{clr("accent2")}</a:extrusionClr></a:sp3d>')),
         ("Perspective, rotated", D3("perspectiveFront", ' extrusionH="254000"/>', "soft", '<a:rot lat="1200000" lon="2400000" rev="300000"/>')), ("Contour, clear", D3("obliqueBottomRight", f' extrusionH="127000" contourW="25400" prstMaterial="translucentPowder"><a:contourClr>{clr("accent4")}</a:contourClr></a:sp3d>')), ("Both bevels, plastic", D3("perspectiveRelaxedModerately", ' z="63500" extrusionH="190500" prstMaterial="plastic"><a:bevelT prst="slope"/><a:bevelB prst="hardEdge"/></a:sp3d>', "harsh"))]
for x, y, (t, e) in grid(THREE, 3, 80, 110, 290, 130):
    s.sp(x, y, 170, 74, fill=solid("accent1"), eff=e, name=t), label(s, x, y + 100, 170, t, 9)
s.tb(80, 380, 800, 90, para(run("3D text", 54, solid("accent2"), b=1), 'algn="ctr"'), body='wrap="square"', bodyin='<a:scene3d><a:camera prst="orthographicFront"/><a:lightRig rig="soft" dir="t"/></a:scene3d><a:sp3d extrusionH="57150" prstMaterial="softEdge"><a:bevelT w="38100" h="25400"/></a:sp3d>')

# 15
section("15 Connectors and groups")
s = Slide("15 Connectors", "straight, elbow and curved connectors glued to connection sites, adjust values, flipped and rotated connectors, unglued line")
bx = lambda x, y, t, g="roundRect": s.sp(x, y, 120, 50, t, g, style=STYLE % (1, 1, 1, 0, 1), algn="ctr", body='anchor="ctr"')
a, b, c, d, e = bx(60, 120, "A"), bx(320, 120, "B"), bx(320, 280, "C"), bx(60, 400, "D"), bx(640, 200, "E, ellipse", "ellipse")
arr = ln("tx1", 1.5, '<a:tailEnd type="triangle"/>')
s.cxn(180, 145, 140, 0, "straightConnector1", (a, 3), (b, 1), arr, name="A to B"), s.cxn(380, 170, 1, 110, "straightConnector1", (b, 2), (c, 0), arr, name="B to C")
s.cxn(180, 305, 140, 120, "bentConnector3|adj1=50000", (d, 3), (c, 1), arr, 'flipV="1"', "D to C, elbow"), s.cxn(440, 145, 200, 80, "curvedConnector3|adj1=30000", (b, 3), (e, 2), arr, name="B to E, curved")
s.cxn(440, 250, 260, 55, "bentConnector2", (c, 3), (e, 4), arr, 'flipV="1"', "C to E, one bend"), s.cxn(5, 285, 230, 0, "straightConnector1", (a, 2), (d, 0), arr, 'rot="5400000"', "A to D, rotated")
s.cxn(560, 400, 200, 60, "curvedConnector4|adj1=30000|adj2=140000", line=ln("accent2", 2, '<a:headEnd type="oval"/><a:tailEnd type="stealth"/>'), name="Not glued"), s.cxn(800, 400, 100, 60, "bentConnector5", line=ln("accent4", 2), name="Not glued, five parts")
s = Slide("15 Groups", "group with scaled children, nested groups, rotated and flipped group, group effect, picture and connector in a group")
trio = lambda: [s.sp(0, 0, 100, 60, "One", "rect", solid("accent1"), algn="ctr"), s.sp(120, 30, 100, 60, "Two", "ellipse", solid("accent2"), algn="ctr"), s.sp(60, 80, 100, 40, "Three", "roundRect", solid("accent3"), algn="ctr")]
U = (0, 0, 220, 120)
s.group(40, 110, 220, 120, U, trio, "Same size"), label(s, 40, 240, 220, "Not scaled", 9)
s.group(290, 110, 330, 90, U, trio, "Scaled"), label(s, 290, 240, 330, "Scaled 150 % by 75 %, text keeps its size", 9)
s.group(670, 110, 220, 120, U, trio, "Turned", 'rot="900000" flipH="1"'), label(s, 670, 250, 220, "Rotated and flipped", 9)
s.group(40, 280, 440, 180, (0, 0, 440, 180), lambda: [s.sp(0, 0, 440, 180, fill=NOFILL, line=ln("808080", 1, '<a:prstDash val="dash"/>'), name="Frame"), s.group(20, 20, 180, 140, U, trio, "Inner group"),
        s.group(230, 20, 190, 140, (0, 0, 240, 240), lambda: [s.pic(0, 0, 200, 120, descr="Generated landscape"), s.group(20, 130, 200, 100, U, trio, "Innermost group"), s.cxn(10, 125, 220, 0, "line")], "Second inner group", 'rot="-300000"')], "Nested groups")
label(s, 40, 466, 440, "Three levels, inner groups scaled and rotated", 9)
s.group(560, 300, 300, 140, U, trio, "Shadow", eff=ef(f'<a:outerShdw blurRad="50800" dist="76200" dir="2700000" algn="tl" rotWithShape="0">{SH}</a:outerShdw>')), label(s, 560, 460, 300, "One shadow for the whole group", 9)

# 16
section("16 Equations")
s = Slide("16 Equations", "Office Math in a14:m with a text fallback: fraction, radical, n-ary, matrix, accents, limits, delimiters, equation array, inline formula")
MR = '<a:rPr lang="en-GB" sz="1800" i="1"><a:latin typeface="Cambria Math"/></a:rPr>'
mr = lambda t: f"<m:r>{MR}<m:t>{escape(t)}</m:t></m:r>"
ME = lambda tag, t: f"<m:{tag}>{t if t.startswith('<') else mr(t) if t else ''}</m:{tag}>"
frac = lambda a, b, t="bar": f'<m:f><m:fPr><m:type m:val="{t}"/></m:fPr>{ME("num", a)}{ME("den", b)}</m:f>'
sup, sub = lambda a, b: f"<m:sSup>{ME('e', a)}{ME('sup', b)}</m:sSup>", lambda a, b: f"<m:sSub>{ME('e', a)}{ME('sub', b)}</m:sSub>"
rad = lambda e, d="": f'<m:rad><m:radPr><m:degHide m:val="{0 if d else 1}"/></m:radPr>{ME("deg", d)}{ME("e", e)}</m:rad>'
nary = lambda c, a, b, e, loc: f'<m:nary><m:naryPr><m:chr m:val="{c}"/><m:limLoc m:val="{loc}"/></m:naryPr>{ME("sub", a)}{ME("sup", b)}{ME("e", e)}</m:nary>'
dlm = lambda e, a="(", b=")": f'<m:d><m:dPr><m:begChr m:val="{a}"/><m:endChr m:val="{b}"/></m:dPr>{ME("e", e)}</m:d>'
mat = lambda rows: "<m:m>" + "".join("<m:mr>" + "".join(ME("e", c) for c in r) + "</m:mr>" for r in rows) + "</m:m>"
EQ = [("Fraction and root", mr("x=") + frac(mr("-b±") + rad(sup("b", "2") + mr("-4ac")), "2a"), "x = (-b ± √(b² - 4ac)) / 2a"), ("Sum", nary("∑", "k=1", "n", sup("k", "2"), "undOvr") + mr("=") + frac("n(n+1)(2n+1)", "6"), "∑ k² = n(n+1)(2n+1)/6"),
      ("Integral", nary("∫", "0", "∞", sup("e", "-x") + mr("dx"), "subSup") + mr("=1"), "∫ e^-x dx = 1"), ("Matrix", mr("A=") + dlm(mat([["1", "0", "2"], ["0", "3", "1"]]), "[", "]"), "A = [1 0 2; 0 3 1]"),
      ("Accents, bar, group", f'<m:acc><m:accPr><m:chr m:val="⃗"/></m:accPr>{ME("e", "v")}</m:acc>' + mr("+") + f'<m:bar><m:barPr><m:pos m:val="top"/></m:barPr>{ME("e", "xy")}</m:bar>' + mr("+") + f'<m:groupChr><m:groupChrPr><m:chr m:val="⏟"/></m:groupChrPr>{ME("e", "a+b")}</m:groupChr>', "v + xy + a+b"),
      ("Limit and function", f'<m:func>{ME("fName", "<m:limLow>" + ME("e", "lim") + ME("lim", "x→0") + "</m:limLow>")}{ME("e", frac("sin x", "x"))}</m:func>' + mr("=1"), "lim sin x / x = 1"),
      ("Cases", mr("f(x)=") + f'<m:d><m:dPr><m:begChr m:val="{{"/><m:endChr m:val=""/></m:dPr><m:e><m:eqArr>{ME("e", "x,  x≥0")}{ME("e", "-x,  x<0")}</m:eqArr></m:e></m:d>', "f(x) = |x|"), ("Scripts, cube root", f'<m:sSubSup>{ME("e", "a")}{ME("sub", "i")}{ME("sup", "2")}</m:sSubSup>' + mr("+") + f'<m:sPre>{ME("sub", "2")}{ME("sup", "4")}{ME("e", "He")}</m:sPre>' + mr("+") + rad("x", "3") + mr("+") + frac("a", "b", "skw"), "a² + ⁴He + ³√x + a/b")]
for x, y, (t, m, fb) in grid(EQ, 2, 40, 92, 450, 84):
    label(s, x, y, 200, t, 9, "l")
    mk_ = lambda body: s.sp(x, y + 14, 420, 62, body, sz=18, tb=True, fill=NOFILL, name="Equation: " + t, body='wrap="square" anchor="ctr"', emit=False)
    ch_ = mk_(f'<a:p><a14:m><m:oMathPara xmlns:m="{M}"><m:oMathParaPr><m:jc m:val="left"/></m:oMathParaPr><m:oMath>{m}</m:oMath></m:oMathPara></a14:m></a:p>')
    s.id -= 1
    s.add(alt(ch_, mk_(fb), "a14", {"a14": A14}))
ch_ = s.tb(40, 440, 880, 36, f'<a:p>{run("Inline formula ", 16)}<a14:m><m:oMath xmlns:m="{M}">{sub("E", "0")}{mr("=m")}{sup("c", "2")}</m:oMath></a14:m>{run(" in a line of text.", 16)}</a:p>', emit=False, name="Inline equation")
s.id -= 1
s.add(alt(ch_, s.tb(40, 440, 880, 36, "Inline formula E = mc² in a line of text.", 16, emit=False, name="Inline equation"), "a14", {"a14": A14}))

# 17
section("17 Links and actions")
s = Slide("17 Links and actions", "web and mail links on text with tooltip and own colour, link on a shape and a picture, next, previous, first, last, end show, jump to slide, custom show, hover action, click sound")
S_LINK = s
link = lambda rid, act="", tip="", inner="", tag="hlinkClick": f'<a:{tag} r:id="{rid}"{" action=" + chr(34) + act + chr(34) if act else ""}{" tooltip=" + chr(34) + tip + chr(34) if tip else ""}{">" + inner + "</a:" + tag + ">" if inner else "/>"}'
web = s.rel("hyperlink", "https://example.org/kitchen-sink", True)
CLRX = '<a:extLst><a:ext uri="{A12FA001-AC4F-418D-AE19-62706E023703}"><ahyp:hlinkClr xmlns:ahyp="http://schemas.microsoft.com/office/drawing/2018/hyperlinkcolor" val="tx"/></a:ext></a:extLst>'
s.tb(40, 92, 880, 90, para(run("Web link with tooltip", 16, link(web, "", "Opens example.org"))) + para(run("Mail link", 16, link(s.rel("hyperlink", "mailto:alice@example.org?subject=Kitchen%20sink", True)))) + para(run("Web link that keeps the text colour", 16, solid("accent4") + link(web, "", "", CLRX))))
s.pic(760, 92, 140, 84, descr="Generated landscape, links to example.org", nv=link(web))
JUMP = "ppaction://hlinkshowjump?jump="
BTN = [("actionButtonBackPrevious", "Previous", JUMP + "previousslide"), ("actionButtonForwardNext", "Next", JUMP + "nextslide"), ("actionButtonBeginning", "First", JUMP + "firstslide"), ("actionButtonEnd", "Last", JUMP + "lastslide"), ("actionButtonReturn", "Last viewed", JUMP + "lastslideviewed"), ("actionButtonBlank", "End show", JUMP + "endshow"),
       ("actionButtonHome", "Jump to slide 2", "slide"), ("actionButtonInformation", "Custom show, then return", "ppaction://customshow?id=0&amp;return=true"), ("actionButtonSound", "Click sound", "sound"), ("actionButtonHelp", "Next on hover", "hover")]
for x, y, (g, t, act) in grid(BTN, 5, 50, 210, 176, 130):
    h = {"slide": lambda: link(s.rel("slide", S_TOC.part), "ppaction://hlinksldjump"), "sound": lambda: link("", "ppaction://noaction", "", f'<a:snd r:embed="{s.rel("audio", MEDIA["tone.wav"])}" name="tone.wav"/>'),
         "hover": lambda: link("", JUMP + "nextslide", tag="hlinkHover")}.get(act, lambda: link("", act))()
    s.sp(x, y, 90, 70, g=g, style=STYLE % (1, 1, 1, 0, 1), nv=h, name=t), label(s, x - 30, y + 78, 150, t, 9)

# 18
section("18 Transitions")
s = Slide("18 Transitions", "most slides have another transition, its name is at the end of the grey line; this one also has a sound and advances after 20 seconds")
own_ = s.trans  # goes to the next slide instead
s.trans = f'<p:transition spd="slow" advClick="1" advTm="20000"><p:push dir="r"/><p:sndAc><p:stSnd><p:snd r:embed="{s.rel("audio", MEDIA["tone.wav"])}" name="tone.wav"/></p:stSnd></p:sndAc></p:transition>'
s.x[1] = s.x[1].replace(escape(s.tname), "push")
TRANS = itertools.chain([(s.tname, own_)], TRANS)
s.tb(40, 100, 880, 200, f"{len(CLASSIC)} classic transitions: " + ", ".join(n for n, _ in CLASSIC) + f"\n{len(NEW14)} from 2010 with fallback fade: " + ", ".join(n for n, _ in NEW14) + "\nMorph and from 2013 with fallback fade: " + ", ".join(NEW15), 14)

# 19
section("19 Animations")
fxbox = lambda x, y, t, c="accent1", w=130, h=50: s.sp(x, y, w, h, t, "roundRect", solid(c), algn="ctr", body='anchor="ctr"', name=t)
s = Slide("19 Entrance, emphasis, exit", "appear, fly in, fade, wipe, wheel, zoom, spin, grow, fill colour, fade out, fly out; on click, with previous, after previous, delay, repeat")
T = Timing()
B_ = {n: fxbox(x, y, n, c) for (x, y, (n, c)) in grid([(n, "accent1") for n in ("appear", "fly in", "fade", "wipe", "wheel", "zoom")] + [(n, "accent3") for n in ("spin", "grow", "fill colour")] + [("fade out", "accent4"), ("fly out", "accent4")], 6, 40, 110, 148, 100)}
T.click("appear", B_["appear"], "clickEffect")
T.main.append(T.step([(0, T.effect("fly in", B_["fly in"], "clickEffect") + T.effect("fade", B_["fade"], "withEffect", delay=250)), (750, T.effect("wipe", B_["wipe"], "afterEffect"))]))
T.click("wheel", B_["wheel"], "clickEffect"), T.click("zoom", B_["zoom"], "clickEffect"), T.click("spin", B_["spin"], "clickEffect", rep=' repeatCount="2000"')
T.main.append(T.step([(0, T.effect("grow", B_["grow"], "clickEffect", rep=' autoRev="1"') + T.effect("fill colour", B_["fill colour"], "withEffect"))]))
T.click("fade out", B_["fade out"], "clickEffect"), T.click("fly out", B_["fly out"], "clickEffect")
two = fxbox(40, 360, "In, then out", "accent5")
T.click("fade", two, "clickEffect"), T.click("fly out", two, "clickEffect")
s.timing = T.xml()
s = Slide("19 Motion path, trigger, text", "motion path, start on click of another shape, text by paragraph, text by letter")
T = Timing()
T.click("motion path", fxbox(60, 120, "motion path"), "clickEffect")
trig, tar = fxbox(60, 230, "Click me", "accent2"), fxbox(260, 230, "I appear", "accent3")
txt = s.tb(480, 110, 440, 160, "First paragraph\nSecond paragraph\nThird paragraph", 18)
for i in range(3):
    T.click("wipe", txt, "clickEffect", f'<p:txEl><p:pRg st="{i}" end="{i}"/></p:txEl>', build='build="p"')
T.click("fade", s.tb(480, 300, 440, 40, "This line fades in letter by letter", 18), "clickEffect", iterate="lt", build="")
T.on(trig, T.effect("fade", tar, "clickEffect"))
# the letter effect also needs its build entry
last = s.id
T.main[-1] = T.main[-1].replace(' fill="hold" nodeType="clickEffect"', ' fill="hold" grpId="0" nodeType="clickEffect"')
T.bld.append(f'<p:bldP spid="{last}" grpId="0"/>')
s.timing = T.xml()
s = Slide("19 Chart by series", "chart animation: background first, then one series per click")
T = Timing()
ci = chart(s, 120, 90, 720, 400, "Built by series", d2, f'<c:barChart><c:barDir val="col"/>{grouping("clustered")}' + "".join(d2.one(i, fc(i + 1) + '<c:invertIfNegative val="0"/>') for i in range(3)) + f'<c:gapWidth val="100"/>{IDS}</c:barChart>' + CATVAL)
BG = f'<p:bldGraphic spid="{ci}" grpId="0"><p:bldSub><a:bldChart bld="series"/></p:bldSub></p:bldGraphic>'
for se, ca, stp in [(-3, -3, "gridLegend")] + [(i, -4, "series") for i in range(3)]:
    T.click("wipe", ci, "clickEffect", f'<p:graphicEl><a:chart seriesIdx="{se}" categoryIdx="{ca}" bldStep="{stp}"/></p:graphicEl>', build=BG)
s.timing = T.xml()

# 20
section("20 Sound")
s = Slide("20 Sound", "embedded WAV as media object with play on click, WAV file on a shape click, transition sound on the slide of chapter 18")
snd = s.pic(80, 130, 80, 80, "ring.png", name="tone.wav", descr="Sound: two short tones", nv=link("", "ppaction://media"),
            nvpr=f'<a:audioFile r:link="{s.rel("audio", MEDIA["tone.wav"])}"/><p:extLst><p:ext uri="{{DAA4B4D4-6D71-4841-9C94-3DE7FCFB9230}}"><p14:media xmlns:p14="{P14}" r:embed="{s.rel("http://schemas.microsoft.com/office/2007/relationships/media", MEDIA["tone.wav"])}"/></p:ext></p:extLst>')
s.tb(180, 150, 500, 40, "Click the ring in the slide show to hear two short tones (0.5 s).", 16)
T = Timing()
T.on(snd, T.effect("play", snd, "clickEffect", build=""))
T.media = (f'<p:audio><p:cMediaNode vol="80000"><p:cTn id="@" fill="hold" display="0"><p:stCondLst><p:cond delay="indefinite"/></p:stCondLst><p:endCondLst><p:cond evt="onStopAudio" delay="0"><p:tgtEl><p:sldTgt/></p:tgtEl></p:cond></p:endCondLst></p:cTn>{tgt(snd)}</p:cMediaNode></p:audio>')
s.timing = T.xml()

# 21
section("21 Notes, handout, fields")
s = Slide("21 Fields, footers and speaker notes", "slide number, date and footer placeholders, date fields in 13 formats, fixed date, formatted speaker notes, notes master and handout master", dt=run("15 January 2024, fixed"))
FD = ["15/01/2024", "Monday, 15 January 2024", "15 January 2024", "January 15, 2024", "15-Jan-24", "January 24", "Jan-24", "15/01/2024 10:00", "15/01/2024 10:00:00", "10:00", "10:00:00", "10:00 AM", "10:00:00 AM"]
s.tb(40, 92, 430, 300, "".join(para(run(f"datetime{i + 1}: ", 13) + fld(f"datetime{i + 1}", t, 20 + i, 13)) for i, t in enumerate(FD)))
s.tb(490, 92, 430, 60, para(run("Slide number in text: ", 13) + fld("slidenum", str(len(slides)), 40, 13)) + para("This slide has formatted speaker notes.", sz=13))
s.notes = (para(run("Notes with ") + run("bold", b=1) + run(", ") + run("italic", i=1) + run(" and ") + run("coloured", inner=solid("C00000")) + run(" text.")) + "".join(para(t, f'marL="171450" indent="-171450"', ch("•")) for t in ("First point", "Second point")) + para("نص عربي", 'algn="r" rtl="1"') + para("Last paragraph of the notes."))
S_START.notes = para("Welcome. Every slide starts with a grey line that names its features.")
S_CHART.notes = para("The charts have embedded workbooks with the same numbers.")

# 22
section("22 Comments")
s = Slide("22 Comments", "classic comments by two authors with positions, a reply (threading info), a comment with line breaks; a comment on another slide")
s.comments = [(0, 1, 10, 60, "Please check the numbers on this slide.", None), (1, 1, 10, 60, "Checked, they are fine.", (0, 1)), (1, 2, 260, 150, "Second comment at another place.\nWith a line break & special <characters>.", None)]
S_CHART.comments = [(0, 2, 200, 100, "A comment on the chart slide.", None)]
s.tb(40, 100, 700, 40, "Alice Example and Bob Example left three comments here.", 16)

# 23
section("23 Embedded objects and structure")
s = Slide("23 Embedded workbook", "OLE object: embedded xlsx with a preview picture")
book = "ppt/embeddings/Microsoft_Excel_Worksheet_object.xlsx"
pkg.add(book, workbook(DATA[:1] + [[r[0]] + [int(v) for v in r[1:]] for r in DATA[1:]]))
i, c = s.cnv("Embedded workbook", "Preview of an embedded workbook")
prev = s.pic(80, 110, 360, 216, name="Preview", emit=False)
s.add(f'<p:graphicFrame><p:nvGraphicFramePr>{c}<p:cNvGraphicFramePr><a:graphicFrameLocks noChangeAspect="1"/></p:cNvGraphicFramePr><p:nvPr/></p:nvGraphicFramePr>{xfrm(80, 110, 360, 216, tag="p:xfrm")}<a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/presentationml/2006/ole">'
      f'<p:oleObj name="Worksheet" r:id="{s.rel("package", book)}" imgW="{E(360)}" imgH="{E(216)}" progId="Excel.Sheet.12"><p:embed/>{prev}</p:oleObj></a:graphicData></a:graphic></p:graphicFrame>')
s.tb(80, 340, 500, 40, "The preview is a generated picture, not the table itself. A double click opens the workbook.", 12)
s = Slide("23 Alternative text, locks, hidden shape", "alt text with title, decorative shape, hidden shape, lock attributes, custom data tag, guides in the presentation and on the master")
s.sp(60, 110, 200, 100, "Alt text and title", fill=solid("accent1"), algn="ctr", body='anchor="ctr"', descr="A blue rectangle with \"quotes\" & symbols", name="With title")
s.x[-1] = s.x[-1].replace(' descr=', ' title="Title of the shape" descr=', 1)
s.sp(300, 110, 200, 100, fill=solid("accent2"), nv=DECO, name="Decorative")
s.sp(540, 110, 200, 100, "Locked", fill=solid("accent3"), algn="ctr", body='anchor="ctr"', locks='<a:spLocks noMove="1" noResize="1" noRot="1" noTextEdit="1"/>', name="Locked")
i, c = s.cnv("Hidden shape", "", hidden=True)
s.add(f'<p:sp><p:nvSpPr>{c}<p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr>{xfrm(540, 260, 200, 100)}{geom("rect")}{solid("accent4")}</p:spPr></p:sp>')
s.tb(60, 240, 440, 60, "A hidden red rectangle is below the green one.\nThis text box carries a custom data tag.", 13)
pkg.add("ppt/tags/tag1.xml", HEAD + f'<p:tagLst {NS}><p:tag name="KITCHENSINK" val="example value"/></p:tagLst>', PM + "tags+xml")
s.x[-1] = s.x[-1].replace("<p:nvPr/>", f'<p:nvPr><p:custDataLst><p:tags r:id="{s.rel("tags", "ppt/tags/tag1.xml")}"/></p:custDataLst></p:nvPr>')
s = Slide("23 Hidden slide", "show=0: not part of the slide show", hidden=True)
s.tb(40, 100, 700, 40, "This slide is hidden in the slide show.", 16)
s = Slide("23 Show settings", "two custom shows, named sections, timings off, pen colour, laser colour, print settings, view settings, custom properties, custom XML part")
s.tb(40, 100, 800, 120, "Custom show \"Short tour\": title, charts, end\nCustom show \"Only backgrounds\": the slides of chapter 1\nSections: one per chapter\nEnd of the presentation", 16)
S_END = s

# contents slide, linked to the first slide of each chapter
items = [(n, slides[i]) for n, i in sections[1:]]
S_TOC.tb(40, 92, 880, 396, "".join(para(run(n, 15, f'<a:hlinkClick r:id="{S_TOC.rel("slide", t.part)}" action="ppaction://hlinksldjump"/>'), inner='<a:spcAft><a:spcPts val="600"/></a:spcAft>') for n, t in items), body='wrap="square" numCol="2" spcCol="360000"')


# ================================================================ notes, comments, handout, presentation
pres = Tree("ppt/presentation.xml")
master_ids = "".join(f'<p:sldMasterId id="{i}" r:id="{pres.rel("slideMaster", p)}"/>' for p, i in (m1, m2))
for s in slides:
    pres.rel("slide", s.part)
sid = {s.part: 256 + i for i, s in enumerate(slides)}
NM, HM = "ppt/notesMasters/notesMaster1.xml", "ppt/handoutMasters/handoutMaster1.xml"
t = Tree(NM)
t.rel("theme", theme(3, "Kitchen notes", LIGHT, "Arial", "Arial"))
HF = lambda w, h: [("hdr", 10, (0, 0, w / 2 - 6, 36), "l", para(run("Kitchen-sink header"))), ("dt", 11, (w / 2 + 6, 0, w / 2 - 6, 36), "r", para(fld("datetime1", "15/01/2024", 50))), ("ftr", 12, (0, h - 36, w / 2 - 6, 36), "l", para(run("Kitchen-sink footer"))), ("sldNum", 13, (w / 2 + 6, h - 36, w / 2 - 6, 36), "r", para(fld("slidenum", "‹#›", 51)))]
hf_lst = lambda al: f'<a:lvl1pPr algn="{al}"><a:defRPr sz="1000"/></a:lvl1pPr>'
SIZE = {"hdr": ' sz="quarter"', "dt": "", "ftr": ' sz="quarter"', "sldNum": ' sz="quarter"'}


def sld_img(t, idx, pos=None):
    i, c = t.cnv("Slide image")
    t.add(f'<p:sp><p:nvSpPr>{c}<p:cNvSpPr><a:spLocks noGrp="1" noRot="1" noChangeAspect="1"/></p:cNvSpPr><p:nvPr><p:ph type="sldImg"{idx}/></p:nvPr></p:nvSpPr><p:spPr>{xfrm(*pos) + geom("rect") + NOFILL + ln("000000", 1) if pos else ""}</p:spPr></p:sp>')


for typ, idx, pos, al, txt in HF(540, 720)[:2]:
    t.ph(typ, 1 if typ != "hdr" else None, txt, pos, attrs=SIZE[typ], lst=hf_lst(al))
sld_img(t, ' idx="2"', (54, 60, 432, 243))
t.ph("body", 3, FIVE, (54, 340, 432, 320), attrs=' sz="quarter"')
for typ, idx, pos, al, txt in HF(540, 720)[2:]:
    t.ph(typ, idx - 8, txt, pos, attrs=SIZE[typ], lst=hf_lst(al), body='anchor="b"')
pkg.add(NM, HEAD + f'<p:notesMaster {NS}>{t.csld(bgref(1001, "bg1"))}{CLRMAP}<p:hf/><p:notesStyle>{other(1200)[other(1200).index("</a:defPPr>") + 11:]}</p:notesStyle></p:notesMaster>', PM + "notesMaster+xml")
t = Tree(HM)
t.rel("theme", theme(4, "Kitchen handout", LIGHT, "Arial", "Arial"))
for n, (typ, idx, pos, al, txt) in enumerate(HF(540, 720)):
    t.ph(typ, n or None, txt, pos, attrs=SIZE[typ], lst=hf_lst(al))
t.sp(0, 40, 540, 2, fill=solid("accent2"), line=ln(None), name="Handout line")
pkg.add(HM, HEAD + f'<p:handoutMaster {NS}>{t.csld(bgref(1001, "bg1"))}{CLRMAP}<p:hf/></p:handoutMaster>', PM + "handoutMaster+xml")
n_notes = n_cm = 0
AUTHORS = [("Alice Example", "AE"), ("Bob Example", "BE")]
for s in slides:
    if s.notes:
        n_notes += 1
        np = f"ppt/notesSlides/notesSlide{n_notes}.xml"
        t = Tree(np)
        t.rel("notesMaster", NM), t.rel("slide", s.part), s.rel("notesSlide", np)
        sld_img(t, "")
        t.ph("body", 1, s.notes)
        t.ph("sldNum", 5, para(fld("slidenum", str(slides.index(s) + 1), 52)), attrs=' sz="quarter"')
        t.ph("hdr", None, "Kitchen-sink header", attrs=' sz="quarter"'), t.ph("ftr", 4, "Kitchen-sink footer", attrs=' sz="quarter"')
        pkg.add(np, HEAD + f'<p:notes {NS}>{t.csld()}<p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr></p:notes>', PM + "notesSlide+xml")
    if s.comments:
        n_cm += 1
        cp = f"ppt/comments/comment{n_cm}.xml"
        s.rel("comments", cp)
        body = ""
        for au, idx, x, y, text, parent in s.comments:
            th = f'<p15:parentCm authorId="{parent[0]}" idx="{parent[1]}"/>' if parent else ""
            body += (f'<p:cm authorId="{au}" dt="2024-01-15T1{au}:{idx:02d}:00.000" idx="{idx}"><p:pos x="{x}" y="{y}"/><p:text>{escape(text)}</p:text><p:extLst><p:ext uri="{{C676402C-5697-4E1C-873F-D02D1690AC5C}}">'
                     f'<p15:threadingInfo xmlns:p15="{P15}" timeZoneBias="0">{th}</p15:threadingInfo></p:ext></p:extLst></p:cm>')
        pkg.add(cp, HEAD + f'<p:cmLst {NS}>{body}</p:cmLst>', PM + "comments+xml")
    s.write()

pkg.add("ppt/commentAuthors.xml", HEAD + f'<p:cmAuthorLst {NS}>' + "".join(f'<p:cmAuthor id="{i}" name="{n}" initials="{a}" lastIdx="2" clrIdx="{i}"/>' for i, (n, a) in enumerate(AUTHORS)) + "</p:cmAuthorLst>", PM + "commentAuthors+xml")
bd = lambda *e: "<a:tcBdr>" + "".join(f'<a:{k}>{ln(c, w)}</a:{k}>' for k, c, w in e) + "</a:tcBdr>"
pt_ = lambda k, tx, b, bdr, fill: (f'<a:{k}><a:tcTxStyle{" b=" + chr(34) + "on" + chr(34) if b else ""}><a:fontRef idx="minor"><a:prstClr val="black"/></a:fontRef>{clr(tx)}</a:tcTxStyle><a:tcStyle>{bdr or "<a:tcBdr/>"}{"<a:fill>" + solid(fill) + "</a:fill>" if fill else ""}</a:tcStyle></a:{k}>')
plain = lambda k, fill: f'<a:{k}><a:tcStyle><a:tcBdr/><a:fill>{solid(fill)}</a:fill></a:tcStyle></a:{k}>'
pkg.add("ppt/tableStyles.xml", HEAD + f'<a:tblStyleLst xmlns:a="{A}" def="{MEDIUM}"><a:tblStyle styleId="{OWN}" styleName="Kitchen table">'
        + pt_("wholeTbl", "dk1", 0, bd(("top", "accent3", 1.5), ("bottom", "accent3", 1.5), ("insideH", "accent3+tint=50000", .5)), "lt1") + plain("band1H", "accent3+tint=20000") + plain("band1V", "accent3+tint=20000")
        + pt_("lastCol", "dk1", 1, "", "") + pt_("firstCol", "accent3+shade=60000", 1, "", "") + pt_("lastRow", "dk1", 1, bd(("top", "accent3", 2)), "") + pt_("firstRow", "lt1", 1, bd(("bottom", "accent2", 2)), "accent3+shade=75000") + "</a:tblStyle></a:tblStyleLst>", PM + "tableStyles+xml")
pkg.add("ppt/presProps.xml", HEAD + f'<p:presentationPr {NS}><p:prnPr prnWhat="handouts6" clrMode="gray" frameSlides="1"/><p:showPr showNarration="1" useTimings="0"><p:present/><p:sldAll/><p:penClr>{clr("D9722E")}</p:penClr>'
        f'<p:extLst><p:ext uri="{{EC167BDD-8182-4AB7-AECC-EB403E3ABB37}}"><p14:laserClr xmlns:p14="{P14}">{clr("4B9B5A")}</p14:laserClr></p:ext></p:extLst></p:showPr><p:clrMru>{clr("2F6DB5")}{clr("C9A227")}</p:clrMru></p:presentationPr>', PM + "presProps+xml")
pkg.add("ppt/viewProps.xml", HEAD + f'<p:viewPr {NS} lastView="sldView"><p:normalViewPr><p:restoredLeft sz="15620"/><p:restoredTop sz="80000"/></p:normalViewPr><p:slideViewPr><p:cSldViewPr snapToGrid="0" showGuides="1"><p:cViewPr varScale="1"><p:scale><a:sx n="80" d="100"/><a:sy n="80" d="100"/></p:scale><p:origin x="0" y="0"/></p:cViewPr>'
        '<p:guideLst><p:guide orient="horz" pos="2160"/><p:guide pos="3840"/></p:guideLst></p:cSldViewPr></p:slideViewPr><p:notesTextViewPr><p:cViewPr><p:scale><a:sx n="1" d="1"/><a:sy n="1" d="1"/></p:scale><p:origin x="0" y="0"/></p:cViewPr></p:notesTextViewPr><p:gridSpacing cx="76200" cy="76200"/></p:viewPr>', PM + "viewProps+xml")
nm, hm = pres.rel("notesMaster", NM), pres.rel("handoutMaster", HM)
for t_, p_ in (("commentAuthors", "commentAuthors"), ("presProps", "presProps"), ("viewProps", "viewProps"), ("tableStyles", "tableStyles")):
    pres.rel(t_, f"ppt/{p_}.xml")
pres.rel("theme", th1)
rid = lambda s: pres.rel("slide", s.part)
ch1 = slides[sections[1][1]:sections[2][1]]
shows = "".join(f'<p:custShow name="{n}" id="{i}"><p:sldLst>{"".join(f"<p:sld r:id={chr(34)}{rid(s)}{chr(34)}/>" for s in ss)}</p:sldLst></p:custShow>' for i, (n, ss) in enumerate((("Short tour", [S_START, S_CHART, S_END]), ("Only backgrounds", ch1))))
bounds = [i for _, i in sections] + [len(slides)]
secs = "".join(f'<p14:section name="{escape(n)}" id="{guid(300 + k)}"><p14:sldIdLst>{"".join(f"<p14:sldId id={chr(34)}{sid[s.part]}{chr(34)}/>" for s in slides[i:bounds[k + 1]])}</p14:sldIdLst></p14:section>' for k, (n, i) in enumerate(sections))
gd15 = lambda i, o, p, c: f'<p15:guide id="{i}"{o} pos="{p}"><p15:clr>{clr(c)}</p15:clr></p15:guide>'
pkg.add("ppt/presentation.xml", HEAD + f'<p:presentation {NS} saveSubsetFonts="1" autoCompressPictures="0"><p:sldMasterIdLst>{master_ids}</p:sldMasterIdLst><p:notesMasterIdLst><p:notesMasterId r:id="{nm}"/></p:notesMasterIdLst><p:handoutMasterIdLst><p:handoutMasterId r:id="{hm}"/></p:handoutMasterIdLst>'
        f'<p:sldIdLst>{"".join(f"<p:sldId id={chr(34)}{sid[s.part]}{chr(34)} r:id={chr(34)}{rid(s)}{chr(34)}/>" for s in slides)}</p:sldIdLst><p:sldSz cx="{E(960)}" cy="{E(540)}"/><p:notesSz cx="{E(540)}" cy="{E(720)}"/><p:custShowLst>{shows}</p:custShowLst><p:defaultTextStyle>{other()}</p:defaultTextStyle>'
        f'<p:extLst><p:ext uri="{{521415D9-36F7-43E2-AB2F-B90AF26B5E84}}"><p14:sectionLst xmlns:p14="{P14}">{secs}</p14:sectionLst></p:ext><p:ext uri="{{EFAFB233-063F-42B5-8137-9DF3F51BA10A}}"><p15:sldGuideLst xmlns:p15="{P15}">'
        + gd15(1, ' orient="horz"', 2160, "A4A3A4") + gd15(2, "", 3840, "A4A3A4") + '</p15:sldGuideLst></p:ext></p:extLst></p:presentation>', PM + "presentation.main+xml")

CP = "http://schemas.openxmlformats.org/package/2006/"
OP = "http://schemas.openxmlformats.org/officeDocument/2006/"
pkg.add("docProps/core.xml", HEAD + f'<cp:coreProperties xmlns:cp="{CP}metadata/core-properties" xmlns:dc="http://purl.org/dc/elements/1.1/" xmlns:dcterms="http://purl.org/dc/terms/" xmlns:dcmitype="http://purl.org/dc/dcmitype/" xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance">'
        '<dc:title>OOXML kitchen-sink test: Presentation Editor</dc:title><dc:subject>Test file</dc:subject><dc:creator>kitchen-sink test generator</dc:creator><cp:keywords>test, pptx</cp:keywords><cp:lastModifiedBy>kitchen-sink test generator</cp:lastModifiedBy><cp:revision>1</cp:revision>'
        f'<dcterms:created xsi:type="dcterms:W3CDTF">{DATE}Z</dcterms:created><dcterms:modified xsi:type="dcterms:W3CDTF">{DATE}Z</dcterms:modified></cp:coreProperties>', "application/vnd.openxmlformats-package.core-properties+xml")
pkg.add("docProps/app.xml", HEAD + f'<Properties xmlns="{OP}extended-properties"><TotalTime>0</TotalTime><Application>kitchen-sink test generator</Application><PresentationFormat>Widescreen</PresentationFormat><Slides>{len(slides)}</Slides><Notes>{n_notes}</Notes><HiddenSlides>1</HiddenSlides></Properties>', CT + "extended-properties+xml")
FM = 'fmtid="{D5CDD505-2E9C-101B-9397-08002B2CF9AE}"'
pkg.add("docProps/custom.xml", HEAD + f'<Properties xmlns="{OP}custom-properties" xmlns:vt="{OP}docPropsVTypes"><property {FM} pid="2" name="Reviewed"><vt:bool>true</vt:bool></property><property {FM} pid="3" name="Kitchen number"><vt:i4>42</vt:i4></property><property {FM} pid="4" name="Kitchen name"><vt:lpwstr>Example kitchen</vt:lpwstr></property></Properties>', CT + "custom-properties+xml")
pkg.add("customXml/item1.xml", HEAD + '<menu xmlns="urn:example-org:kitchen-sink:menu"><dish season="spring">Soup</dish></menu>')
pkg.add("customXml/itemProps1.xml", HEAD + f'<ds:datastoreItem xmlns:ds="{OP}customXml" ds:itemID="{guid(500)}"><ds:schemaRefs><ds:schemaRef ds:uri="urn:example-org:kitchen-sink:menu"/></ds:schemaRefs></ds:datastoreItem>', CT + "customXmlProperties+xml")
pkg.rel("customXml/item1.xml", "customXmlProps", "customXml/itemProps1.xml")
pres.rel("customXml", "customXml/item1.xml")
pkg.rel("", "officeDocument", "ppt/presentation.xml")
pkg.rel("", CP + "relationships/metadata/core-properties", "docProps/core.xml")
pkg.rel("", "extended-properties", "docProps/app.xml")
pkg.rel("", "custom-properties", "docProps/custom.xml")
pkg.save(OUT)
print(f"{OUT}: {len(slides)} slides, {len(sections) - 1} chapters, {charts} charts, {len(SHAPES)} preset shapes, {os.path.getsize(OUT)} bytes")
