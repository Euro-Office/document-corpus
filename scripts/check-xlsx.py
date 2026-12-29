#!/usr/bin/env python3
"""Checks an xlsx: package structure, ids, ECMA-376 transitional schemas, and cached values against a recalculated copy.

Usage: python3 check-xlsx.py file.xlsx [--xsd DIR] [--recalc copy-saved-by-another-app.xlsx]
"""
import argparse
import collections
import posixpath
import re
import subprocess
import sys
import tempfile
import xml.etree.ElementTree as ET
import zipfile
from pathlib import Path

NS = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
MC = "http://schemas.openxmlformats.org/markup-compatibility/2006"
REL = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}"
T = "{%s}" % NS
ap = argparse.ArgumentParser()
ap.add_argument("file"), ap.add_argument("--xsd"), ap.add_argument("--recalc")
args = ap.parse_args()
z = zipfile.ZipFile(args.file)
names = z.namelist()
problems = []
bad = problems.append

xml = {}
for n in names:
    if not n.endswith((".png",)):
        try:
            xml[n] = ET.fromstring(z.read(n))
        except ET.ParseError as e:
            bad(f"{n}: does not parse: {e}")
if len(names) != len(set(names)):
    bad("duplicate zip entries")

# content types and relationships
ct = xml["[Content_Types].xml"]
defaults = {e.get("Extension") for e in ct if e.tag.endswith("Default")}
overrides = {e.get("PartName") for e in ct if e.tag.endswith("Override")}
for n in names:
    if n != "[Content_Types].xml" and "/" + n not in overrides and n.rsplit(".", 1)[-1] not in defaults:
        bad(f"{n}: no content type")
for o in overrides:
    if o[1:] not in names:
        bad(f"content type for missing part {o}")
rels, targets = {}, {"[Content_Types].xml"}
for n in names:
    if not n.endswith(".rels"):
        continue
    targets.add(n)
    d, f = posixpath.split(n)
    src = posixpath.join(posixpath.dirname(d), f[:-5])
    rels[src] = {}
    for e in xml[n]:
        if e.get("Id") in rels[src]:
            bad(f"{n}: duplicate {e.get('Id')}")
        rels[src][e.get("Id")] = e
        if e.get("TargetMode") != "External" and not e.get("Target").startswith("#"):
            t = posixpath.normpath(posixpath.join(posixpath.dirname(src), e.get("Target")))
            targets.add(t)
            if t not in names:
                bad(f"{n}: target {t} is missing")
for n in set(names) - targets:
    bad(f"{n}: no relationship points here")
for n, root in xml.items():
    for e in root.iter():
        for k, v in e.attrib.items():
            if k.startswith(REL) and v not in rels.get(n, {}):
                bad(f"{n}: {e.tag} uses unknown relationship {v}")


def unique(where, values):
    for v, c in collections.Counter(values).items():
        if c > 1:
            bad(f"{where}: {v!r} used {c} times")


wb, styles = xml["xl/workbook.xml"], xml["xl/styles.xml"]
sheets = [(s.get("name"), s.get("sheetId"), "xl/" + rels["xl/workbook.xml"][s.get(REL + "id")].get("Target")) for s in wb.find(T + "sheets")]
unique("sheet names", [s[0].lower() for s in sheets]), unique("sheet ids", [s[1] for s in sheets])
for s in sheets:
    if len(s[0]) > 31 or re.search(r"[\[\]:*?/\\]", s[0]):
        bad(f"bad sheet name {s[0]}")
unique("defined names", [(d.get("name").lower(), d.get("localSheetId")) for d in wb.iter(T + "definedName")])
tables = [x for n, x in xml.items() if n.startswith("xl/tables/")]
unique("table ids", [t.get("id") for t in tables])
unique("table and workbook names", [t.get("displayName").lower() for t in tables] + [d.get("name").lower() for d in wb.iter(T + "definedName") if d.get("localSheetId") is None])
nsst, nxf, ndxf = len(xml["xl/sharedStrings.xml"]), len(styles.find(T + "cellXfs")), len(styles.find(T + "dxfs"))
for k in ("fonts", "fills", "borders", "cellXfs", "cellStyleXfs", "cellStyles", "dxfs"):
    if int(styles.find(T + k).get("count")) != len(styles.find(T + k)):
        bad(f"styles: count of {k}")
unique("cell style names", [s.get("name") for s in styles.iter(T + "cellStyle")])
for x in styles.iter(T + "xf"):
    for k, group in (("fontId", "fonts"), ("fillId", "fills"), ("borderId", "borders")):
        if int(x.get(k)) >= len(styles.find(T + group)):
            bad(f"styles: {k} out of range")

shared_strings = ["".join(t.text or "" for t in si.iter(T + "t") if True) for si in xml["xl/sharedStrings.xml"]]


def cellvalue(c, strings):
    t, v = c.get("t", "n"), c.find(T + "v")
    if t == "inlineStr":
        return "s", "".join(x.text or "" for x in c.iter(T + "t"))
    if v is None:
        return None
    if t == "s":
        return "s", strings[int(v.text)]
    if t == "str":
        return "s", v.text or ""
    return (t, float(v.text)) if t == "n" else (t, v.text)


sheet_strings = {}
for name, _, p in sheets:
    root = xml[p]
    dv = [c for c in root.iter(T + "c")]
    unique(name + " cells", [c.get("r") for c in dv])
    for c in dv:
        if int(c.get("s", 0)) >= nxf or (c.get("t") == "s" and int(c.find(T + "v").text) >= nsst):
            bad(f"{name}!{c.get('r')}: style or string index out of range")
    unique(name + " rule priorities", [e.get("priority") for e in root.iter() if e.tag.endswith("}cfRule") and e.get("priority")])
    for e in root.iter():
        if e.get("dxfId") and int(e.get("dxfId")) >= ndxf:
            bad(f"{name}: dxfId out of range")
    strings = {c.get("r"): cellvalue(c, shared_strings) for c in dv}
    for rel in rels.get(p, {}).values():
        if rel.get("Type").endswith("/table"):
            t = xml[posixpath.normpath(posixpath.join(posixpath.dirname(p), rel.get("Target")))]
            a, b = t.get("ref").split(":")
            row, start = re.search(r"\d+", a)[0], re.match("[A-Z]+", a)[0]
            cols = [c.get("name") for c in t.iter(T + "tableColumn")]
            unique(t.get("name") + " columns", [c.lower() for c in cols])
            for i, cname in enumerate(cols):
                if t.get("headerRowCount") != "0" and strings.get(chr(ord(start) + i) + row) != ("s", cname):
                    bad(f"{t.get('name')}: header {cname!r} differs from its cell {strings.get(chr(ord(start) + i) + row)}")
# Excel refuses to load a formula with an array constant where a function takes only a range; no schema covers this
RANGE_ONLY = re.compile(r"(?<![A-Z])(RANK(\.AVG|\.EQ)?|(COUNT|SUM|AVERAGE)IFS?|MAXIFS|MINIFS|COUNTBLANK|OFFSET|ROW|COLUMN|AREAS|SUBTOTAL|CELL|FORMULATEXT|ISFORMULA|D(SUM|COUNT|AVERAGE|MAX|MIN|GET|PRODUCT))\([^()]*\{")
for name, _, p in sheets:
    for f in xml[p].iter(T + "f"):
        if RANGE_ONLY.search(re.sub(r'"[^"]*"', '""', f.text or "")):
            bad(f"{name}: array constant where only a range is allowed: {f.text}")
for n, root in xml.items():
    if n.startswith("xl/drawings/") and n.endswith(".xml"):
        unique(n + " shape ids", [e.get("id") for e in root.iter() if e.tag.endswith("}cNvPr")])
vml = [i for n in names if n.endswith(".vml") for i in re.findall(r'<v:shape id="([^"]+)"', z.read(n).decode())]
unique("VML shape ids", vml)
print(f"package: {len(names)} parts, {sum(map(len, rels.values()))} relationships, {len(sheets)} sheets, {len(tables)} tables")

# schemas
if args.xsd:
    def schema(n):
        for pat, x in ((r"xl/(workbook|styles|sharedStrings|metadata|comments\d+)\.xml|xl/(work|chart)sheets/.*xml|xl/(tables|pivotTables|pivotCache)/.*xml", "sml"), (r"xl/drawings/.*\.xml", "dml-spreadsheetDrawing"),
                       (r"xl/charts/.*xml", "dml-chart"), (r"xl/theme/.*xml", "dml-main"), (r"docProps/app.xml", "shared-documentPropertiesExtended"), (r"docProps/custom.xml", "shared-documentPropertiesCustom"),
                       (r"customXml/itemProps.*xml", "shared-customXmlDataProperties")):
            if re.fullmatch(pat, n):
                return x
        return None

    def clean(root, ignorable):
        for e in list(root.iter()):
            for k in list(e.attrib):
                # xml:space is what Excel itself writes on <t>, the published schema has no attribute there
                if k.startswith("{" + MC) or k.endswith("namespace}space") or any(k.startswith("{%s}" % i) for i in ignorable):
                    del e.attrib[k]
            for i, kid in reversed(list(enumerate(e))):
                if kid.tag == "{%s}AlternateContent" % MC:
                    fb = kid.find("{%s}Fallback" % MC)
                    e.remove(kid)
                    for j, x in enumerate(list(fb) if fb is not None else []):
                        e.insert(i + j, x)
                elif any(kid.tag.startswith("{%s}" % u) for u in ignorable):
                    e.remove(kid)

    ok, skipped, stripped = 0, [], []
    with tempfile.TemporaryDirectory() as tmp:
        for n in names:
            if n.endswith((".png", ".rels")) or n == "[Content_Types].xml":
                continue
            x = schema(n)
            if not x:
                skipped.append(n)
                continue
            raw = z.read(n).decode()
            if MC in raw or "xml:space" in raw:
                stripped.append(n)
                m = re.search(r'Ignorable="([^"]*)"', raw)
                uris = [re.search(rf'xmlns:{p}="([^"]+)"', raw)[1] for p in (m[1].split() if m else [])]
                root = ET.fromstring(raw)
                clean(root, uris)
                raw = ET.tostring(root, "unicode")
            f = Path(tmp, "part.xml")
            f.write_text(raw, "utf-8")
            r = subprocess.run(["xmllint", "--noout", "--schema", str(Path(args.xsd, x + ".xsd")), str(f)], capture_output=True, text=True)
            if r.returncode:
                for line in r.stderr.splitlines()[:6]:
                    bad(f"{n}: {line.split('part.xml:')[-1][:400]}")
            else:
                ok += 1
    print(f"schemas: {ok} parts valid ({len(stripped)} after removing extension markup or xml:space), no schema for: {', '.join(skipped)}")

# cached values
if args.recalc:
    z2 = zipfile.ZipFile(args.recalc)
    wb2, r2 = ET.fromstring(z2.read("xl/workbook.xml")), ET.fromstring(z2.read("xl/_rels/workbook.xml.rels"))
    tgt = {e.get("Id"): e.get("Target") for e in r2}
    ss2 = ["".join(t.text or "" for t in si.iter(T + "t")) for si in ET.fromstring(z2.read("xl/sharedStrings.xml"))]
    other = {s.get("name"): "xl/" + tgt[s.get(REL + "id")].removeprefix("/xl/") for s in wb2.find(T + "sheets")}
    same = diff = 0
    for name, _, p in sheets:
        if name not in other or "chartsheet" in p:
            continue
        theirs = {c.get("r"): c for c in ET.fromstring(z2.read(other[name])).iter(T + "c")}
        for c in xml[p].iter(T + "c"):
            a = cellvalue(c, shared_strings)
            b = cellvalue(theirs[c.get("r")], ss2) if c.get("r") in theirs else None
            f = c.find(T + "f")
            close = a == b or (a and b and a[0] == b[0] == "n" and abs(a[1] - b[1]) <= 1e-7 * max(1, abs(a[1])))
            if a in (None, ("s", "")) and b in (None, ("s", "")):
                close = True
            if close:
                same += f is not None
            else:
                diff += 1
                print(f"  differs {name}!{c.get('r')} {'=' + (f.text or '(' + f.get('t', '') + ')') if f is not None else 'value'}: cached {str(a)[:60]}, recalculated {str(b)[:60]}")
    print(f"recalculation: {same} formula cells agree, {diff} cells differ")

for p in problems:
    print("PROBLEM", p)
print("ok" if not problems else f"{len(problems)} problems")
sys.exit(bool(problems))
