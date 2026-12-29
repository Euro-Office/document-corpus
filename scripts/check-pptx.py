#!/usr/bin/env python3
"""Checks a pptx: package structure, ids, and the ECMA-376 transitional schemas (needs xmllint).

Usage: check-pptx.py FILE SCHEMA_DIR WORK_DIR
SCHEMA_DIR holds the unpacked schemas (part 4 transitional and part 2 OPC, found by name).
"""
import copy, glob, io, os, posixpath, re, subprocess, sys, zipfile
import xml.etree.ElementTree as ET

path, xsd_dir, work = sys.argv[1:4]
MC = "{http://schemas.openxmlformats.org/markup-compatibility/2006}"
R = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}"
P = "{http://schemas.openxmlformats.org/presentationml/2006/main}"
A = "{http://schemas.openxmlformats.org/drawingml/2006/main}"
CTN = "{http://schemas.openxmlformats.org/package/2006/content-types}"
errors, notes = [], []
# The schema gives buSzPct only the "150%" form, but Office writes 150000 (as the rest of transitional does): accepted here
BULLET = re.compile(r"}buSzPct', attribute 'val': \[facet 'pattern'\] The value '\d+'")
xsds = {os.path.basename(f): f for f in glob.glob(xsd_dir + "/**/*.xsd", recursive=True)}
BY_ROOT = {"presentationml/2006/main": "pml.xsd", "drawingml/2006/chart": "dml-chart.xsd", "drawingml/2006/diagram": "dml-diagram.xsd", "drawingml/2006/main": "dml-main.xsd", "extended-properties": "shared-documentPropertiesExtended.xsd",
           "custom-properties": "shared-documentPropertiesCustom.xsd", "officeDocument/2006/customXml": "shared-customXmlDataProperties.xsd", "spreadsheetml/2006/main": "sml.xsd", "content-types": "opc-contentTypes.xsd", "package/2006/relationships": "opc-relationships.xsd"}


def resolve(el, use):
    """Replace mc:AlternateContent by its Choice or Fallback content; drop elements and attributes of extension namespaces outside extLst."""
    out = []
    for c in list(el):
        if c.tag == MC + "AlternateContent":
            pick = c.find(MC + use)
            pick = copy.deepcopy(pick if pick is not None else c.find(MC + "Choice"))
            resolve(pick, use)
            out += list(pick)
        elif "schemas.microsoft.com" in c.tag and not el.tag.endswith("}ext"):
            continue
        else:
            resolve(c, use)
            out.append(c)
    for c in list(el):
        el.remove(c)
    el.extend(out)
    for k in [k for k in el.attrib if "schemas.microsoft.com" in k or k.startswith(MC)]:
        del el.attrib[k]


def check(blob, label):
    z = zipfile.ZipFile(io.BytesIO(blob))
    names = z.namelist()
    if len(names) != len(set(names)):
        errors.append(label + "duplicate parts")
    trees = {}
    for n in names:
        if n.endswith((".xml", ".rels", ".svg")):
            try:
                trees[n] = ET.fromstring(z.read(n))
            except ET.ParseError as e:
                errors.append(f"{label}{n}: {e}")
    ct = trees["[Content_Types].xml"]
    default = {e.get("Extension") for e in ct.iter(CTN + "Default")}
    over = {e.get("PartName")[1:] for e in ct.iter(CTN + "Override")}
    errors.extend(f"{label}no content type: {n}" for n in names if n not in over and n.rsplit(".", 1)[-1] not in default)
    errors.extend(f"{label}override without part: {n}" for n in over if n not in names)
    reached = set()
    rels = {}
    for n in names:
        if n.endswith(".rels"):
            d, b = posixpath.split(posixpath.dirname(n))[0], posixpath.basename(n)[:-5]
            src = posixpath.join(d, b) if b else ""
            rels[src] = {}
            for r in trees[n]:
                rels[src][r.get("Id")] = r
                if r.get("TargetMode") != "External":
                    t = posixpath.normpath(posixpath.join(d, r.get("Target"))).lstrip("/")
                    reached.add(t)
                    if t not in names:
                        errors.append(f"{label}{n}: missing target {t}")
    errors.extend(f"{label}part not related: {n}" for n in names if n not in reached and not n.endswith(".rels") and n != "[Content_Types].xml")
    for n, t in trees.items():
        used = {v for e in t.iter() for k, v in e.attrib.items() if k.startswith(R) and v}
        if n != "[Content_Types].xml" and not n.endswith(".rels"):
            errors.extend(f"{label}{n}: unknown relationship {u}" for u in used - set(rels.get(n, {})))
        if n.startswith("ppt/diagrams/data"):  # relId of the drawing part counts in the part that holds the diagram
            for u in (e.get("relId") for e in t.iter() if e.get("relId")):
                holder = [r for r in rels.values() if any(posixpath.basename(x.get("Target")) == posixpath.basename(n) for x in r.values())]
                if not all(u in r and r[u].get("Type").endswith("diagramDrawing") for r in holder):
                    errors.append(f"{label}{n}: relId {u} is not the drawing part")
    validated, skipped = 0, []
    for n, t in trees.items():
        ns = t.tag[1:].split("}")[0]
        x = next((v for k, v in BY_ROOT.items() if ns.endswith(k)), None)
        if ns.endswith("officeDocument/2006/chartDrawing") or x is None or n.endswith(".svg"):
            skipped.append(n)
            continue
        for use in ("Choice", "Fallback"):
            v = copy.deepcopy(t)
            resolve(v, use)
            f = os.path.join(work, "part.xml")
            ET.ElementTree(v).write(f, "utf-8", xml_declaration=True)
            r = subprocess.run(["xmllint", "--noout", "--nonet", "--schema", xsds[x], f], capture_output=True, text=True)
            if r.returncode:
                errors.extend(f"{label}{n} [{use}]: {l[:400]}" for l in r.stderr.splitlines()
                              if "error" in l and not BULLET.search(l))
        validated += 1
    (notes.append if not label or skipped else len)(f"{label or 'package '}{len(names)} parts, {validated} validated against XSD, not validated: {', '.join(skipped)}")
    return z, trees


z, trees = check(open(path, "rb").read(), "")
for n in z.namelist():
    if n.endswith(".xlsx"):
        check(z.read(n), n + ": ")
elements, pairs = set(), set()
pres = trees["ppt/presentation.xml"]
ids = [e.get("id") for e in pres.iter(P + "sldId")]
sec = [e.get("id") for e in pres.iter("{http://schemas.microsoft.com/office/powerpoint/2010/main}sldId")]
if ids != sec or len(ids) != len(set(ids)):
    errors.append("slide ids and sections differ")
big = [e.get("id") for n, t in trees.items() for e in t.iter() if e.tag in (P + "sldMasterId", P + "sldLayoutId")]
if len(big) != len(set(big)):
    errors.append("master and layout ids not unique")
for n, t in trees.items():
    if n.startswith("ppt/"):
        for e in t.iter():
            elements.add(e.tag)
            pairs.update((e.tag, k) for k in e.attrib)
    if not re.match(r"ppt/(slides|slideMasters|slideLayouts|notesSlides|notesMasters|handoutMasters)/[^/]+\.xml$", n):
        continue
    v = copy.deepcopy(t)
    resolve(v, "Fallback")
    sid = [e.get("id") for e in v.iter(P + "cNvPr")]
    if len(sid) != len(set(sid)):
        errors.append(n + ": shape ids not unique")
    for e in v.iter():
        if e.get("spid") and e.get("spid") not in sid:
            errors.append(f"{n}: animation target {e.get('spid')} missing")
        if e.tag in (A + "stCxn", A + "endCxn") and e.get("id") not in sid:
            errors.append(f"{n}: connector target {e.get('id')} missing")
    tn = [e.get("id") for e in v.iter(P + "cTn")]
    if len(tn) != len(set(tn)):
        errors.append(n + ": time node ids not unique")
    fx = {(s.get("spid"), c.get("grpId")) for c in v.iter(P + "cTn") if c.get("grpId") for s in c.iter(P + "spTgt")}
    bl = [(b.get("spid"), b.get("grpId")) for b in v.iter() if b.tag in (P + "bldP", P + "bldGraphic")]
    if fx != set(bl) or len(bl) != len(set(bl)):
        errors.append(f"{n}: build list {sorted(bl)} does not match effects {sorted(fx)}")
text = "".join(z.read(n).decode() for n in trees)
if "\u2014" in text:
    errors.append("em dash in the text")
for bad in ("/Users/", "file://", "python"):
    if bad in text:
        errors.append("unwanted string " + bad)
print("\n".join(notes))
print(f"{len(elements)} distinct elements, {len(pairs)} distinct element/attribute pairs")
print("\n".join(errors) or "OK, no errors")
sys.exit(bool(errors))
