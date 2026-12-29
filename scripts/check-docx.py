#!/usr/bin/env python3
"""Check the kitchen-sink docx: package, ids and schema validation (standard library plus xmllint).

Usage: python3 check-docx.py file.docx [ecma-transitional-xsd-dir opc-xsd-dir ms-xsd-dir]
ms-xsd-dir holds the full schemas from MS-DOCX and MS-ODRAWXML, saved as w14 w15 wps wpg wpc dsp wp14 asvg .xsd
Schema validation runs twice: with every mc:Fallback chosen and with every mc:Choice chosen.
Markup in mc:Ignorable namespaces is taken out and checked on its own against the Microsoft schemas.
"""
import collections, copy, io, os, posixpath, re, subprocess, sys, tempfile, zipfile
import xml.etree.ElementTree as ET

W = '{http://schemas.openxmlformats.org/wordprocessingml/2006/main}'
MC = '{http://schemas.openxmlformats.org/markup-compatibility/2006}'
W14 = '{http://schemas.microsoft.com/office/word/2010/wordml}'
W15 = '{http://schemas.microsoft.com/office/word/2012/wordml}'
WP14 = '{http://schemas.microsoft.com/office/word/2010/wordprocessingDrawing}'
R = '{http://schemas.openxmlformats.org/officeDocument/2006/relationships}'
errors = []


def err(*a):
    errors.append(' '.join(map(str, a)))


def package(z, label=''):
    names = z.namelist()
    if len(names) != len(set(names)):
        err(label, 'duplicate zip entries')
    trees = {n: ET.fromstring(z.read(n)) for n in names if n.endswith(('.xml', '.rels', '.svg'))}
    ct = trees['[Content_Types].xml']
    dflt = {e.get('Extension'): e.get('ContentType') for e in ct if e.tag.endswith('Default')}
    over = {e.get('PartName')[1:]: e.get('ContentType') for e in ct if e.tag.endswith('Override')}
    for n in names:
        if n != '[Content_Types].xml' and n not in over and n.rsplit('.', 1)[-1] not in dflt:
            err(label, 'no content type', n)
    for n in over:
        if n not in names:
            err(label, 'override without part', n)
    reached, relcount = {'[Content_Types].xml'}, 0
    for n, t in trees.items():
        if not n.endswith('.rels'):
            continue
        d, f = posixpath.split(n)
        src = posixpath.join(posixpath.dirname(d), f[:-5])
        ids = [r.get('Id') for r in t]
        if len(ids) != len(set(ids)):
            err(label, 'duplicate relationship id', n)
        reached.add(n)
        for r in t:
            relcount += 1
            if r.get('TargetMode') == 'External':
                if not re.match(r'(https://|mailto:\w+@)example\.org', r.get('Target')):
                    err(label, 'external target', r.get('Target'))
                continue
            g = posixpath.normpath(posixpath.join(posixpath.dirname(src), r.get('Target')))
            reached.add(g)
            if g not in names:
                err(label, 'missing target', n, g)
        if src and src in trees:
            used = {v for e in trees[src].iter() for k, v in e.attrib.items() if k.startswith(R) and v} | \
                   {e.get('relId') for e in trees[src].iter() if e.get('relId')}
            for u in used - set(ids):
                if not src.endswith('data1.xml'):  # the relId there belongs to document.xml
                    err(label, 'unknown relationship', src, u)
    for n in set(names) - reached:
        err(label, 'part without relationship', n)
    return trees, relcount


def uniq(what, vals):
    for v, c in collections.Counter(vals).items():
        if c > 1:
            err('duplicate', what, v)


def ids(t):
    d = t['word/document.xml']
    stories = [x for n, x in t.items() if re.match(r'word/(document|header\d|footer\d|footnotes|endnotes)\.xml', n)]
    ev = [e for s in stories for e in s.iter()]
    uniq('docPr/cNvPr id', [e.get('id') for e in d.iter() if e.tag.endswith(('}docPr', '}cNvPr'))])
    uniq('bookmark name', [e.get(W + 'name') for e in ev if e.tag == W + 'bookmarkStart'])
    uniq('bookmark id', [e.get(W + 'id') for e in ev if e.tag == W + 'bookmarkStart'])
    ann = 'ins del moveFrom moveTo rPrChange pPrChange tblPrChange trPrChange tcPrChange sectPrChange tblGridChange cellIns cellDel'.split()
    uniq('revision id', [e.get(W + 'id') for e in ev if e.tag.replace(W, '') in ann])
    uniq('sdt id', [e.get(W + 'val') for x in ev if x.tag == W + 'sdtPr' for e in x if e.tag == W + 'id'])
    uniq('VML shape id', [e.get('id') for e in d.iter() if e.tag.startswith('{urn:schemas-microsoft-com:vml}') and e.get('id') and not e.tag.endswith('shapetype')])
    uniq('paraId', [e.get(W14 + 'paraId') for x in t.values() for e in x.iter() if e.get(W14 + 'paraId')])
    for a, b in (('bookmarkStart', 'bookmarkEnd'), ('commentRangeStart', 'commentRangeEnd'), ('commentRangeStart', 'commentReference'),
                 ('moveFromRangeStart', 'moveFromRangeEnd'), ('moveToRangeStart', 'moveToRangeEnd'), ('permStart', 'permEnd')):
        x, y = (sorted(e.get(W + 'id') for e in ev if e.tag == W + k) for k in (a, b))
        if x != y:
            err('unbalanced', a, b, set(x) ^ set(y))
    com = {e.get(W + 'id') for e in t['word/comments.xml']}
    if com != {e.get(W + 'id') for e in ev if e.tag == W + 'commentReference'}:
        err('comments and references differ')
    last = {[p.get(W14 + 'paraId') for p in c.iter(W + 'p')][-1] for c in t['word/comments.xml']}
    ex = {e.get(W15 + 'paraId') for e in t['word/commentsExtended.xml']}
    if last != ex:
        err('commentsExtended does not match', last ^ ex)
    for k in ('footnote', 'endnote'):
        have = {e.get(W + 'id') for e in t[f'word/{k}s.xml'] if not e.get(W + 'type')}
        if have != {e.get(W + 'id') for e in ev if e.tag == W + k + 'Reference'}:
            err(k, 'references differ')
    st = {e.get(W + 'styleId') for e in t['word/styles.xml'].iter(W + 'style')}
    uniq('style name', [e.find(W + 'name').get(W + 'val') for e in t['word/styles.xml'].iter(W + 'style')])
    for n, x in t.items():
        if n.startswith('word/') and '/_rels' not in n:
            for e in x.iter():
                if e.tag in (W + 'pStyle', W + 'rStyle', W + 'tblStyle', W + 'basedOn', W + 'next', W + 'link') and e.get(W + 'val') not in st:
                    err('unknown style', n, e.get(W + 'val'))
    nums = {e.get(W + 'numId') for e in t['word/numbering.xml'].iter(W + 'num')}
    for e in ev:
        if e.tag == W + 'numId' and e.get(W + 'val') not in nums:
            err('unknown numId', e.get(W + 'val'))
    marks = {e.get(W + 'name') for e in ev if e.tag == W + 'bookmarkStart'}
    for e in ev:
        if e.tag == W + 'hyperlink' and e.get(W + 'anchor') and not e.get(R + 'id') and e.get(W + 'anchor') not in marks:
            err('link to unknown bookmark', e.get(W + 'anchor'))
    for s in stories:  # field nesting per story, cells never cut a field
        depth = 0
        for e in s.iter(W + 'fldChar'):
            depth += {'begin': 1, 'separate': 0, 'end': -1}[e.get(W + 'fldCharType')]
        if depth:
            err('unbalanced fields', depth)
    for x in t.values():
        for tb in x.iter(W + 'tbl'):
            n = len(tb.findall(W + 'tblGrid/' + W + 'gridCol'))
            for tr in tb.iter(W + 'tr'):
                if tr in [r for b in tb.iter(W + 'tbl') if b is not tb for r in b.iter(W + 'tr')]:
                    continue
                span = sum(int(g.get(W + 'val')) for k in ('gridBefore', 'gridAfter') for g in tr.findall(f'{W}trPr/{W}{k}'))
                for tc in [c for c in tr.findall(W + 'tc')] + [c for s in tr.findall(W + 'sdt') for c in s.iter(W + 'tc')]:
                    g = tc.find(f'{W}tcPr/{W}gridSpan')
                    span += int(g.get(W + 'val')) if g is not None else 1
                if span != n:
                    err('row does not fill the grid', span, n, ''.join(tr.itertext())[:40])
    for x in t.values():
        for tc in x.iter(W + 'tc'):
            if tc[-1].tag != W + 'p':
                err('cell does not end with a paragraph', ''.join(tc.itertext())[:40])


def flatten(el, choice, ext):
    """Resolve mc:AlternateContent, take out ignorable markup (collected in ext)."""
    for k in list(el.attrib):
        if k.startswith((MC, W14, W15, WP14)):
            del el.attrib[k]
    out = []
    for c in list(el):
        if c.tag == MC + 'AlternateContent':
            c = next((x for x in c if x.tag == MC + ('Choice' if choice else 'Fallback')), None)
            flatten(c, choice, ext)
            out += list(c)
        elif c.tag.startswith((W14, W15, WP14)):
            ext.append(copy.deepcopy(c))
        else:
            flatten(c, choice, ext)
            out.append(c)
    for c in list(el):
        el.remove(c)
    el.extend(out)


def schemas(ecma, opc, ms, tmp):
    XMLNS = 'http://www.w3.org/XML/1998/namespace'
    open(f'{tmp}/xml.xsd', 'w').write(f'<xsd:schema xmlns:xsd="http://www.w3.org/2001/XMLSchema" targetNamespace="{XMLNS}"><xsd:attribute name="space" type="xsd:string"/><xsd:attribute name="lang" type="xsd:string"/></xsd:schema>')
    ns_file = {}
    for f in sorted(os.listdir(ecma)):
        s = open(f'{ecma}/{f}', encoding='utf-8-sig').read()
        s = re.sub(r'(<xsd:import[^>]*namespace="' + XMLNS + r'")[^>]*?/>', r'\1 schemaLocation="xml.xsd"/>', s)
        if f == 'wml.xsd':  # the Microsoft schemas name shared simple types in the w: namespace
            s = s.replace('</xsd:schema>', ''.join(f'<xsd:simpleType name="{n}"><xsd:restriction base="s:{n}"/></xsd:simpleType>' for n in (
                'ST_OnOff', 'ST_String', 'ST_HexColorRGB', 'ST_UnsignedDecimalNumber')) + '</xsd:schema>')
        open(f'{tmp}/{f}', 'w').write(s)
        ns_file[re.search(r'targetNamespace="([^"]+)"', s)[1]] = f
    for f in 'w14 w15 wps wpg wpc dsp wp14 asvg'.split():
        ns_file[re.search(r'targetNamespace="([^"]+)"', open(f'{ms}/{f}.xsd').read())[1]] = f + '.xsd'
    for f in 'w14 w15 wps wpg wpc dsp wp14 asvg'.split():
        s, seen = open(f'{ms}/{f}.xsd').read(), set()

        def imp(m):
            n = re.search(r'namespace="([^"]+)"', m[0])[1]
            if n in seen or n not in ns_file:
                return ''
            seen.add(n)
            return f'<xsd:import namespace="{n}" schemaLocation="{ns_file[n]}"/>'
        s = re.sub(r'<xsd:import[^>]*/>', imp, s)
        s = re.sub(r'<xsd:element ref="(wne:txbxContent)"[^>]*/>', '', s)
        if f == 'w14':  # types of the run effects are not global elements in the specification
            g = ''.join(f'<xsd:element name="{n}" type="{t}"/>' for n, t in re.findall(r'<xsd:element name="(\w+)" minOccurs="0" type="(CT_\w+)"', s) if n in (
                'glow shadow reflection textOutline textFill scene3d props3d ligatures numForm numSpacing stylisticSets cntxtAlts').split())
            s = s.replace('</xsd:schema>', g + '<xsd:element name="contentPart" type="xsd:anyType"/></xsd:schema>')
        open(f'{tmp}/{f}.xsd', 'w').write(s)
    all_ = ''.join(f'<xsd:import namespace="{n}" schemaLocation="{f}"/>' for n, f in ns_file.items())
    open(f'{tmp}/all.xsd', 'w').write(f'<xsd:schema xmlns:xsd="http://www.w3.org/2001/XMLSchema" xmlns:w="{W[1:-1]}" targetNamespace="urn:check">{all_}'
                                      '<xsd:element name="b"><xsd:complexType><xsd:sequence><xsd:any processContents="strict" maxOccurs="unbounded"/></xsd:sequence></xsd:complexType></xsd:element></xsd:schema>')
    for f in ('opc-contentTypes.xsd', 'opc-relationships.xsd'):
        open(f'{tmp}/{f}', 'w').write(open(f'{opc}/{f}', encoding='utf-8-sig').read())


def lint(tmp, xsd, name, root):
    p = f'{tmp}/x_{re.sub("[^A-Za-z0-9]", "_", name)}.xml'
    ET.ElementTree(root).write(p, encoding='utf-8')
    r = subprocess.run(['xmllint', '--nonet', '--noout', '--schema', f'{tmp}/{xsd}', p], capture_output=True, text=True)
    if r.returncode:
        seen = list(dict.fromkeys(re.sub(r'^\S+:(\d+): ', '', x) for x in r.stderr.splitlines() if 'fails to validate' not in x))
        for x in seen[:8]:
            err('schema', name, x[:420])
    return r.returncode == 0


def main():
    path = sys.argv[1]
    z = zipfile.ZipFile(path)
    if z.testzip():
        err('bad zip')
    t, nrel = package(z)
    print(f'{len(t)} XML parts parse, {len(z.namelist())} parts, {nrel} relationships')
    books = [n for n in z.namelist() if n.endswith('.xlsx')]
    bt = {n: package(zipfile.ZipFile(io.BytesIO(z.read(n))), n)[0] for n in books}
    ids(t)
    raw = b''.join(z.read(n) for n in z.namelist() if n.endswith(('.xml', '.rels')))
    for bad in ('\u2014'.encode(), b'/Users/', b'attachedTemplate', b'INCLUDE', b'vbaProject'):
        if bad in raw:
            err('found', bad)
    if len(sys.argv) > 2:
        with tempfile.TemporaryDirectory() as tmp:
            schemas(*sys.argv[2:5], tmp)
            ok, skipped, exts = 0, [], []
            jobs = []
            for n, x in t.items():
                if n.endswith('.rels'):
                    jobs.append((n, 'opc-relationships.xsd', x))
                elif n == '[Content_Types].xml':
                    jobs.append((n, 'opc-contentTypes.xsd', x))
                elif n in ('docProps/core.xml', 'customXml/item1.xml') or n.endswith('.svg'):
                    skipped.append(n)
                elif n.endswith(('commentsExtended.xml', 'people.xml')):
                    y = copy.deepcopy(x)
                    y.attrib.pop(MC + 'Ignorable', None)
                    jobs.append((n, 'all.xsd', y))
                else:
                    has = any(e.tag == MC + 'AlternateContent' for e in x.iter())
                    for choice in ((0, 1) if has else (0,)):
                        y = copy.deepcopy(x)
                        flatten(y, choice, exts)
                        jobs.append((n + (' choice' if choice else ' fallback' if has else ''), 'all.xsd', y))
            jobs += [(f'{b.split("/")[-1]} {n}', 'opc-relationships.xsd' if n.endswith('.rels') else 'opc-contentTypes.xsd' if n[0] == '[' else 'all.xsd', x) for b, tt in bt.items() for n, x in tt.items()]
            for n, s, x in jobs:
                ok += lint(tmp, s, n, x)
            print(f'schema: {ok} of {len(jobs)} documents valid; not validated: {", ".join(skipped)}')
            wrap = ET.Element('{urn:check}b')
            wrap.extend(exts)
            kinds = collections.Counter(e.tag.split('}')[1] for e in exts)
            print(f'extension elements ({len(exts)}): {"valid" if lint(tmp, "all.xsd", "extensions", wrap) else "NOT VALID"}: {dict(kinds)}')
    for e in errors:
        print('ERROR', e)
    print('result:', f'{len(errors)} errors' if errors else 'no errors')
    return bool(errors)


sys.exit(main())
