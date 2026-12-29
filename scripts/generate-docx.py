#!/usr/bin/env python3
"""Generate document-editor-ooxml-kitchen-sink-test.docx (standard library only, same bytes on every run).

Usage: python3 generate-docx.py [output.docx]
Element names and orders follow ECMA-376 (transitional), MS-DOCX and MS-ODRAWXML.
"""
import io, os, re, struct, sys, zipfile, zlib
from xml.sax.saxutils import escape

OUT = 'document-editor-ooxml-kitchen-sink-test.docx'
DATE = '2026-01-15T09:00:00Z'
# Page numbers shown in the contents, index and list of figures before the fields are updated.
# Measured in the LibreOffice PDF: h = headings, f = figures, t = tables, n = page count.
PG = {'h': ['ii', '1', '1', '1', '1', '1', '2', '2', '2', '3', '4', '4', '4', '6', '6', '6', '6', '7', '7', '7', '8', '9', '9', '9', '10', '10', '11', '13', '13', '13', '14', 'XV', '16', '17', '18', '19', '20', '21', '22', '22', '22', '22', '24', '25', '25', '25', '27', '27', '27', '28', '28', '29', '30', '32', '33', '34', '34', '34', '35', '36', '36', '37', '38', '38', '38', '38', '41', '43', '44'],
      'f': ['25', '27', '28', '28', '31', '32'], 't': ['9', '11'], 'n': 47}  # PG-END

NS = {
    'w': 'http://schemas.openxmlformats.org/wordprocessingml/2006/main',
    'r': 'http://schemas.openxmlformats.org/officeDocument/2006/relationships',
    'm': 'http://schemas.openxmlformats.org/officeDocument/2006/math',
    'wp': 'http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing',
    'a': 'http://schemas.openxmlformats.org/drawingml/2006/main',
    'pic': 'http://schemas.openxmlformats.org/drawingml/2006/picture',
    'c': 'http://schemas.openxmlformats.org/drawingml/2006/chart',
    'dgm': 'http://schemas.openxmlformats.org/drawingml/2006/diagram',
    'v': 'urn:schemas-microsoft-com:vml',
    'o': 'urn:schemas-microsoft-com:office:office',
    'w10': 'urn:schemas-microsoft-com:office:word',
    'mc': 'http://schemas.openxmlformats.org/markup-compatibility/2006',
    'w14': 'http://schemas.microsoft.com/office/word/2010/wordml',
    'w15': 'http://schemas.microsoft.com/office/word/2012/wordml',
    'wp14': 'http://schemas.microsoft.com/office/word/2010/wordprocessingDrawing',
    'wps': 'http://schemas.microsoft.com/office/word/2010/wordprocessingShape',
    'wpg': 'http://schemas.microsoft.com/office/word/2010/wordprocessingGroup',
    'wpc': 'http://schemas.microsoft.com/office/word/2010/wordprocessingCanvas',
    'dsp': 'http://schemas.microsoft.com/office/drawing/2008/diagram',
}
RT = NS['r']
XML = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
CM = 360000  # EMU per cm


def ns(*p):
    return ' '.join(f'xmlns:{k}="{NS[k]}"' for k in p)


WNS = ns('w', 'r', 'm', 'wp', 'a', 'pic', 'v', 'o', 'w10', 'mc', 'w14', 'w15', 'wp14', 'wps', 'wpg', 'wpc') + \
    ' mc:Ignorable="w14 w15 wp14"'

# ---------------------------------------------------------------- short notation for w: property elements
# 'b; sz=24; u=wave color=FF0000; tabs{tab=left pos=100}' -> <w:b/><w:sz w:val="24"/>...
_VAL = r'(?:"[^"]*"|[^\s;{}"]+)'
_ITEM = re.compile(r'(\w+)(=' + _VAL + r')?((?:\s+[\w:]+=' + _VAL + r')*)\s*(\{)?')
_GAP = re.compile(r'[\s;]*')


def items(s):
    def parse(i):
        out = []
        while True:
            i = _GAP.match(s, i).end()
            if i >= len(s):
                return out, i
            if s[i] == '}':
                return out, i + 1
            m = _ITEM.match(s, i)
            if not m:
                raise ValueError(s[i:i + 60])
            name, val, attrs, brace = m.groups()
            at = [('val', val[1:])] if val else []
            at += [tuple(x.split('=', 1)) for x in re.findall(r'[\w:]+=' + _VAL, attrs)]
            a = ''.join(f' {k if ":" in k else "w:" + k}="{v.strip(chr(34))}"' for k, v in at)
            i = m.end()
            if brace:
                kids, i = parse(i)
                out.append((name, f'<w:{name}{a}>' + ''.join(x for _, x in kids) + f'</w:{name}>'))
            else:
                out.append((name, f'<w:{name}{a}/>'))
    return parse(0)[0]


ORDER = {k: v.split() for k, v in {
    'rPr': 'rStyle rFonts b bCs i iCs caps smallCaps strike dstrike outline shadow emboss imprint noProof snapToGrid '
           'vanish webHidden color spacing w kern position sz szCs highlight u effect bdr shd fitText vertAlign rtl cs '
           'em lang eastAsianLayout specVanish oMath',
    'pPr': 'pStyle keepNext keepLines pageBreakBefore framePr widowControl numPr suppressLineNumbers pBdr shd tabs '
           'suppressAutoHyphens kinsoku wordWrap overflowPunct topLinePunct autoSpaceDE autoSpaceDN bidi '
           'adjustRightInd snapToGrid spacing ind contextualSpacing mirrorIndents suppressOverlap jc textDirection '
           'textAlignment textboxTightWrap outlineLvl divId cnfStyle',
    'tblPr': 'tblStyle tblpPr tblOverlap bidiVisual tblStyleRowBandSize tblStyleColBandSize tblW jc tblCellSpacing '
             'tblInd tblBorders shd tblLayout tblCellMar tblLook tblCaption tblDescription',
    'tcPr': 'cnfStyle tcW gridSpan hMerge vMerge tcBorders shd noWrap tcMar textDirection tcFitText vAlign hideMark',
    'trPr': 'cnfStyle divId gridBefore gridAfter wBefore wAfter cantSplit trHeight tblHeader tblCellSpacing jc hidden',
    'sectPr': 'headerReference footerReference footnotePr endnotePr type pgSz pgMar paperSrc pgBorders lnNumType '
              'pgNumType cols formProt vAlign noEndnote titlePg textDirection bidi rtlGutter docGrid',
}.items()}


def q(s, kind=None):
    it = items(s)
    if kind:
        it.sort(key=lambda x: ORDER[kind].index(x[0]))
    return ''.join(x for _, x in it)


def props(kind, s='', raw=''):
    x = q(s, kind) + raw
    return f'<w:{kind}>{x}</w:{kind}>' if x else ''


# ---------------------------------------------------------------- ids, parts, relationships
_n = {}


def uid(kind='mark', start=1):
    _n[kind] = _n.get(kind, start - 1) + 1
    return _n[kind]


parts = {}      # name -> bytes
overrides = {}  # name -> content type
rels = {'document': []}


def add(name, data, ctype=None):
    parts[name] = data.encode() if isinstance(data, str) else data
    if ctype:
        overrides[name] = ctype


def rel(rtype, target, src='document', external=False):
    lst = rels.setdefault(src, [])
    t = rtype if rtype.startswith('http') else f'{RT}/{rtype}'
    for i, x in enumerate(lst):
        if x == (t, target, external):
            return f'rId{i + 1}'
    lst.append((t, target, external))
    return f'rId{len(lst)}'


def rels_xml(lst):
    return XML + '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' + ''.join(
        f'<Relationship Id="rId{i + 1}" Type="{t}" Target="{escape(g)}"{" TargetMode=" + chr(34) + "External" + chr(34) if e else ""}/>'
        for i, (t, g, e) in enumerate(lst)) + '</Relationships>'


# ---------------------------------------------------------------- runs, paragraphs, tables
def R(t='', pr='', raw='', tag='t'):
    """Run. Tab and newline in the text become w:tab and w:br."""
    out = ''
    for x in re.split(r'([\t\n])', t):
        out += {'\t': '<w:tab/>', '\n': '<w:br/>', '': ''}.get(x, f'<w:{tag} xml:space="preserve">{escape(x)}</w:{tag}>')
    return f'<w:r>{props("rPr", pr, raw)}{out}</w:r>'


def X(xml, pr=''):
    return f'<w:r>{props("rPr", pr)}{xml}</w:r>'


def mix(c):
    return ''.join(x if x.startswith('<') else R(x) for x in c)


def P(*c, s='', pp='', rp='', raw=''):
    """Paragraph. s = style, pp = paragraph properties, rp = paragraph mark run properties, raw = after rPr."""
    pr = props('pPr', (f'pStyle={s}; ' if s else '') + pp, props('rPr', rp) + raw)
    return f'<w:p>{pr}{mix(c)}</w:p>'


def F(instr, res='', pr='', res_pr=None, lock=False, ff=''):
    """Complex field."""
    rp = pr if res_pr is None else res_pr
    b = f'<w:fldChar w:fldCharType="begin"{" w:fldLock=" + chr(34) + "1" + chr(34) if lock else ""}'
    b += f'>{ff}</w:fldChar>' if ff else '/>'
    return (X(b, pr) + X(f'<w:instrText xml:space="preserve"> {escape(instr)} </w:instrText>', pr) +
            X('<w:fldChar w:fldCharType="separate"/>', pr) + (res if res.startswith('<') else R(res, rp)) +
            X('<w:fldChar w:fldCharType="end"/>', pr))


def FS(instr, res):
    return f'<w:fldSimple w:instr=" {escape(instr, {chr(34): "&quot;"})} ">{R(res)}</w:fldSimple>'


def BM(name, content, extra=''):
    i = uid()
    return f'<w:bookmarkStart w:id="{i}" w:name="{name}"{extra}/>{content}<w:bookmarkEnd w:id="{i}"/>'


class C:
    def __init__(self, c='', pr='', span=1):
        self.c, self.pr, self.span = c, pr, span


def T(widths, rows, pr='', style='KsGrid', look='04A0', layout='fixed', raw='', cw=None):
    """Table. A row is a list of cells or (trPr, cells[, raw trPr])."""
    d = {k: v for k, v in (('tblStyle', style), ('tblW', None), ('tblLook', look))}
    have = {n for n, _ in items(pr)}
    base = [] if 'tblStyle' in have or not style else [f'tblStyle={style}']
    if 'tblW' not in have:
        base.append(f'tblW w={sum(widths)} type=dxa')
    if 'tblLayout' not in have:
        base.append(f'tblLayout type={layout}')
    b = int(look, 16)
    base.append(f'tblLook={look} firstRow={b >> 5 & 1} lastRow={b >> 6 & 1} firstColumn={b >> 7 & 1} '
                f'lastColumn={b >> 8 & 1} noHBand={b >> 9 & 1} noVBand={b >> 10 & 1}')
    out = '<w:tbl>' + props('tblPr', '; '.join(base) + '; ' + pr, raw) + '<w:tblGrid>' + ''.join(
        f'<w:gridCol w:w="{w}"/>' for w in widths) + '</w:tblGrid>'
    for row in rows:
        if isinstance(row, str):
            out += row
            continue
        trpr, cells, trraw = (row + ('',))[:3] if isinstance(row, tuple) else ('', row, '')
        g = re.search(r'gridBefore=(\d+)', trpr)
        col = int(g.group(1)) if g else 0
        out += '<w:tr>' + props('trPr', trpr, trraw)
        for c in cells:
            c = c if isinstance(c, C) else C(c)
            w = sum(widths[col:col + c.span])
            col += c.span
            body = c.c if c.c.startswith(('<w:p>', '<w:tbl>', '<w:p ', '<w:sdt>')) else P(*([c.c] if c.c else []), s='TableText')
            tail = c.pr if isinstance(c.pr, tuple) else (c.pr, '')
            out += '<w:tc>' + props('tcPr', f'tcW w={w} type=dxa' + (f'; gridSpan={c.span}' if c.span > 1 else '') +
                                    '; ' + tail[0], tail[1]) + body + '</w:tc>'
        out += '</w:tr>'
    return out + '</w:tbl>'


body, heads, figs, tabs_, xe = [], [], [], [], []
features = 0
_h = [0, 0]


def B(*x):
    body.extend(x)


def xe_field(t):
    return X('<w:fldChar w:fldCharType="begin"/>', 'vanish') + X(
        f'<w:instrText xml:space="preserve"> XE "{t}" </w:instrText>', 'vanish') + X('<w:fldChar w:fldCharType="end"/>', 'vanish')


def head(level, title):
    if level == 1:
        _h[0] += 1
        _h[1] = 0
    else:
        _h[1] += 1
    num = f'{_h[0]}' if level == 1 else f'{_h[0]}.{_h[1]}'
    mark = f'_Toc{26000000 + len(heads) + 1}'
    heads.append((level, num, title, mark))
    B(P(BM(mark, R(title)), s=f'Heading{level}'))


def H1(title, feats, *index):
    """Chapter: heading, grey line that names the features, index entries."""
    global features
    fl = [x.strip() for x in feats.split(';') if x.strip()]
    features += len(fl)
    head(1, title)
    for t in index:
        xe.append((t, len(heads) - 1))
    B(P(R('Covers: ' + ', '.join(fl)), *[xe_field(t) for t in index], s='Covers'))


def H2(title):
    head(2, title)


def CAP(kind, text, name=None):
    lst = figs if kind == 'Figure' else tabs_
    mark = f'_Toc{27000000 if kind == "Figure" else 28000000}'[:-3] + f'{len(lst) + 1:03d}'
    lst.append((text, mark))
    lab = R(f'{kind} ') + F(f'SEQ {kind} \\* ARABIC', str(len(lst)))
    if name:
        lab = BM(name, lab)
    return P(BM(mark, lab + R(': ' + text)), s='Caption', pp='keepNext' if kind == 'Table' else '')


def pg(key, i):
    return PG[key][i] if i < len(PG[key]) else '1'


# ---------------------------------------------------------------- pictures: one shape list, drawn as PNG and as SVG
def png(w, h, shapes, bg=None, ss=2):
    rows = []
    for y in range(h):
        row = bytearray([0])
        for x in range(w):
            acc = [0, 0, 0, 0]
            for sy in range(ss):
                for sx in range(ss):
                    px, py, col = x + (sx + .5) / ss, y + (sy + .5) / ss, bg
                    for s in shapes:
                        if s[0] == 'rect':
                            hit = s[1] <= px < s[1] + s[3] and s[2] <= py < s[2] + s[4]
                        elif s[0] == 'circle':
                            hit = (px - s[1]) ** 2 + (py - s[2]) ** 2 <= s[3] ** 2
                        else:
                            hit, p = False, s[1]
                            for k in range(len(p)):
                                (x1, y1), (x2, y2) = p[k - 1], p[k]
                                if (y1 > py) != (y2 > py) and px < (x2 - x1) * (py - y1) / (y2 - y1) + x1:
                                    hit = not hit
                        if hit:
                            col = s[-1]
                    if col:
                        for k in range(3):
                            acc[k] += int(col[2 * k:2 * k + 2], 16)
                        acc[3] += 1
            n = acc[3]
            row += bytes([acc[0] // n, acc[1] // n, acc[2] // n, 255 * n // (ss * ss)] if n else [0, 0, 0, 0])
        rows.append(bytes(row))

    def ch(t, d):
        return struct.pack('>I', len(d)) + t + d + struct.pack('>I', zlib.crc32(t + d))
    return b'\x89PNG\r\n\x1a\n' + ch(b'IHDR', struct.pack('>IIBBBBB', w, h, 8, 6, 0, 0, 0)) + \
        ch(b'pHYs', struct.pack('>IIB', 3780, 3780, 1)) + ch(b'IDAT', zlib.compress(b''.join(rows), 9)) + ch(b'IEND', b'')


def svg(w, h, shapes, bg=None):
    o = f'<svg xmlns="http://www.w3.org/2000/svg" width="{w}" height="{h}" viewBox="0 0 {w} {h}">'
    if bg:
        o += f'<rect width="{w}" height="{h}" fill="#{bg}"/>'
    for s in shapes:
        if s[0] == 'rect':
            o += f'<rect x="{s[1]}" y="{s[2]}" width="{s[3]}" height="{s[4]}" fill="#{s[5]}"/>'
        elif s[0] == 'circle':
            o += f'<circle cx="{s[1]}" cy="{s[2]}" r="{s[3]}" fill="#{s[4]}"/>'
        else:
            o += '<polygon points="' + ' '.join(f'{x},{y}' for x, y in s[1]) + f'" fill="#{s[2]}"/>'
    return o + '</svg>'


SINK = [('rect', 0, 150, 240, 10, 'C9D3DC'), ('rect', 20, 80, 200, 70, '8FA3B5'), ('rect', 32, 80, 176, 58, 'E8EEF3'),
        ('circle', 120, 126, 7, '51616F'), ('rect', 112, 22, 12, 58, '51616F'), ('rect', 112, 22, 52, 12, '51616F'),
        ('rect', 152, 22, 12, 24, '51616F'), ('circle', 158, 60, 5, '3B8ED0'), ('circle', 158, 74, 4, '3B8ED0'),
        ('rect', 96, 70, 44, 10, '51616F'), ('circle', 60, 100, 10, 'F2A33A'), ('circle', 80, 112, 7, 'F2A33A')]
HILLS = [('circle', 180, 45, 24, 'F9D85E'), ('poly', [(0, 160), (0, 100), (70, 60), (150, 160)], '4E8F63'),
         ('poly', [(70, 160), (160, 85), (240, 130), (240, 160)], '2F6B4A'), ('rect', 40, 112, 28, 26, 'C2553F'),
         ('poly', [(34, 112), (54, 94), (74, 112)], '7A2F22')]
STAR = [('poly', [(60, 2), (75, 42), (118, 44), (84, 70), (96, 112), (60, 88), (24, 112), (36, 70), (2, 44), (45, 42)], 'D9822B')]


def gif(w, h, f):
    """GIF without real compression: a clear code before the code size would grow."""
    pal = b''.join(bytes.fromhex(c) for c in ('FFFFFF', '2E6E9E', 'D9822B', '4E8F63')) + bytes(3 * 124)
    codes, n = [], 0
    for y in range(h):
        for x in range(w):
            if n % 120 == 0:
                codes.append(128)
            codes.append(f(x, y))
            n += 1
    codes.append(129)
    data = bytes(codes)
    blocks = b''.join(bytes([len(data[i:i + 255])]) + data[i:i + 255] for i in range(0, len(data), 255))
    return b'GIF89a' + struct.pack('<HHBBB', w, h, 0xF6, 0, 0) + pal + b',' + struct.pack('<HHHHB', 0, 0, w, h, 0) + \
        b'\x07' + blocks + b'\0;'


def jpeg(bw, bh, f):
    """Baseline JPEG with one flat colour per 8x8 block (DC coefficients only)."""
    bits, prev = '', [0, 0, 0]
    for y in range(bh):
        for x in range(bw):
            r, g, b = f(x, y)
            ycc = (.299 * r + .587 * g + .114 * b - 128, -.1687 * r - .3313 * g + .5 * b, .5 * r - .4187 * g - .0813 * b)
            for k, v in enumerate(ycc):
                v = max(-128, min(127, round(v)))
                d, prev[k] = v - prev[k], v
                n = abs(d).bit_length()
                bits += f'{n:04b}' + (f'{d if d > 0 else d + (1 << n) - 1:0{n}b}' if n else '') + '0'
    bits += '1' * (-len(bits) % 8)
    scan = bytes(int(bits[i:i + 8], 2) for i in range(0, len(bits), 8)).replace(b'\xff', b'\xff\0')

    def seg(m, d):
        return b'\xff' + bytes([m]) + struct.pack('>H', len(d) + 2) + d
    comp = b''.join(bytes([i, 0x11, 0]) for i in (1, 2, 3))
    return b'\xff\xd8' + seg(0xE0, b'JFIF\0\1\1\1\0\x60\0\x60\0\0') + seg(0xDB, b'\0' + b'\x08' * 64) + \
        seg(0xC0, struct.pack('>BHHB', 8, bh * 8, bw * 8, 3) + comp) + \
        seg(0xC4, b'\0' + bytes([0, 0, 0, 10] + [0] * 12) + bytes(range(10))) + \
        seg(0xC4, b'\x10' + bytes([1] + [0] * 15) + b'\0') + \
        seg(0xDA, b'\3\1\0\2\0\3\0\0\x3f\0') + scan + b'\xff\xd9'


def emf(w, h):
    """EMF: a filled rectangle, an ellipse and a line, in 1/100 mm frame units (w, h in pixels at 96 dpi)."""
    def rec(t, *v):
        d = struct.pack(f'<{len(v)}i', *v)
        return struct.pack('<II', t, len(d) + 8) + d
    rs = [rec(39, 1, 0, 0x00C8E6F5, 0), rec(37, 1), rec(43, 2, 2, w - 3, h - 3), rec(39, 2, 0, 0x002B82D9, 0), rec(37, 2),
          rec(42, w // 4, h // 6, w * 3 // 4, h * 5 // 6), rec(27, 2, h - 3), rec(54, w - 3, 2), rec(14, 0, 16, 20)]
    b = b''.join(rs)
    hd = struct.pack('<II4i4iIIIIHHIII2i2i', 1, 88, 0, 0, w - 1, h - 1, 0, 0, round(w * 26.4583), round(h * 26.4583),
                     0x464D4520, 0x10000, 88 + len(b), len(rs) + 1, 3, 0, 0, 0, 0, 1920, 1080, 508, 286)
    return hd + b


def media(name, data):
    add(f'word/media/{name}', data)
    return f'media/{name}'


IMG = {
    'sink': media('image1.png', png(240, 160, SINK, 'F7F3EA')), 'sinksvg': media('image2.svg', svg(240, 160, SINK, 'F7F3EA')),
    'hills': media('image3.png', png(240, 160, HILLS, 'BFE0F2')), 'star': media('image4.png', png(120, 116, STAR)),
    'bullet': media('image5.png', png(16, 16, [('circle', 8, 8, 7, 'D9822B'), ('circle', 8, 8, 3, 'FFFFFF')])),
    'jpeg': media('image6.jpeg', jpeg(24, 16, lambda x, y: (40 + 9 * x, 90 + 9 * y, 200 - 7 * x))),
    'gif': media('image7.gif', gif(96, 64, lambda x, y: (x // 16 + y // 16) % 4)),
    'emf': media('image8.emf', emf(160, 100)),
}


# ---------------------------------------------------------------- DrawingML
def fill(c):
    if not c:
        return '<a:noFill/>'
    if c.startswith('<'):
        return c
    return f'<a:solidFill><a:{"srgbClr" if re.fullmatch("[0-9A-F]{6}", c) else "schemeClr"} val="{c}"/></a:solidFill>'


def ln(c, w=1, extra=''):
    return f'<a:ln w="{round(w * 12700)}">{fill(c)}{extra}</a:ln>'


SQ = '<wp:wrapSquare wrapText="bothSides"/>'
POLY = '<wp:wrapPolygon edited="0"><wp:start x="10800" y="0"/>' + ''.join(
    f'<wp:lineTo x="{x}" y="{y}"/>' for x, y in ((13500, 7800), (21600, 8200), (15100, 13000), (17300, 21600), (10800, 16400),
                                               (4300, 21600), (6500, 13000), (0, 8200), (8100, 7800), (10800, 0))) + '</wp:wrapPolygon>'
WRAP = {'square': SQ, 'left': '<wp:wrapSquare wrapText="left"/>', 'largest': '<wp:wrapSquare wrapText="largest"/>',
        'tight': f'<wp:wrapTight wrapText="bothSides">{POLY}</wp:wrapTight>',
        'through': f'<wp:wrapThrough wrapText="bothSides">{POLY}</wp:wrapThrough>',
        'topbottom': '<wp:wrapTopAndBottom/>', 'none': '<wp:wrapNone/>'}


def pos(axis, frm, v):
    v = f'<wp:align>{v}</wp:align>' if isinstance(v, str) else f'<wp:posOffset>{round(v * CM)}</wp:posOffset>'
    return f'<wp:position{axis} relativeFrom="{frm}">{v}</wp:position{axis}>'


def drawing(uri, inner, w, h, name, descr='', anchor=None, link=''):
    """w, h in cm. anchor = dict(x, y, hf, vf, wrap, behind, rel) or None for an inline drawing."""
    i = uid('docPr')
    ext = f'<wp:extent cx="{round(w * CM)}" cy="{round(h * CM)}"/><wp:effectExtent l="0" t="0" r="0" b="0"/>'
    dp = f'<wp:docPr id="{i}" name="{name} {i}"' + (f' descr="{escape(descr)}"' if descr else '') + \
        (f'>{link}</wp:docPr>' if link else '/>') + '<wp:cNvGraphicFramePr/>'
    g = f'<a:graphic><a:graphicData uri="{uri}">{inner}</a:graphicData></a:graphic>'
    if anchor is None:
        return f'<w:drawing><wp:inline distT="0" distB="0" distL="0" distR="0">{ext}{dp}{g}</wp:inline></w:drawing>'
    a = dict(x='left', y=0.0, hf='column', vf='paragraph', wrap='square', behind=0, rel='')
    a.update(anchor)
    return (f'<w:drawing><wp:anchor distT="45720" distB="45720" distL="114300" distR="114300" simplePos="0" '
            f'relativeHeight="{251658240 + i * 1024}" behindDoc="{a["behind"]}" locked="0" layoutInCell="1" allowOverlap="1">'
            f'<wp:simplePos x="0" y="0"/>{pos("H", a["hf"], a["x"])}{pos("V", a["vf"], a["y"])}{ext}{WRAP[a["wrap"]]}{dp}{g}'
            f'{a["rel"]}</wp:anchor></w:drawing>')


def picxml(img, w, h, name='Picture', crop='', eff='', sp='', rot=0, flip='', svgimg=None, geom='rect', src='document', i=None):
    e = ''
    if svgimg:
        e = ('<a:extLst><a:ext uri="{96DAC541-7B7A-43D3-8B79-37D633B846F1}"><asvg:svgBlip '
             'xmlns:asvg="http://schemas.microsoft.com/office/drawing/2016/SVG/main" '
             f'r:embed="{rel("image", IMG[svgimg], src)}"/></a:ext></a:extLst>')
    return (f'<pic:pic xmlns:pic="{NS["pic"]}"><pic:nvPicPr><pic:cNvPr id="{i or uid("docPr")}" name="{name}"/><pic:cNvPicPr>'
            f'<a:picLocks noChangeAspect="1"/></pic:cNvPicPr></pic:nvPicPr><pic:blipFill><a:blip r:embed="{rel("image", IMG[img], src)}">'
            f'{eff}{e}</a:blip>{crop}<a:stretch><a:fillRect/></a:stretch></pic:blipFill><pic:spPr>'
            f'<a:xfrm{f" rot={chr(34)}{rot * 60000}{chr(34)}" if rot else ""}{flip}><a:off x="0" y="0"/>'
            f'<a:ext cx="{round(w * CM)}" cy="{round(h * CM)}"/></a:xfrm><a:prstGeom prst="{geom}"><a:avLst/></a:prstGeom>{sp}'
            '</pic:spPr></pic:pic>')


def PIC(img, w, h, descr='', anchor=None, link='', **k):
    return X(drawing(NS['pic'], picxml(img, w, h, **k), w, h, 'Picture', descr, anchor, link))


def sppr(geom, w, h, f, l, x=0.0, y=0.0, rot=0, extra='', av='', flip=''):
    g = geom if geom.startswith('<') else f'<a:prstGeom prst="{geom}"><a:avLst>{av}</a:avLst></a:prstGeom>'
    return (f'<wps:spPr><a:xfrm{f" rot={chr(34)}{rot * 60000}{chr(34)}" if rot else ""}{flip}><a:off x="{round(x * CM)}" y="{round(y * CM)}"/>'
            f'<a:ext cx="{round(w * CM)}" cy="{round(h * CM)}"/></a:xfrm>{g}{fill(f)}{l}{extra}</wps:spPr>')


def wsp(geom, w, h, text='', f='accent1', l=None, bodypr='', child=None, linked=None, tid=None, cxn=False, inset=True, **k):
    """wps:wsp. child = shape name when it sits in a group or canvas. text = plain text or paragraphs."""
    l = ln('tx2', .75) if l is None else l
    nv = f'<wps:cNvPr id="{uid("docPr")}" name="{child}"/>' if child else ''
    nv += '<wps:cNvCnPr/>' if cxn else ('<wps:cNvSpPr txBox="1"/>' if geom == 'rect' and text.startswith('<') else '<wps:cNvSpPr/>')
    tx = ''
    if linked:
        tx = f'<wps:linkedTxbx id="{linked}" seq="1"/>'
    elif text:
        t = text if text.startswith('<') else P(R(text, 'sz=15'), s='ShapeText')
        tx = f'<wps:txbx{f" id={chr(34)}{tid}{chr(34)}" if tid else ""}><w:txbxContent>{t}</w:txbxContent></wps:txbx>'
    ins = 'lIns="36000" tIns="36000" rIns="36000" bIns="36000" anchor="ctr"' if inset else ''
    bp = bodypr or f'<wps:bodyPr rot="0" vert="horz" wrap="square" {ins}><a:noAutofit/></wps:bodyPr>'
    return f'<wps:wsp>{nv}{sppr(geom, w, h, f, l, **k)}{tx}{bp}</wps:wsp>'


def vml(geom, w, h, text='', f='#DCE9F2', style='', tb=''):
    tag = {'ellipse': 'oval', 'roundRect': 'roundrect'}.get(geom, 'rect')
    t = text if text.startswith('<') else (P(R(text, 'sz=15'), s='ShapeText') if text else '')
    t = f'<v:textbox inset="1mm,1mm,1mm,1mm"{tb}><w:txbxContent>{t}</w:txbxContent></v:textbox>' if t or tb else ''
    return (f'<v:{tag} id="ks_vml{uid("vml")}" style="{style}width:{w * 28.3465:.1f}pt;height:{h * 28.3465:.1f}pt;'
            f'v-text-anchor:middle" fillcolor="{f}" strokecolor="#22384F" strokeweight=".75pt">{t}</v:{tag}>')


def AC(choice, fallback, req='wps', pr=''):
    return X(f'<mc:AlternateContent><mc:Choice Requires="{req}">{choice}</mc:Choice><mc:Fallback>{fallback}</mc:Fallback></mc:AlternateContent>', pr)


def SH(geom, w, h, text='', anchor=None, descr='', vtext=None, vtb='', **k):
    """Shape as DrawingML with a VML fallback."""
    st = ''
    if anchor:
        st = f'position:absolute;margin-left:{anchor.get("x", 0) * 28.3465 if not isinstance(anchor.get("x", 0), str) else 0:.1f}pt;' \
             f'margin-top:{anchor.get("y", 0) * 28.3465 if not isinstance(anchor.get("y", 0), str) else 0:.1f}pt;z-index:{uid("z")};'
    return AC(drawing(NS['wps'], wsp(geom, w, h, text, **k), w, h, 'Shape', descr, anchor),
              '<w:pict>' + vml(geom, w, h, text if vtext is None else vtext, style=st, tb=vtb) + '</w:pict>')


# ---------------------------------------------------------------- notes, comments, sections
notes = {'footnote': [], 'endnote': []}


def note(kind, text, mark=None):
    i = len(notes[kind]) + 1
    st = 'FootnoteReference' if kind == 'footnote' else 'EndnoteReference'
    st2 = 'FootnoteText' if kind == 'footnote' else 'EndnoteText'
    ref = R(mark, f'rStyle={st}') if mark else X(f'<w:{kind}Ref/>', f'rStyle={st}')
    extra = text if isinstance(text, list) else [text]
    ps = ''.join(P(*([ref, ' '] if k == 0 and not x.startswith('<w:tbl') else []), x, s=st2) for k, x in enumerate(extra))
    notes[kind].append(f'<w:{kind} w:id="{i}">{ps}</w:{kind}>')
    if mark:
        return X(f'<w:{kind}Reference w:customMarkFollows="1" w:id="{i}"/><w:t>{mark}</w:t>', f'rStyle={st}')
    return X(f'<w:{kind}Reference w:id="{i}"/>', f'rStyle={st}')


comments = []


def CR(content, text, author='Alice Example', parent=None, done=0):
    """Comment range around content; returns xml. parent = index of the comment this one replies to."""
    i = len(comments)
    pid = f'{0x10000000 + i:08X}'
    paras = text if isinstance(text, list) else [text]
    x = ''.join(
        f'<w:p w14:paraId="{pid if k == len(paras) - 1 else f"{0x20000000 + i * 16 + k:08X}"}" w14:textId="77777777">'
        + props('pPr', 'pStyle=CommentText') + (X('<w:annotationRef/>', 'rStyle=CommentReference') if k == 0 else '') +
        (t if t.startswith('<') else R(t)) + '</w:p>' for k, t in enumerate(paras))
    comments.append((i, author, x, pid, parent, done))
    return f'<w:commentRangeStart w:id="{i}"/>{content}<w:commentRangeEnd w:id="{i}"/>' + \
        X(f'<w:commentReference w:id="{i}"/>', 'rStyle=CommentReference')


def TA(author='Alice Example', day=15):
    return f'w:id="{uid()}" w:author="{author}" w:date="2026-01-{day}T09:00:00Z"'


def INS(c, author='Alice Example'):
    return f'<w:ins {TA(author)}>{c if c.startswith("<") else R(c)}</w:ins>'


def DEL(t, author='Alice Example', pr=''):
    return f'<w:del {TA(author)}>{R(t, pr, tag="delText")}</w:del>'


hdrs = {}


def HF(key, kind, xml, r=None):
    """Header or footer part; returns the reference attributes for sectPr."""
    n, tag = len(hdrs) + 1, {'header': 'hdr', 'footer': 'ftr'}[kind]
    name = f'{kind}{n}.xml'
    hdrs[key] = f'{kind}Reference type=%s r:id={rel(kind, name)}'
    add(f'word/{name}', XML + f'<w:{tag} {WNS}>{xml}</w:{tag}>',
        f'application/vnd.openxmlformats-officedocument.wordprocessingml.{kind}+xml')
    if r:
        rels[name] = r


PAGE = 'pgSz w=11906 h=16838; pgMar top=1417 right=1134 bottom=1134 left=1134 header=709 footer=567 gutter=0'


def sect(s='', hf=None, page=PAGE):
    """Section properties. hf = 'default=key first=key even=key'."""
    refs = '; '.join(hdrs[k] % t for t, k in (x.split('=') for x in (hf or '').split()))
    have = {n for n, _ in items(s)}
    if 'cols' not in have:
        s += '; cols space=708'
    if 'docGrid' not in have:
        s += '; docGrid linePitch=360'
    x = q('; '.join((refs, page, s)), 'sectPr')
    return f'<w:sectPr>{x}</w:sectPr>'


def SEC(s='', hf=None, page=PAGE, text=None):
    """Paragraph that ends a section."""
    B(P(*([text] if text else []), s='SectionEnd', raw=sect(s, hf, page)))


# ---------------------------------------------------------------- numbering
absnums, nums = [], []


def L(fmt, text, left=360, hang=360, start=1, jc='left', suff='', pstyle='', rpr='', lgl=False, restart=None, pic=False, ppr=''):
    f = f'<w:numFmt w:val="{fmt}"/>'
    if ',' in fmt:
        f = (f'<mc:AlternateContent><mc:Choice Requires="w14"><w:numFmt w:val="custom" w:format="{fmt}"/></mc:Choice>'
             '<mc:Fallback><w:numFmt w:val="decimal"/></mc:Fallback></mc:AlternateContent>')
    return (f'<w:start w:val="{start}"/>{f}' + (f'<w:lvlRestart w:val="{restart}"/>' if restart is not None else '') +
            (f'<w:pStyle w:val="{pstyle}"/>' if pstyle else '') + ('<w:isLgl/>' if lgl else '') +
            (f'<w:suff w:val="{suff}"/>' if suff else '') + f'<w:lvlText w:val="{escape(text)}"/>' +
            ('<w:lvlPicBulletId w:val="0"/>' if pic else '') + f'<w:lvlJc w:val="{jc}"/>' +
            props('pPr', f'ind left={left} hanging={hang}; {ppr}') + props('rPr', rpr))


def NUM(levels, kind='multilevel', extra='', attrs=''):
    a = len(absnums)
    absnums.append(f'<w:abstractNum w:abstractNumId="{a}"{attrs}><w:nsid w:val="{0x1A000000 + a * 4097:08X}"/>'
                   f'<w:multiLevelType w:val="{kind}"/><w:tmpl w:val="{0x2B000000 + a * 4099:08X}"/>{extra}' +
                   ''.join(f'<w:lvl w:ilvl="{i}">{x}</w:lvl>' for i, x in enumerate(levels)) + '</w:abstractNum>')
    return num(a)


def num(a, over=''):
    nums.append(f'<w:num w:numId="{len(nums) + 1}"><w:abstractNumId w:val="{a}"/>{over}</w:num>')
    return len(nums)


N_HEAD = NUM([L('decimal', '%1', 567, 567, pstyle='Heading1'), L('decimal', '%1.%2', 709, 709, pstyle='Heading2'),
              L('decimal', '%1.%2.%3', 851, 851, pstyle='Heading3')] +
             [L('decimal', '.'.join(f'%{k}' for k in range(1, n + 1)), 1000 + 150 * n, 1000 + 150 * n) for n in range(4, 10)])
N_BUL = NUM([L('bullet', '\uf0b7', 425, 425, rpr='rFonts ascii=Symbol hAnsi=Symbol hint=default'),
             L('bullet', 'o', 850, 425, rpr='rFonts ascii="Courier New" hAnsi="Courier New" cs="Courier New" hint=default'),
             L('bullet', '\uf0a7', 1275, 425, rpr='rFonts ascii=Wingdings hAnsi=Wingdings hint=default'),
             L('bullet', '\u2013', 1700, 425, rpr='rFonts ascii=Arial hAnsi=Arial cs=Arial; color=C2553F')], 'hybridMultilevel')
N_MULTI = NUM([L('decimal', '%1.', 425, 425, rpr='b; color=2E6E9E'), L('lowerLetter', '%2)', 850, 425),
               L('lowerRoman', '%3.', 1275, 425, jc='right'), L('decimal', '(%4)', 1700, 425), L('upperLetter', '%5.', 2125, 425),
               L('upperRoman', '%6.', 2550, 425), L('ordinal', '%7', 2975, 425), L('decimalZero', '%8', 3400, 425),
               L('lowerLetter', '%9%9', 3825, 425)])
A_MULTI = len(absnums) - 1
N_RESTART = num(A_MULTI, '<w:lvlOverride w:ilvl="0"><w:startOverride w:val="1"/></w:lvlOverride>')
N_FIVE = num(A_MULTI, '<w:lvlOverride w:ilvl="0"><w:startOverride w:val="5"/></w:lvlOverride>')
N_OVER = num(A_MULTI, '<w:lvlOverride w:ilvl="0"><w:lvl w:ilvl="0">' + L('upperRoman', 'Step %1:', 1134, 1134, rpr='i; color=4E8F63') +
             '</w:lvl></w:lvlOverride>')
N_LEGAL = NUM([L('upperRoman', 'Article %1.', 0, 0, suff='space', rpr='b'), L('decimalZero', 'Section %1.%2', 0, 0, suff='space', lgl=True),
               L('lowerLetter', '(%3)', 720, 432), L('lowerRoman', '(%4)', 1152, 432, restart=2), L('decimal', '%5)', 1584, 432)])
N_PIC = NUM([L('bullet', '\uf0b7', 425, 425, pic=True, rpr='rFonts ascii=Symbol hAnsi=Symbol hint=default; color=auto')], 'hybridMultilevel')
N_SUFF = NUM([L('decimal', '%1:', 0, 0, suff='nothing'), L('decimal', '%2 =', 0, 0, suff='space'),
              L('decimal', '[%3]', 1000, 1000, suff='tab', ppr='tabs{tab=num pos=1000}')])
NUM([L('decimalZero', 'S%1', 567, 567, rpr='b'), L('lowerLetter', 'S%1%2', 1134, 567)], extra='<w:styleLink w:val="KsListStyle"/>')
N_LSTYLE = len(nums)
absnums.append(f'<w:abstractNum w:abstractNumId="{len(absnums)}"><w:nsid w:val="1AFF0001"/><w:multiLevelType w:val="multilevel"/>'
               '<w:tmpl w:val="2BFF0001"/><w:numStyleLink w:val="KsListStyle"/></w:abstractNum>')
N_LINK = num(len(absnums) - 1)
FMTS = ('decimal decimalZero upperRoman lowerRoman upperLetter lowerLetter ordinal cardinalText ordinalText numberInDash hex chicago '
        'decimalEnclosedCircle decimalEnclosedParen decimalEnclosedFullstop decimalFullWidth aiueoFullWidth irohaFullWidth '
        'japaneseCounting chineseCounting ideographTraditional koreanDigital ganada chosung hebrew1 hebrew2 arabicAlpha arabicAbjad '
        'thaiLetters thaiNumbers hindiNumbers hindiVowels russianLower russianUpper vietnameseCounting').split()
N_FMT = {f: NUM([L(f, '%1', 567, 567)], 'singleLevel') for f in FMTS}
N_FMT['001, 002, 003, ...'] = NUM([L('001, 002, 003, ...', '%1', 567, 567)], 'singleLevel')


def LI(t, n, lvl=0, pp='', **k):
    return P(*(t if isinstance(t, (list, tuple)) else [t]), s='ListParagraph', pp=f'numPr{{ilvl={lvl}; numId={n}}}; {pp}', **k)


# ---------------------------------------------------------------- headers and footers
def ftr(left):
    return P(R(left), X('<w:ptab w:relativeTo="margin" w:alignment="center" w:leader="none"/>'), R('Page '), F('PAGE', '1'), R(' of '),
             F('NUMPAGES', str(PG['n'])), X('<w:ptab w:relativeTo="margin" w:alignment="right" w:leader="none"/>'),
             FS('STYLEREF "Heading 1" \\n', '1'), s='Footer')


HF('h', 'header', P('OOXML kitchen-sink test\t\t', F('STYLEREF "Heading 1"', 'Chapter title'), s='Header'))
HF('he', 'header', P(F('STYLEREF "Heading 1"', 'Chapter title'), '\t\tEven page header', s='Header'))
HF('hf', 'header', P('First page header, only on the title page', s='Header', pp='jc=center; pBdr{bottom=single sz=8 space=4 color=D9822B}'))
HF('f', 'footer', ftr('Odd page footer'))
HF('fe', 'footer', ftr('Even page footer'))
HF('ff', 'footer', ftr('First page footer'))
STD = 'default=h even=he default=f even=fe'
rels['hp'] = []
_hp = P(PIC('star', .9, .87, 'Star in the header', src='hp'), ' Header with a picture and a table', s='Header') + \
    T([5000, 5000], [['Left cell', C(P('Right cell', s='TableText', pp='jc=right'))]], style='TableNormal',
      pr='tblBorders{bottom=single sz=6 space=0 color=808080}') + P(s='Header')
HF('hp', 'header', _hp, rels.pop('hp'))
WM = ('<v:shapetype id="_x0000_t136" coordsize="21600,21600" o:spt="136" adj="10800" path="m@7,l@8,m@5,21600l@6,21600e"><v:formulas>' +
      ''.join(f'<v:f eqn="{e}"/>' for e in ('sum #0 0 10800', 'prod #0 2 1', 'sum 21600 0 @1', 'sum 0 0 @2', 'sum 21600 0 @3',
                                          'if @0 @3 0', 'if @0 21600 @1', 'if @0 0 @2', 'if @0 @4 21600', 'mid @5 @6', 'mid @8 @5',
                                          'mid @7 @8', 'mid @6 @7', 'sum @6 0 @5')) +
      '</v:formulas><v:path textpathok="t" o:connecttype="custom" o:connectlocs="@9,0;@10,10800;@11,21600;@12,10800" '
      'o:connectangles="270,180,90,0"/><v:textpath on="t" fitshape="t"/><v:handles><v:h position="#0,bottomRight" xrange="6629,14971"/>'
      '</v:handles><o:lock v:ext="edit" text="t" shapetype="t"/></v:shapetype>')


def wordart(text, w, h, style, f='#C0C0C0', sid=None, extra=''):
    return (f'<v:shape id="{sid or f"ks_vml{uid("vml")}"}" type="#_x0000_t136" style="{style}width:{w}pt;height:{h}pt" fillcolor="{f}" '
            f'stroked="f">{extra}<v:textpath style="font-family:&quot;Arial&quot;;font-size:1pt" string="{text}"/></v:shape>')


HF('hw', 'header', P('Header with a watermark', X('<w:pict>' + WM + wordart(
    'KITCHEN SINK', 440, 110, 'position:absolute;margin-left:0;margin-top:0;rotation:315;z-index:-251650048;'
    'mso-position-horizontal:center;mso-position-horizontal-relative:margin;mso-position-vertical:center;'
    'mso-position-vertical-relative:margin;', sid='PowerPlusWaterMarkObject1', extra='<v:fill opacity=".5"/>') + '</w:pict>'), s='Header'))

# ================================================================ content
LOREM = ('Water runs down the drain while the kettle hums, and every plate in the rack waits for its turn. A long shelf holds the '
         'cups, the bowls and three wooden spoons that nobody has used since the spring. ')
DATA_ID = '{4B495443-0000-4000-8000-000000000001}'
BIB_ID = '{4B495443-0000-4000-8000-000000000002}'
CORE_ID = '{6C3C8BC8-F283-45AE-878A-BAB7291924A1}'
DOC_TITLE = 'OOXML kitchen-sink test: Document Editor'


def SDT(content, kind='', title='', tag='', extra='', bind=None, plc=False, lock='', raw15=''):
    """Content control. kind = the type element. bind = (xpath, store id, prefix mappings)."""
    x = (f'<w:alias w:val="{escape(title)}"/>' if title else '') + (f'<w:tag w:val="{tag}"/>' if tag else '') + \
        f'<w:id w:val="{910000000 + uid("sdt")}"/>' + (f'<w:lock w:val="{lock}"/>' if lock else '') + extra + \
        ('<w:showingPlcHdr/>' if plc else '') + \
        (f'<w:dataBinding w:prefixMappings="{escape(bind[2])}" w:xpath="{bind[0]}" w:storeItemID="{bind[1]}"/>' if bind else '') + raw15 + kind
    return f'<w:sdt><w:sdtPr>{x}</w:sdtPr><w:sdtContent>{content}</w:sdtContent></w:sdt>'


KSMAP = "xmlns:ks='http://example.org/kitchen-sink/data'"

# ---------------------------------------------------------------- title page
B(P(PIC('sink', 9, 6, 'Drawing of a kitchen sink with a tap', svgimg='sinksvg'), pp='jc=center; spacing after=400'),
  SDT(P(DOC_TITLE, s='Title'), '<w:text/>', 'Title', bind=(
      '/ns0:coreProperties[1]/ns1:title[1]', CORE_ID,
      "xmlns:ns0='http://schemas.openxmlformats.org/package/2006/metadata/core-properties' xmlns:ns1='http://purl.org/dc/elements/1.1/'")),
  P('One DOCX with as many WordprocessingML features as fit, one feature group per chapter', s='Subtitle'),
  P('Alice Example and Bob Example, ', F('DATE \\@ "d MMMM yyyy"', '15 January 2026', lock=True), pp='jc=center'),
  P('This page is centred vertically and has its own header and footer.', s='Covers', pp='jc=center'))
SEC('vAlign=center; titlePg; pgNumType fmt=lowerRoman start=1', 'default=h even=he first=hf default=f even=fe first=ff')

H1('Contents', 'table of contents field with a stored result; content control of type table of contents; TOC styles with leader tabs; '
   'page references in the entries; internal hyperlinks', 'contents')
B('@@TOC@@')
SEC('type=nextPage; pgNumType fmt=lowerRoman', STD)

# ---------------------------------------------------------------- characters
H1('Character formatting', 'bold; italic; underline styles and colours; strike and double strike; caps and small caps; superscript and '
   'subscript; raised and lowered; character spacing; kerning; scaling; fit text; emphasis marks; highlight; shading; character border; '
   'colours from the theme; outline, shadow, emboss, imprint; hidden text; character styles; language and no proofing; '
   'w14 glow, shadow, reflection, outline, gradient fill, 3D; w14 ligatures, number forms, stylistic sets', 'character', 'bold', 'text effects')
H2('Basic attributes')
B(P(R('Bold', 'b; bCs'), ', ', R('italic', 'i; iCs'), ', ', R('bold italic', 'b; i'), ', ', R('strike', 'strike'), ', ',
    R('double strike', 'dstrike'), ', ', R('all caps', 'caps'), ', ', R('Small Caps', 'smallCaps'), ', x', R('superscript', 'vertAlign=superscript'),
    ', x', R('subscript', 'vertAlign=subscript'), ', ', R('raised 4 pt', 'position=8'), ', ', R('lowered 4 pt', 'position=-8'), ', ',
    R('hidden text you should not see', 'vanish'), 'and back to normal.'),
  P('Underlines: ', *[z for u in ('single words double thick dotted dottedHeavy dash dashedHeavy dashLong dashLongHeavy dotDash dashDotHeavy '
                               'dotDotDash dashDotDotHeavy wave wavyHeavy wavyDouble').split() for z in (R(f'{u} line', f'u={u}'), ', ')],
    R('red wave', 'u=wave color=FF0000'), ', ', R('theme colour', 'u=double color=D9822B themeColor=accent2')),
  P('Sizes: ', *[R(f'{s / 2:g} pt ', f'sz={s}; szCs={s}') for s in (12, 16, 21, 28, 40)], 'Fonts: ',
    *[R(f'{f}, ', f'rFonts ascii="{f}" hAnsi="{f}" cs="{f}"') for f in ('Arial', 'Times New Roman', 'Calibri', 'Cambria', 'Courier New')],
    R('theme heading font', 'rFonts asciiTheme=majorHAnsi hAnsiTheme=majorHAnsi')),
  P('Colours: ', R('red', 'color=C00000'), ', ', R('theme accent 1', 'color=2E6E9E themeColor=accent1'), ', ',
    R('accent 1 lighter', 'color=8CBBDB themeColor=accent1 themeTint=99'), ', ', R('accent 2 darker', 'color=A35F1C themeColor=accent2 themeShade=BF'),
    ', highlight ', *[z for h in 'yellow green cyan magenta lightGray'.split() for z in (R(h, f'highlight={h}'), ' ')],
    ', ', R('shading', 'shd=clear color=auto fill=D5E8D4'), ', ', R('pattern shading', 'shd=diagStripe color=D9822B fill=FFFFFF'), ', ',
    R('character border', 'bdr=single sz=8 space=1 color=2E6E9E'), ', ', R('dashed border', 'bdr=dashed sz=8 space=1 color=C2553F')))
H2('Spacing, kerning and emphasis')
B(P(R('Expanded by 3 pt', 'spacing=60'), ', ', R('condensed by 1 pt', 'spacing=-20'), ', ', R('scaled to 150 %', 'w=150'), ', ',
    R('scaled to 66 %', 'w=66'), ', ', R('AVATAR Tofu', 'kern=2; sz=28'), ' kerned, ', R('AVATAR Tofu', 'kern=0; sz=28'), ' not kerned, ',
    R('fit in 4 cm', 'fitText=2268 id=77001'), ' and done.'),
  P('Emphasis marks: ', *[z for e in ('dot', 'comma', 'circle', 'underDot') for z in (R(e, f'em={e}; sz=26'), ', ')], 'done.'),
  P(R('Outline', 'outline; b; sz=32'), ' ', R('Shadow', 'shadow; b; sz=32'), ' ', R('Emboss', 'emboss; b; sz=32'), ' ', R('Imprint', 'imprint; b; sz=32'),
    pp='shd=clear color=auto fill=EEF2F5'))
H2('Styles and languages')
B(P('Character style ', R('Strong', 'rStyle=Strong'), ', style ', R('Emphasis', 'rStyle=Emphasis'), ', style ', R('Code', 'rStyle=CodeChar'),
    ', style plus a direct property ', R('Strong and red', 'rStyle=Strong; color=C00000'), ', and a toggle: ',
    R('Strong with bold switched off', 'rStyle=Strong; b=0'), '.'),
  P(R('Der Wasserhahn tropft. ', 'lang=de-DE'), R("L'eau coule dans l'\u00e9vier. ", 'lang=fr-FR'), R('El agua corre. ', 'lang=es-ES'),
    R('Teh wrogn wrods heer aer nto chekced.', 'noProof'), pp='keepLines'))
H2('Text effects of Word 2010')


def w14c(c, x=''):
    return f'<w14:{"schemeClr" if len(c) != 6 else "srgbClr"} w14:val="{c}">{x}</w14:{"schemeClr" if len(c) != 6 else "srgbClr"}>'


W14 = {
    'Glow': f'<w14:glow w14:rad="139700">{w14c("accent2", chr(60) + "w14:alpha w14:val=" + chr(34) + "60000" + chr(34) + "/>")}</w14:glow>',
    'Shadow': '<w14:shadow w14:blurRad="50800" w14:dist="38100" w14:dir="2700000" w14:sx="100000" w14:sy="100000" w14:kx="0" w14:ky="0" '
              f'w14:algn="tl">{w14c("000000", chr(60) + "w14:alpha w14:val=" + chr(34) + "60000" + chr(34) + "/>")}</w14:shadow>',
    'Reflection': '<w14:reflection w14:blurRad="6350" w14:stA="55000" w14:stPos="0" w14:endA="300" w14:endPos="45500" w14:dist="0" '
                  'w14:dir="5400000" w14:fadeDir="5400000" w14:sx="100000" w14:sy="-100000" w14:kx="0" w14:ky="0" w14:algn="bl"/>',
    'Outline': f'<w14:textOutline w14:w="9525" w14:cap="flat" w14:cmpd="sng" w14:algn="ctr"><w14:solidFill>{w14c("accent1")}</w14:solidFill>'
               '<w14:prstDash w14:val="solid"/><w14:round/></w14:textOutline><w14:textFill><w14:noFill/></w14:textFill>',
    'Gradient': f'<w14:textFill><w14:gradFill><w14:gsLst><w14:gs w14:pos="0">{w14c("accent1")}</w14:gs><w14:gs w14:pos="100000">{w14c("accent2")}'
                '</w14:gs></w14:gsLst><w14:lin w14:ang="0" w14:scaled="0"/></w14:gradFill></w14:textFill>',
    'Bevel': '<w14:scene3d><w14:camera w14:prst="orthographicFront"/><w14:lightRig w14:rig="threePt" w14:dir="t"/></w14:scene3d>'
             f'<w14:props3d w14:extrusionH="57150" w14:contourW="12700" w14:prstMaterial="softEdge"><w14:bevelT w14:w="25400" w14:h="38100" '
             f'w14:prst="circle"/><w14:contourClr>{w14c("accent3")}</w14:contourClr></w14:props3d>'}
B(P(*[R(k + '   ', 'b; color=2E6E9E themeColor=accent1; sz=44', v) for k, v in W14.items()], pp='spacing before=120 after=240'),
  P('Ligatures: ', *[R(f'office fjord ({v}) ', 'sz=26; rFonts ascii=Calibri hAnsi=Calibri', f'<w14:ligatures w14:val="{v}"/>')
                     for v in ('none', 'standard', 'standardContextual', 'all')]),
  P('Numbers: ', *[R(f'0123456789 ({f}, {s}) ', 'rFonts ascii=Calibri hAnsi=Calibri', f'<w14:numForm w14:val="{f}"/><w14:numSpacing w14:val="{s}"/>')
                   for f, s in (('lining', 'tabular'), ('oldStyle', 'proportional'))],
    R('Stylistic set 1 and contextual alternates', 'rFonts ascii=Calibri hAnsi=Calibri',
      '<w14:stylisticSets><w14:styleSet w14:id="1"/></w14:stylisticSets><w14:cntxtAlts/>')))

# ---------------------------------------------------------------- paragraphs
H1('Paragraph formatting', 'alignment left, right, centred, justified, distributed; indents left, right, first line, hanging, negative; '
   'spacing before and after; contextual spacing; line spacing single, multiple, exact, at least; borders and shading; '
   'tabs left, centre, right, decimal, bar with leaders; drop cap and drop cap in margin; text frame; keep with next, keep lines, widow control; '
   'page break before; suppressed line numbers and hyphenation; outline level; text alignment on the line; mirrored indents', 'paragraph', 'tabs', 'drop cap')
H2('Alignment and indents')
B(*[P(f'{a}: ' + LOREM, pp=f'jc={a}') for a in ('left', 'center', 'right', 'both', 'distribute')],
  P('Left 2 cm, right 2 cm, first line 1 cm: ' + LOREM, pp='ind left=1134 right=1134 firstLine=567; jc=both'),
  P('Hanging by 1.5 cm: ' + LOREM, pp='ind left=850 hanging=850'),
  P('Negative left indent of 0.7 cm, into the margin.', pp='ind left=-397'),
  P('Indents mirrored on odd and even pages.', pp='ind left=1134 right=0; mirrorIndents'),
  P('First line indent of two characters, in character units.', pp='ind firstLineChars=200 firstLine=440'))
H2('Spacing')
for lab, sp in (('Single', 'line=240 lineRule=auto'), ('1.5 lines', 'line=360 lineRule=auto'), ('Double', 'line=480 lineRule=auto'),
                ('Multiple 0.8', 'line=192 lineRule=auto'), ('Exactly 20 pt', 'line=400 lineRule=exact'), ('At least 18 pt', 'line=360 lineRule=atLeast')):
    B(P(f'{lab}: ' + LOREM, pp=f'spacing before=0 after=120 {sp}; shd=clear color=auto fill=F1F5F8'))
B(P('24 pt before and 12 pt after.', pp='spacing before=480 after=240; shd=clear color=auto fill=F7F3EA'),
  P('Automatic spacing before and after, as in HTML.', pp='spacing beforeAutospacing=1 afterAutospacing=1; shd=clear color=auto fill=F7F3EA'),
  *[P(f'Contextual spacing, line {n} of 3: no gap between paragraphs of the same style.', pp='spacing before=240 after=240; contextualSpacing')
    for n in (1, 2, 3)])
H2('Borders and shading')
B(P('Box with a shadow, a 6 pt gap and shading.', pp='pBdr{' + '; '.join(f'{s}=single sz=12 space=6 color=2E6E9E shadow=1' for s in ('top', 'left', 'bottom', 'right')) +
    '}; shd=clear color=auto fill=E3EEF5; ind left=200 right=200'),
  *[P(f'Between borders, paragraph {n}.', pp='pBdr{top=double sz=6 space=2 color=C2553F; bottom=double sz=6 space=2 color=C2553F; between=dotted sz=6 space=2 color=C2553F}') for n in (1, 2)],
  P('Bar on the outside and a theme colour shade.', pp='pBdr{left=thick sz=24 space=6 color=D9822B themeColor=accent2}; shd=clear color=auto fill=FAEBDA themeFill=accent2 themeFillTint=33'),
  P('Pattern shade: 25 % dots.', pp='shd=pct25 color=4E8F63 fill=FFFFFF'),
  *[P(f'Bottom border style {b}', pp=f'pBdr{{bottom={b} sz={z} space=1 color=22384F}}; spacing before=0 after=60') for b, z in
    (('single', 4), ('thick', 18), ('double', 6), ('dotted', 8), ('dashed', 8), ('dotDash', 8), ('dotDotDash', 8), ('triple', 4),
     ('thickThinMediumGap', 24), ('thinThickThinLargeGap', 24), ('wave', 6), ('dashDotStroked', 24), ('threeDEmboss', 24))])
H2('Tabs')
TABS = 'tabs{tab=left pos=1134; tab=center pos=4252 leader=dot; tab=bar pos=5386; tab=decimal pos=7088 leader=hyphen; tab=right pos=9638 leader=underscore}'
B(P('Start\tleft\tcentre\t12.5\tright', pp=TABS), P('Row 2\tleft\tcentre, dotted\t1234.75\tright, underscore', pp=TABS),
  P('Heavy and middle dot leaders\tmiddle\tend', pp='tabs{tab=left pos=5670 leader=middleDot; tab=right pos=9638 leader=heavy}'),
  P('Default stops:\ta\tb\tc\td'), P('A style tab cleared and replaced\tright', s='TabbedStyle', pp='tabs{tab=clear pos=5670; tab=right pos=8504 leader=dot}'))
H2('Drop caps and frames')
DROP = 'keepNext; framePr dropCap={} lines=3 wrap=around vAnchor=text hAnchor={}; spacing after=0 line=827 lineRule=exact; textAlignment=baseline'
B(P(R('W', 'position=-9; sz=99; color=2E6E9E'), pp=DROP.format('drop', 'text')), P(LOREM[1:] + LOREM, pp='jc=both'),
  P(R('A', 'position=-9; sz=99; color=D9822B'), pp=DROP.format('margin', 'page')), P(' drop cap in the margin. ' + LOREM * 2),
  P('Text frame (w:framePr), 5 cm wide, on the right of the page text, with a border.', pp='framePr w=2835 hSpace=142 vSpace=71 wrap=around vAnchor=text hAnchor=margin xAlign=right y=100; '
    'pBdr{top=single sz=8 space=4 color=2E6E9E; left=single sz=8 space=4 color=2E6E9E; bottom=single sz=8 space=4 color=2E6E9E; right=single sz=8 space=4 color=2E6E9E}; shd=clear color=auto fill=E3EEF5'),
  P('Text flows around the frame. ' + LOREM * 2))
H2('Pagination rules')
B(P('Keep with next: this line stays with the paragraph below.', pp='keepNext'), P('Keep lines together and widow control on. ' + LOREM, pp='keepLines; widowControl'),
  P('Widow control off, no hyphenation and no line numbers. ' + LOREM, pp='widowControl=0; suppressAutoHyphens; suppressLineNumbers'),
  P('Body text with outline level 9, not shown in the contents.', pp='outlineLvl=8'),
  *[P(R('Text ', 'sz=48'), R(f'aligned {a} on the line', 'sz=16'), pp=f'textAlignment={a}') for a in ('top', 'center', 'bottom')],
  P('This paragraph has a page break before it.', pp='pageBreakBefore'))

# ---------------------------------------------------------------- styles
H1('Styles and inheritance', 'document defaults; based-on chains; next style; linked styles; aliases; theme fonts; theme colours with tint and shade; '
   'direct formatting over styles; toggle properties; latent styles; custom table style with conditional formats; table look flags; '
   'list style; hidden style', 'styles', 'theme')
H2('Paragraph style chain')
B(P('KsBase: Arial 10 pt, blue, left indent 1 cm.', s='KsBase'), P('KsChild is based on KsBase: bold comes from here, the rest is inherited.', s='KsChild'),
  P('KsGrandChild is based on KsChild: italic and a top border, bold switched off again.', s='KsGrandChild'),
  P('KsGrandChild with direct formatting: ', R('red 14 pt', 'color=C00000; sz=28'), ' and a direct indent of 3 cm.', s='KsGrandChild', pp='ind left=1701'),
  P('Quote is a linked style, used here as a paragraph style.', s='Quote'), P('The same linked style as ', R('a character style', 'rStyle=QuoteChar'), ' in a line.'))
H2('Theme fonts and colours')
THEME = [('dk1', '000000', 'dark1'), ('lt1', 'FFFFFF', 'light1'), ('dk2', '22384F', 'dark2'), ('lt2', 'EEF2F5', 'light2'), ('accent1', '2E6E9E', ''), ('accent2', 'D9822B', ''),
         ('accent3', '4E8F63', ''), ('accent4', 'C2553F', ''), ('accent5', '7A5C99', ''), ('accent6', 'B8A12F', ''), ('hlink', '1F5FAF', 'hyperlink'), ('folHlink', '7A4E8F', 'followedHyperlink')]


def tint(c, t):
    return ''.join(f'{round(int(c[i:i + 2], 16) * t + 255 * (1 - t)):02X}' for i in (0, 2, 4))


def shade(c, t):
    return ''.join(f'{round(int(c[i:i + 2], 16) * t):02X}' for i in (0, 2, 4))


B(T([1606] * 6, [[C(P(R(n, f'color={"FFFFFF" if n != "lt2" else "000000"}; sz=18'), s='TableText'), f'shd=clear color=auto fill={c} themeFill={t or n}') for n, c, t in THEME[2:8]],
                 [C(P(R('tint 66', 'sz=18'), s='TableText'), f'shd=clear color=auto fill={tint(c, .4)} themeFill={t or n} themeFillTint=66') for n, c, t in THEME[2:8]],
                 [C(P(R('shade 80', 'sz=18; color=FFFFFF'), s='TableText'), f'shd=clear color=auto fill={shade(c, .5)} themeFill={t or n} themeFillShade=80') for n, c, t in THEME[2:8]]]),
  P('Heading font from the theme: ', R('Cambria', 'rFonts asciiTheme=majorHAnsi hAnsiTheme=majorHAnsi; sz=28'), ', body font from the theme: ', R('Calibri', 'rFonts asciiTheme=minorHAnsi hAnsiTheme=minorHAnsi; sz=28')))
H2('Table style with conditional formats')
_rows = [['Corner', 'Mon', 'Tue', 'Wed', 'Total'], ['Cups', '4', '6', '5', '15'], ['Plates', '8', '2', '3', '13'], ['Bowls', '1', '1', '7', '9'], ['Spoons', '9', '9', '9', '27'], ['Sum', '22', '18', '24', '64']]
B(P('All parts on: first and last row, first and last column, row bands, corner cells.'), T([1928] * 5, _rows, style='KsTable', look='01E0'), P(),
  P('Same style, only the header row and column bands.'), T([1928] * 5, _rows[:3], style='KsTable', look='0220'), P(),
  P('Same style with everything off, and one cell with direct shading over the style.'),
  T([1928] * 5, [_rows[0], ['Cups', C('4', 'shd=clear color=auto fill=F9D85E'), '6', '5', '15']], style='KsTable', look='0600'), P())

# ---------------------------------------------------------------- lists
H1('Lists and numbering', 'bullets with four levels; multilevel numbers; nine levels; restart and continue; start at a value; level override; '
   'legal numbering; level restart rule; picture bullet; number suffix tab, space, nothing; list style; numbers aligned right; '
   f'{len(N_FMT)} number formats; custom number format; unnumbered paragraph in a list; numbered heading styles', 'list', 'numbering')
H2('Bullets and multilevel lists')
B(*[LI(f'Bullet level {i + 1}', N_BUL, i) for i in (0, 1, 2, 3, 0)], *[LI(f'Picture bullet {i}', N_PIC) for i in (1, 2)],
  LI('First', N_MULTI), LI('First, a', N_MULTI, 1), LI('First, a, i (right-aligned number)', N_MULTI, 2), LI('First, a, ii', N_MULTI, 2), LI('First, b', N_MULTI, 1), LI('Second', N_MULTI),
  P('A paragraph without a number in between.', s='ListParagraph', pp='ind left=425'), LI('Third, the list continues', N_MULTI),
  *[LI(f'Level {i + 1} of 9', N_MULTI, i) for i in range(1, 9)],
  LI('Restarted at 1', N_RESTART), LI('and 2', N_RESTART), LI('Started at 5', N_FIVE), LI('and 6', N_FIVE),
  LI('Level override with its own format', N_OVER), LI('second step', N_OVER))
H2('Legal numbering and suffixes')
B(LI('General', N_LEGAL), LI('Upper Roman above becomes a decimal number here (w:isLgl)', N_LEGAL, 1), LI('Clause', N_LEGAL, 2), LI('Sub-clause', N_LEGAL, 3), LI('Next clause', N_LEGAL, 2),
  LI('Sub-clause numbering restarts', N_LEGAL, 3), LI('Water', N_LEGAL), LI('First section', N_LEGAL, 1), LI('Second section', N_LEGAL, 1),
  LI('nothing after the number', N_SUFF), LI('a space after the number', N_SUFF, 1), LI('a tab after the number', N_SUFF, 2),
  LI('From a list style', N_LSTYLE), LI('second level of the list style', N_LSTYLE, 1), LI('The same list style through a numStyleLink', N_LINK))
H2('Number formats')
_f = [P(R(n if ',' not in n else 'custom 001', 'sz=17'), s='TableText', pp='keepNext' if i == 0 else f'numPr{{ilvl=0; numId={N_FMT[n]}}}') for n in N_FMT for i in (0, 1, 1)]
_c = [C(''.join(_f[i:i + 3])) for i in range(0, len(_f), 3)]
B(T([1606] * 6, [('cantSplit', _c[i:i + 6]) for i in range(0, len(_c), 6)]), P())

# ---------------------------------------------------------------- tables
H1('Tables', 'horizontal and vertical merge; grid before and after; nested table; vertical text in both directions; vertical cell alignment; '
   'cell margins; cell spacing; fixed and automatic layout; width in percent; centred and indented table; row heights exact and at least; '
   'floating table; right-to-left table; border styles; diagonal borders; pattern shading; decimal alignment; '
   'formula fields; caption and alternative text; no-wrap and fit text; column bookmark', 'table', 'merged cells')
H2('Merged cells and nesting')
V = 'vMerge=restart; vAlign=center'
B(CAP('Table', 'Merged cells', 'tbl_merged'),
  T([1606] * 6, [('tblHeader', [C('Header over three columns', 'shd=clear color=auto fill=DCE9F2', 3), C('Header over three columns', 'shd=clear color=auto fill=FAEBDA', 3)]),
                 [C('Three rows merged', V), 'b2', 'c2', 'd2', C('A block of 2 x 2 cells', V, 2)], [C(pr='vMerge=continue'), 'b3', C('c3 and d3', '', 2), C(pr='vMerge', span=2)],
                 [C(pr='vMerge'), 'b4', 'c4', 'd4', 'e4', 'f4']], raw='<w:tblCaption w:val="Merged cells"/><w:tblDescription w:val="Table with horizontally and vertically merged cells"/>'),
  P(), T([1606] * 6, ['<w:tr><w:trPr><w:gridBefore w:val="1"/><w:wBefore w:w="1606" w:type="dxa"/></w:trPr>' + ''.join(
      f'<w:tc>{props("tcPr", "tcW w=1606 type=dxa")}{P(t, s="TableText")}</w:tc>' for t in ('Starts', 'one', 'column', 'later', 'here')) + '</w:tr>',
                      ('gridAfter=2; wAfter w=3212 type=dxa', ['Ends', 'two', 'columns', 'early'])]), P(),
  T([3212, 6426], [['Cell with a nested table', C(P('Before the nested table', s='TableText') + T([1900, 1900, 1900], [['n1', 'n2', 'n3'], ['n4', C(T([800, 800], [['x', 'y']]) + P(s='TableText')), 'n6']], style='KsTable', look='0420') + P('After it', s='TableText'))]]), P())
H2('Text direction, alignment and sizes')
B(T([1200, 1200, 1809, 1809, 1810, 1810], [('trHeight=1700 hRule=exact', [C('Bottom to top', 'textDirection=btLr; vAlign=center'), C('Top to bottom', 'textDirection=tbRl; vAlign=bottom'), C('Top', 'vAlign=top'), C('Centre', 'vAlign=center'),
                                                                          C('Bottom', 'vAlign=bottom'), C('Wide margins', 'tcMar{top w=300 type=dxa; left w=400 type=dxa; bottom w=300 type=dxa; right w=400 type=dxa}')]),
                                         ('trHeight=700 hRule=atLeast; cantSplit', ['Row at least 700', C('No wrap here', 'noWrap'), C('Fit text', 'tcFitText'), C(P('1.5', s='TableText', pp='tabs{tab=decimal pos=800}')),
                                                                                   C(P('123.25', s='TableText', pp='tabs{tab=decimal pos=800}')), C('Pattern', 'shd=diagCross color=8CBBDB fill=FFFFFF')])]), P(),
  P('Cell spacing, outer border and automatic column widths:'), T([1000, 4000, 1500], [['a', 'The column grows with its content', 'c'], ['d', 'e', 'f']], pr='tblCellSpacing w=60 type=dxa; tblW w=0 type=auto; tblInd w=850 type=dxa', layout='autofit'), P(),
  P('70 % of the text width, centred:'), T([3373, 3373], [['Left', 'Right']], pr='tblW w=3500 type=pct; jc=center', layout='autofit'), P(),
  P('Column width in the legacy way, one row aligned right:'), T([2500, 2500], [('jc=right', ['row to the', 'right']), ['row to the', 'left']]), P())
H2('Borders')


def bd(k, z=8, c='22384F'):
    return 'tcBorders{' + '; '.join(f'{s}={k} sz={z} space=0 color={c}' for s in ('top', 'left', 'bottom', 'right')) + '}; '


B(T([1928] * 5, [[C(b, bd(b, z)) for b, z in r] for r in ((('single', 4), ('double', 6), ('triple', 4), ('dotted', 8), ('dashed', 8)), (('thick', 24), ('dashSmallGap', 8), ('dotDash', 8), ('dotDotDash', 8), ('wave', 6)),
                                                          (('thinThickSmallGap', 24), ('thickThinLargeGap', 24), ('threeDEngrave', 24), ('outset', 12), ('dashDotStroked', 24)))],
    pr='tblCellSpacing w=30 type=dxa'), P(),
  T([2409] * 4, [('trHeight=700', [C('Down', 'tcBorders{tl2br=single sz=8 space=0 color=C00000}'), C('Up', 'tcBorders{tr2bl=dashed sz=8 space=0 color=2E6E9E}'),
                                  C('Both', 'tcBorders{tl2br=double sz=6 space=0 color=4E8F63; tr2bl=double sz=6 space=0 color=4E8F63}'), C('No borders', bd('nil'))])]), P())
H2('Floating, right-to-left and calculated tables')
B(T([1500, 1500], [['Floating', 'table'], ['text', 'around it']], pr='tblpPr leftFromText=180 rightFromText=180 topFromText=60 bottomFromText=60 vertAnchor=text horzAnchor=margin tblpXSpec=right tblpY=60; tblOverlap=never', style='KsTable', look='0420'),
  P('The table on the right is a floating table. ' + LOREM * 2),
  T([2400] * 3, [['1st column', '2nd column', '3rd column'], ['starts on', 'the right', 'side']], pr='bidiVisual; jc=right'), P('The table above runs from right to left (w:bidiVisual).', pp='spacing before=80'),
  T([4000, 2800], [['Item', C(P('Litres', s='TableText', pp='jc=right'))], *[[n, C(P(v, s='TableText', pp='jc=right'))] for n, v in (('Tap', '12.5'), ('Kettle', '1.75'), ('Bucket', '9.75'))],
                    ['Sum, =SUM(ABOVE)', C(P(F('=SUM(ABOVE) \\# "0.00"', '24.00', 'b'), s='TableText', pp='jc=right'))],
                    ['Average, =AVERAGE(B2:B4)', C(P(F('=AVERAGE(B2:B4) \\# "0.00"', '8.00', 'b'), s='TableText', pp='jc=right'))]], style='KsTable', look='0420'),
  P(BM('col_mark', R('A bookmark over table columns 2 to 3 starts in the next table.'))),
  T([2409] * 4, [[C(P(f'<w:bookmarkStart w:id="{uid()}" w:name="tbl_columns" w:colFirst="1" w:colLast="2"/>', 'r1 c1', s='TableText')), 'r1 c2', 'r1 c3', 'r1 c4'],
                 ['r2 c1', 'r2 c2', 'r2 c3', C(P('r2 c4', s='TableText') + '')]]) + f'<w:bookmarkEnd w:id="{_n["mark"]}"/>', P())

H1('A table across pages', 'header rows repeated on every page; rows that may not split; a tall row that splits; table caption with a sequence field; vertical merge across a page break', 'table', 'repeated header')
B(CAP('Table', 'A long table with two repeated header rows', 'tbl_long'),
  T([900, 2400, 4338, 2000], [('tblHeader; cantSplit', [C('No.', 'vMerge=restart; vAlign=center'), C('Repeated header, row 1', '', 2), 'Amount']), ('tblHeader; cantSplit', [C(pr='vMerge'), 'Name', 'Note', 'Litres'])] +
    [('cantSplit' if n != 30 else '', [C(str(n)) if not 20 <= n <= 34 else C('20 to 34' if n == 20 else '', 'vMerge=restart' if n == 20 else 'vMerge'), f'Item {n}',
                                       'This tall row may split across pages. ' + LOREM * 3 if n == 30 else ('Row that may not split' if n % 2 else LOREM[:86]), C(P(f'{n * 1.25:.2f}', s='TableText', pp='jc=right'))]) for n in range(1, 47)],
    style='KsTable', look='0460'), P())
SEC('type=nextPage; pgNumType fmt=decimal start=1', STD, text='The section that started with the character formatting chapter ends here.')

# ---------------------------------------------------------------- sections
H1('Sections, columns and page setup', 'continuous sections; equal columns with a line; unequal columns; column break; landscape; paper sizes; gutter; '
   'page borders; art border; line numbers; vertical alignment; first, even and odd headers; page number formats; header with picture and table; watermark; odd page section', 'section', 'columns', 'watermark')
H2('Two equal columns')
SEC('type=continuous; pgNumType fmt=decimal', STD, text='A continuous section break follows.')
B(P(LOREM * 4, pp='jc=both'), P('Columns are balanced at the end of the section. ' + LOREM * 2, pp='jc=both'))
SEC('type=continuous; cols num=2 sep=1 space=567', text='End of the two columns.')
H2('Three unequal columns')
SEC('type=continuous', text='Widths 3, 5 and 7 cm.')
B(P('Narrow column. ' + LOREM), P(X('<w:br w:type="column"/>'), 'Second column, after a column break. ' + LOREM), P(X('<w:br w:type="column"/>'), 'Third and widest column. ' + LOREM))
SEC('type=continuous; cols num=3 equalWidth=0{col w=1701 space=567; col w=2835 space=567; col w=3968}', text='End.')
SEC('type=continuous', text='Back to one column. The next page is in landscape.')
H2('Landscape page with its own header')
B(P('A4 landscape, 1 cm gutter, a header with a picture and a table.'), T([2800] * 5, [[f'Wide {r}.{c}' for c in range(1, 6)] for r in (1, 2, 3)], style='KsTable', look='04A0'))
SEC('type=nextPage', 'default=hp even=hp default=f even=fe', 'pgSz w=16838 h=11906 orient=landscape; pgMar top=1800 right=1134 bottom=1134 left=1134 header=567 footer=567 gutter=567', text='End of the landscape section.')
H2('A5 page with page borders')
B(P('A5 paper, double page borders measured from the page edge, page number as an upper-case Roman number.'))
SEC('type=nextPage; pgNumType fmt=upperRoman; pgBorders offsetFrom=page{top=double sz=6 space=24 color=2E6E9E; left=double sz=6 space=24 color=2E6E9E; bottom=double sz=6 space=24 color=2E6E9E; right=double sz=6 space=24 color=2E6E9E}',
    STD, 'pgSz w=8391 h=11906 code=11; pgMar top=1417 right=850 bottom=1134 left=850 header=709 footer=567 gutter=0', text='End of the A5 section.')
H2('Line numbers')
B(P('Every fifth line has a number, restarting on every page. ' + LOREM * 6, pp='jc=both'), P('This paragraph is not counted. ' + LOREM, pp='suppressLineNumbers'))
SEC('type=nextPage; pgNumType fmt=decimal; lnNumType countBy=5 start=0 distance=283 restart=newPage', text='End of the numbered lines.')
H2('Vertical alignment and art border')
B(P('This page is aligned at the bottom and has an art border of small stars on its first page.'))
SEC('type=nextPage; vAlign=bottom; pgBorders display=firstPage offsetFrom=page{top=stars sz=12 space=24 color=auto; left=stars sz=12 space=24 color=auto; bottom=stars sz=12 space=24 color=auto; right=stars sz=12 space=24 color=auto}', text='Bottom of the page.')
H2('Watermark')
B(P('The header of this section holds a VML text watermark behind the text. ' + LOREM * 3))
SEC('type=nextPage; pgNumType fmt=numberInDash', 'default=hw even=hw', text='End of the watermark section. The next section starts on an odd page, so an empty page may follow.')

# ---------------------------------------------------------------- notes
H1('Footnotes and endnotes', 'automatic footnotes; custom mark; footnote with two paragraphs; footnote with formatting and a link; own separators; '
   'continuation notice; endnotes with Roman numbers; note reference field; footnote numbers restart per section', 'footnote', 'endnote')
B(P('A plain footnote', note('footnote', 'The text of a plain footnote.'), ', one with two paragraphs', note('footnote', ['First paragraph of the note.', 'Second paragraph of the same note.']),
    ', one with a custom mark', note('footnote', 'This note has a star as its mark.', '*'), ' and one with formatting',
    BM('fn_ref', note('footnote', R('Bold', 'b') + R(', ') + R('italic', 'i') + R(' and a link to ') + f'<w:hyperlink r:id="{{FNLINK}}">{R("example.org", "rStyle=Hyperlink")}</w:hyperlink>')), '.'),
  P('A reference to a note: see footnote ', F('NOTEREF fn_ref \\h', '3'), ' above, on the same page.'),
  P('An endnote', note('endnote', 'The first endnote. Endnotes are collected at the end of the document.'), ' and another one', note('endnote', 'The second endnote, with a Roman number.'),
    ', and one with a custom mark', note('endnote', 'Endnote with its own mark.', '\u2020'), '.'),
  P('A long footnote', note('footnote', 'This note is long. ' + LOREM * 4), ' that takes a few lines at the bottom of the page.'))

# ---------------------------------------------------------------- fields
H1('Fields', 'simple and complex fields; page and section numbers; document properties; custom property; document variable; date with a locked result; date pictures; number pictures; '
   'nested IF; formula; SEQ; STYLEREF; SET and REF; QUOTE; SYMBOL; LISTNUM; merge field; case switches; field with formatted result; file name and statistics', 'field')
IFF = (X('<w:fldChar w:fldCharType="begin"/>') + X('<w:instrText xml:space="preserve"> IF </w:instrText>') + F('PAGE', '20') + X('<w:instrText xml:space="preserve"> &gt; 5 "after page 5" "before page 6" </w:instrText>') +
       X('<w:fldChar w:fldCharType="separate"/>') + R('after page 5') + X('<w:fldChar w:fldCharType="end"/>'))
FL = [('PAGE, simple field', FS('PAGE', '20')), ('NUMPAGES', FS('NUMPAGES', str(PG['n']))), ('SECTION and SECTIONPAGES', F('SECTION', '14') + R(' and ') + F('SECTIONPAGES', '30')), ('TITLE', F('TITLE', DOC_TITLE)),
      ('AUTHOR \\* Upper', F('AUTHOR \\* Upper', 'KITCHEN-SINK TEST GENERATOR')), ('DOCPROPERTY of a custom property', F('DOCPROPERTY "Sink material"', 'Steel')), ('DOCVARIABLE', F('DOCVARIABLE KsVariable', 'value of a document variable')),
      ('DATE, locked', F('DATE \\@ "dddd, d MMMM yyyy"', 'Thursday, 15 January 2026', lock=True)), ('TIME, locked', F('TIME \\@ "HH:mm"', '09:00', lock=True)), ('CREATEDATE', F('CREATEDATE \\@ "yyyy-MM-dd"', '2026-01-15')),
      ('SAVEDATE, German', F('SAVEDATE \\@ "d. MMMM yyyy" \\* MERGEFORMAT', '15. Januar 2026', 'lang=de-DE')), ('IF with a nested PAGE field', IFF), ('Formula with a number picture', F('= 2 * (3 + 4) / 8 \\# "0.00"', '1.75')),
      ('SEQ, two in a row', F('SEQ demo \\* ALPHABETIC', 'A') + R(', ') + F('SEQ demo \\* ALPHABETIC', 'B')), ('STYLEREF "Heading 1"', F('STYLEREF "Heading 1"', 'Fields')),
      ('SET and REF', F('SET ks_var "a stored text"', BM('ks_var', R('a stored text', 'vanish'))) + F('REF ks_var', 'a stored text')), ('QUOTE', F('QUOTE "quoted text" \\* FirstCap', 'Quoted text')),
      ('SYMBOL', F('SYMBOL 937 \\u \\f "Arial" \\s 14', '\u03a9', res_pr='rFonts ascii=Arial hAnsi=Arial; sz=28')), ('LISTNUM', F('LISTNUM LegalDefault \\l 1', '')), ('MERGEFIELD, no data source', F('MERGEFIELD FirstName \\b "Dear " \\f ","', '\u00abFirstName\u00bb')),
      ('PAGE as words and Roman', F('PAGE \\* CardText', 'twenty') + R(', ') + F('PAGE \\* roman', 'xx')), ('NUMWORDS, NUMCHARS', F('NUMWORDS', '9000') + R(', ') + F('NUMCHARS', '45000')),
      ('FILENAME', F('FILENAME', OUT)), ('Result with formatting', F('QUOTE "red and bold" \\* CHARFORMAT', R('red ', 'color=C00000') + R('and bold', 'b')))]
B(T([4000, 5638], [['Field', 'Result']] + [[k, C(P(v, s='TableText'))] for k, v in FL], style='KsTable', look='0420'), P())

# ---------------------------------------------------------------- references
H1('Bookmarks, references and links', 'bookmark on text, over paragraphs and overlapping; REF, PAGEREF with position and number switches; reference to a heading, a numbered item and a caption; '
   'external link with tooltip; mail link; link to a bookmark; link field; link on a picture; web target frame', 'bookmark', 'link')
_a, _b = uid(), uid()
B(P('Here is ', BM('bm_word', R('a bookmarked phrase', 'b')), ' in a line. ', f'<w:bookmarkStart w:id="{_a}" w:name="bm_outer"/>', 'Two bookmarks ', f'<w:bookmarkStart w:id="{_b}" w:name="bm_cross"/>', 'overlap '),
  P('across', f'<w:bookmarkEnd w:id="{_a}"/>', ' two paragraphs.', f'<w:bookmarkEnd w:id="{_b}"/>', ' A bookmark without text', BM('bm_point', ''), ' is here.'),
  LI([BM('bm_item', R('A numbered item for a reference'))], num(A_MULTI, '<w:lvlOverride w:ilvl="0"><w:startOverride w:val="1"/></w:lvlOverride>')),
  P('REF: ', F('REF bm_word \\h', 'a bookmarked phrase', res_pr='b'), '; the item number: ', F('REF bm_item \\r \\h', '1'), '; above or below: ', F('REF bm_item \\p \\h', 'above'), '.'),
  P('PAGEREF: the merged table is ', F('REF tbl_merged \\h', 'Table 1'), ' on page ', F('PAGEREF tbl_merged \\h', pg('t', 0)), '; heading number and text: ', F('REF @@H:Tables@@ \\r \\h', '@@N:Tables@@'), ' ', F('REF @@H:Tables@@ \\h', 'Tables'), '.'),
  P('Links: ', f'<w:hyperlink r:id="{rel("hyperlink", "https://example.org/", external=True)}" w:tooltip="An example site" w:history="1">{R("example.org", "rStyle=Hyperlink")}</w:hyperlink>', ', with a place in the page ',
    f'<w:hyperlink r:id="{rel("hyperlink", "https://example.org/page", external=True)}" w:anchor="part-2" w:tgtFrame="_blank">{R("part 2 in a new window", "rStyle=Hyperlink")}</w:hyperlink>', ', mail to ',
    f'<w:hyperlink r:id="{rel("hyperlink", "mailto:alice@example.org?subject=Sink", external=True)}">{R("alice@example.org", "rStyle=Hyperlink")}</w:hyperlink>', ', ',
    f'<w:hyperlink w:anchor="bm_word" w:tooltip="Go to the bookmark">{R("to the bookmark above", "rStyle=Hyperlink")}</w:hyperlink>', ', as a field: ', F('HYPERLINK "https://example.org/field" \\o "Link field"', 'link field', res_pr='rStyle=Hyperlink'), ', and a followed link style: ', R('visited', 'rStyle=FollowedHyperlink'), '.'),
  P('A picture with a link: ', PIC('star', 1, .97, 'Star with a link', link=f'<a:hlinkClick xmlns:a="{NS["a"]}" r:id="{rel("hyperlink", "https://example.org/picture", external=True)}"/>')))

# ---------------------------------------------------------------- index, lists of figures and tables
H1('Index and lists of figures and tables', 'index entries with sub-entries and a page range; index field in two columns with letter headings; list of figures; list of tables; caption style; sequence fields', 'index')
B(P('This paragraph holds an entry with a page range', X('<w:fldChar w:fldCharType="begin"/>', 'vanish') + X('<w:instrText xml:space="preserve"> XE "long table" \\r "tbl_long" </w:instrText>', 'vanish') + X('<w:fldChar w:fldCharType="end"/>', 'vanish'), ', a sub-entry', X('<w:fldChar w:fldCharType="begin"/>', 'vanish') + X('<w:instrText xml:space="preserve"> XE "sink:kitchen" </w:instrText>', 'vanish') + X('<w:fldChar w:fldCharType="end"/>', 'vanish'),
    ' and an entry with a "see" text', X('<w:fldChar w:fldCharType="begin"/>', 'vanish') + X('<w:instrText xml:space="preserve"> XE "basin" \\t "See sink" </w:instrText>', 'vanish') + X('<w:fldChar w:fldCharType="end"/>', 'vanish'), '.'))
_sink = len(heads) - 1
H2('List of figures')
B('@@TOF:Figure@@')
H2('List of tables')
B('@@TOF:Table@@')
H2('Index')
SEC('footnotePr{numRestart=eachSect}; type=oddPage; pgNumType fmt=decimal', STD, text='The index is in a section with two columns.')
B('@@INDEX@@')
SEC('type=continuous; cols num=2 space=567', text='End of the index.')

# ---------------------------------------------------------------- bibliography
H1('Citations and bibliography', 'bibliography source part (book, article, web site, report); citation field in a content control; citation with a page; bibliography field', 'bibliography')


def CIT(tag, res, sw=''):
    return SDT(F(f'CITATION {tag} \\l 1033{sw}', res), '<w:citation/>')


B(P('Sinks have a drain ', CIT('Exa21', '(Example, 2021)'), ', taps drip ', CIT('Exb22', '(Example, 2022, p. 12)', ' \\p 12'), ' and a web page says so too ', CIT('Exc23', '(Example & Example, 2023)'), '. All sources are made up.'),
  SDT(P(R('Bibliography'), s='TOCHeading') + SDT(
      P(X('<w:fldChar w:fldCharType="begin"/>') + X('<w:instrText xml:space="preserve"> BIBLIOGRAPHY </w:instrText>') + X('<w:fldChar w:fldCharType="separate"/>') + R('Example, A. (2021). ') + R('A Short History of Sinks', 'i') + R('. Sample Town: Example Press.'), s='Bibliography') +
      P(R('Example, B. (2022). Why Taps Drip. ') + R('Journal of Made-up Plumbing, 3', 'i') + R('(1), 10-19.'), s='Bibliography') +
      P(R('Example, A., & Example, B. (2023). ') + R('Drains Online', 'i') + R('. Retrieved from https://example.org/drains'), s='Bibliography') +
      P(R('Example, A. (2024). ') + R('Report on Water Use', 'i') + R('. Example Institute.') + X('<w:fldChar w:fldCharType="end"/>'), s='Bibliography'), '<w:bibliography/>'),
      '<w:docPartObj><w:docPartGallery w:val="Bibliographies"/><w:docPartUnique/></w:docPartObj>'))

# ---------------------------------------------------------------- pictures
H1('Pictures', 'PNG, SVG with PNG fallback, JPEG, GIF, EMF; inline picture; crop; rotation; flip; border, shadow, rounded corners; grayscale, brightness, transparency, duotone; '
   'wrap square, tight, through, top and bottom, behind and in front of text; wrap on one side; position by alignment, by offset and from the page edge; size relative to the margin; alternative text', 'picture', 'wrap')
H2('Inline pictures')
_sh = '<a:effectLst><a:outerShdw blurRad="50800" dist="50800" dir="2700000" algn="tl" rotWithShape="0"><a:srgbClr val="000000"><a:alpha val="45000"/></a:srgbClr></a:outerShdw></a:effectLst>'
_cells = [('PNG', PIC('hills', 3, 2, 'Hills')), ('SVG with PNG fallback', PIC('sink', 3, 2, 'Sink', svgimg='sinksvg')), ('JPEG', PIC('jpeg', 3, 2, 'Colour blocks')), ('GIF', PIC('gif', 3, 2, 'Check pattern')), ('EMF', PIC('emf', 3, 1.9, 'Vector picture')),
          ('Cropped', PIC('hills', 2, 2, 'Crop', crop='<a:srcRect l="33333" t="0" r="0" b="0"/>')), ('Rotated 20 degrees', PIC('hills', 2.4, 1.6, 'Rotated', rot=20)), ('Flipped', PIC('hills', 3, 2, 'Flipped', flip=' flipH="1"')),
          ('Border and shadow', PIC('hills', 2.7, 1.8, 'Border', sp=ln('accent2', 3) + _sh)), ('Ellipse crop', PIC('hills', 3, 2, 'Ellipse', geom='ellipse')),
          ('Grayscale', PIC('hills', 3, 2, 'Gray', eff='<a:grayscl/>')), ('Brighter', PIC('hills', 3, 2, 'Bright', eff='<a:lum bright="30000" contrast="-20000"/>')), ('50 % transparent', PIC('hills', 3, 2, 'Transparent', eff='<a:alphaModFix amt="50000"/>')),
          ('Duotone', PIC('hills', 3, 2, 'Duotone', eff='<a:duotone><a:schemeClr val="tx2"/><a:srgbClr val="FFFFFF"/></a:duotone>')), ('Rounded, flat outline', PIC('hills', 3, 2, 'Rounded', geom='roundRect', sp=ln('tx2', 1.5, '<a:prstDash val="dash"/>')))]
_cc = [C(P(p, s='TableText', pp='jc=center; keepNext') + P(R(t, 'sz=17'), s='TableText', pp='jc=center')) for t, p in _cells]
B(T([1928] * 5, [('cantSplit', _cc[i:i + 5]) for i in range(0, 15, 5)], style='TableNormal'), CAP('Figure', 'Inline pictures in a table', 'fig_inline'))
H2('Floating pictures and wrap types')
for w, t in (('square', 'Square wrap, aligned right. '), ('tight', 'Tight wrap along a polygon. '), ('through', 'Through wrap. '), ('topbottom', 'Top and bottom wrap. '), ('left', 'Text only on the left side of the picture. ')):
    a = dict(square=dict(x='right', hf='margin', y=.1), tight=dict(x=6.0, y=.2), through=dict(x=9.0, y=.2), topbottom=dict(x='center', y=.6), left=dict(x=9.0, y=.1))[w]
    B(P(PIC('star' if w != 'square' else 'hills', 2.6, 2.5 if w != 'square' else 1.73, w, dict(a, wrap=w)), R(t, 'b'), LOREM * 2, pp='jc=both; spacing after=200'))
B(P(PIC('hills', 5, 3.3, 'behind', dict(x=1.0, y=.1, wrap='none', behind=1), eff='<a:alphaModFix amt="40000"/>'), PIC('star', 2, 1.93, 'in front', dict(x='right', hf='margin', y=.6, wrap='none')), R('One picture behind the text and one in front of it. ', 'b'), LOREM * 3))
B(P(PIC('sink', 3, 2, 'relative', dict(x='outside', hf='page', y='bottom', vf='margin', wrap='square', rel='<wp14:sizeRelH relativeFrom="margin"><wp14:pctWidth>18000</wp14:pctWidth></wp14:sizeRelH><wp14:sizeRelV relativeFrom="margin"><wp14:pctHeight>0</wp14:pctHeight></wp14:sizeRelV>')),
    'One picture sits at the bottom margin, on the outside edge of the page, 18 % of the text width.'))

# ---------------------------------------------------------------- shapes
H1('Drawing shapes and text boxes', 'preset shapes; custom geometry; fills solid, gradient, pattern, picture, transparent; outlines with dashes, compound lines and arrow heads; connectors; shadow, glow, soft edge, 3D bevel; '
   'text box with insets and vertical text; automatic height; linked text boxes; curved text; group with a nested group and a picture; canvas; VML fallback for every shape', 'shape', 'text box')
H2('Preset shapes')
GEO = ('rect roundRect ellipse triangle rtTriangle parallelogram trapezoid diamond pentagon hexagon octagon plus star5 star8 star24 cube can bevel donut noSmoking blockArc heart lightningBolt sun moon cloud smileyFace foldedCorner '
       'frame halfFrame corner diagStripe chord pie teardrop arc bracketPair bracePair rightArrow leftRightArrow upDownArrow quadArrow bentArrow uturnArrow curvedRightArrow stripedRightArrow notchedRightArrow homePlate chevron '
       'wedgeRectCallout wedgeRoundRectCallout wedgeEllipseCallout cloudCallout borderCallout1 ribbon2 verticalScroll wave doubleWave flowChartProcess flowChartDecision flowChartDocument flowChartTerminator flowChartMagneticDisk gear6 funnel').split()
B(P(*[z for i, g in enumerate(GEO) for z in (SH(g, 1.6, 1.3, f=f'accent{i % 6 + 1}', descr=g), ' ')], pp='spacing after=120 line=240 lineRule=auto'), CAP('Figure', f'{len(GEO)} preset shapes', 'fig_presets'))
H2('Fills, lines and effects')


def grad(kind):
    return ('<a:gradFill rotWithShape="1"><a:gsLst><a:gs pos="0"><a:schemeClr val="accent1"/></a:gs><a:gs pos="50000"><a:srgbClr val="FFFFFF"/></a:gs><a:gs pos="100000"><a:schemeClr val="accent2"><a:lumMod val="75000"/></a:schemeClr></a:gs></a:gsLst>' +
            ('<a:lin ang="2700000" scaled="1"/>' if kind == 'lin' else f'<a:path path="{kind}"><a:fillToRect l="50000" t="50000" r="50000" b="50000"/></a:path>') + '</a:gradFill>')


FILLS = [('linear', dict(f=grad('lin'))), ('circle', dict(f=grad('circle'))), ('rectangle', dict(f=grad('rect'))), ('pattern', dict(f='<a:pattFill prst="wdUpDiag"><a:fgClr><a:schemeClr val="accent3"/></a:fgClr><a:bgClr><a:srgbClr val="FFFFFF"/></a:bgClr></a:pattFill>')),
         ('picture', dict(f=f'<a:blipFill dpi="0" rotWithShape="1"><a:blip r:embed="{rel("image", IMG["hills"])}"/><a:srcRect/><a:stretch><a:fillRect/></a:stretch></a:blipFill>')),
         ('tiled', dict(f=f'<a:blipFill dpi="0" rotWithShape="1"><a:blip r:embed="{rel("image", IMG["bullet"])}"/><a:srcRect/><a:tile tx="0" ty="0" sx="100000" sy="100000" flip="none" algn="tl"/></a:blipFill>')),
         ('transparent', dict(f='<a:solidFill><a:schemeClr val="accent1"><a:alpha val="35000"/></a:schemeClr></a:solidFill>')), ('no fill', dict(f='')),
         ('dash', dict(f='bg1', l=ln('accent4', 2.25, '<a:prstDash val="dash"/>'))), ('round dots', dict(f='bg1', l='<a:ln w="38100" cap="rnd"><a:solidFill><a:schemeClr val="accent3"/></a:solidFill><a:prstDash val="sysDot"/><a:round/></a:ln>')),
         ('compound', dict(f='bg1', l='<a:ln w="76200" cmpd="thickThin"><a:solidFill><a:schemeClr val="tx2"/></a:solidFill><a:miter lim="800000"/></a:ln>')), ('no line', dict(f='accent6', l=ln('', 1))),
         ('shadow', dict(f='bg1', extra=_sh)), ('glow', dict(f='bg1', extra='<a:effectLst><a:glow rad="101600"><a:schemeClr val="accent2"><a:alpha val="60000"/></a:schemeClr></a:glow></a:effectLst>')),
         ('soft edge', dict(extra='<a:effectLst><a:softEdge rad="63500"/></a:effectLst>')), ('bevel', dict(f='accent2', extra='<a:scene3d><a:camera prst="orthographicFront"/><a:lightRig rig="threePt" dir="t"/></a:scene3d><a:sp3d><a:bevelT w="101600" h="101600"/></a:sp3d>'))]
B(P(*[z for n, k in FILLS for z in (SH('roundRect', 3.3, 1.3, P(R(n, 'sz=17; color=000000'), s='ShapeText'), **k), '  ')], pp='spacing line=300 lineRule=auto'))
CUST = ('<a:custGeom><a:avLst/><a:gdLst/><a:ahLst/><a:cxnLst/><a:rect l="0" t="0" r="r" b="b"/><a:pathLst><a:path w="200" h="100"><a:moveTo><a:pt x="0" y="50"/></a:moveTo><a:cubicBezTo><a:pt x="40" y="-30"/><a:pt x="70" y="130"/><a:pt x="110" y="50"/></a:cubicBezTo>'
        '<a:quadBezTo><a:pt x="150" y="-20"/><a:pt x="200" y="50"/></a:quadBezTo><a:lnTo><a:pt x="170" y="100"/></a:lnTo><a:lnTo><a:pt x="30" y="100"/></a:lnTo><a:close/></a:path></a:pathLst></a:custGeom>')
B(P('Custom geometry, rotation, an adjusted corner, a flipped arrow and lines: ', SH(CUST, 3, 1.5, f='accent5', descr='custom'), '  ', SH('rect', 1.6, .9, f='accent4', rot=30, descr='rotated'), '   ', SH('roundRect', 2, 1.1, f='accent3', av='<a:gd name="adj" fmla="val 50000"/>', descr='adjusted'), '  ',
    SH('bentArrow', 1.6, 1.3, f='accent1', flip=' flipH="1"', descr='flipped'), '  ', SH('line', 3, .6, f='', l=ln('tx2', 2, '<a:headEnd type="oval" w="med" len="med"/><a:tailEnd type="triangle" w="lg" len="lg"/>'), cxn=True, descr='line'), '  ',
    SH('bentConnector3', 2, 1, f='', l=ln('accent4', 1.5, '<a:prstDash val="sysDash"/><a:tailEnd type="stealth"/>'), cxn=True, descr='elbow'), ' ', SH('curvedConnector3', 2, 1, f='', l=ln('accent3', 1.5, '<a:tailEnd type="arrow"/>'), cxn=True, descr='curve')))
H2('Text boxes')


def bp(x, inner='<a:noAutofit/>'):
    return f'<wps:bodyPr {x}>{inner}</wps:bodyPr>'


_t = P(R('Text box', 'b'), ' with a list and a wide left inset.') + LI('one', N_BUL) + LI('two', N_BUL)
B(P(SH('rect', 5, 3.2, _t, dict(x=0.0, y=.2, wrap='square'), f='lt2', bodypr=bp('rot="0" vert="horz" wrap="square" lIns="180000" tIns="72000" rIns="72000" bIns="72000" anchor="t"')),
    SH('rect', 1.6, 3.2, P('Turned text'), dict(x=6.0, y=.2, wrap='square'), f='FAEBDA', bodypr=bp('rot="0" vert="vert270" wrap="square" anchor="ctr"')),
    SH('rect', 1.6, 3.2, P(R('\u7e26\u66f8\u304d', 'rFonts eastAsia="MS Mincho" hint=eastAsia; lang eastAsia=ja-JP')), dict(x=8.0, y=.2, wrap='square'), f='FAEBDA', bodypr=bp('rot="0" vert="eaVert" wrap="square" anchor="ctr"')),
    SH('rect', 4.5, 1.2, P('This box grows with its text (a:spAutoFit).'), dict(x=12.0, y=.2, wrap='square'), f='', bodypr=bp('rot="0" vert="horz" wrap="square"', '<a:spAutoFit/>')),
    SH('rect', 4.5, 1.6, P(R('Curved text', 'b; sz=40; color=2E6E9E')), dict(x=12.0, y=1.8, wrap='square'), f='', l=ln('', 1), bodypr=bp('rot="0" vert="horz" wrap="none" lIns="0" tIns="0" rIns="0" bIns="0"', '<a:prstTxWarp prst="textArchUp"><a:avLst/></a:prstTxWarp><a:noAutofit/>')), pp='spacing after=1900'),
  P(SH('rect', 5, 2, P('Linked boxes: this text starts in the first box and goes on in the second one. ' + LOREM), dict(x=0.0, y=.2, wrap='topbottom'), f='E3EEF5', tid=1, descr='first linked box', vtb=' style="mso-next-textbox:#ks_linked2"'),
    AC(drawing(NS['wps'], wsp('rect', 5, 2.6, linked=1, f='E3EEF5'), 5, 2.6, 'Shape', 'second linked box', dict(x=8.0, y=.2, wrap='topbottom')),
       '<w:pict><v:rect id="ks_linked2" style="position:absolute;margin-left:226.8pt;margin-top:5.7pt;width:141.7pt;height:73.7pt" fillcolor="#E3EEF5" strokecolor="#22384F"><v:textbox><w:txbxContent/></v:textbox></v:rect></w:pict>'), 'The two boxes above are linked.'))
H2('Groups and canvas')


def gx(x, y, w, h, cw=None, ch=None):
    a, b, c, d = (round(v * CM) for v in (x, y, w, h))
    return f'<a:xfrm><a:off x="{a}" y="{b}"/><a:ext cx="{c}" cy="{d}"/><a:chOff x="0" y="0"/><a:chExt cx="{round((cw or w) * CM)}" cy="{round((ch or h) * CM)}"/></a:xfrm>'


_pic = picxml('star', 1.6, 1.55, 'Star in the group').replace('<a:off x="0" y="0"/>', f'<a:off x="{round(5.4 * CM)}" y="{round(.7 * CM)}"/>')
_grp = ('<wpg:wgp><wpg:cNvGrpSpPr/><wpg:grpSpPr>' + gx(0, 0, 8, 3) + '</wpg:grpSpPr>' + wsp('roundRect', 8, 3, f='lt2', child='Frame') + wsp('ellipse', 2, 1.4, 'one', child='One', x=.4, y=.4) +
        f'<wpg:grpSp><wpg:cNvPr id="{uid("docPr")}" name="Inner group"/><wpg:cNvGrpSpPr/><wpg:grpSpPr>' + gx(2.7, .5, 2.4, 2, 4.8, 4) + '</wpg:grpSpPr>' + wsp('rect', 4.8, 1.8, f='accent3', child='Half size 1') + wsp('rect', 4.8, 1.8, f='accent4', y=2.2, child='Half size 2') +
        '</wpg:grpSp>' + _pic + '</wpg:wgp>')
_can = ('<wpc:wpc><wpc:bg><a:solidFill><a:srgbClr val="F7F3EA"/></a:solidFill></wpc:bg><wpc:whole>' + ln('accent2', 1) + '</wpc:whole>' + wsp('flowChartTerminator', 2.6, 1, P(R('Open tap', 'sz=17'), s='ShapeText'), f='bg1', child='Start', x=.4, y=1) +
        wsp('straightConnector1', 1.2, 0, f='', l=ln('tx2', 1.5, '<a:tailEnd type="triangle"/>'), cxn=True, child='Arrow 1', x=3, y=1.5) + wsp('flowChartDecision', 3, 1.8, P(R('Full?', 'sz=17'), s='ShapeText'), f='FAEBDA', child='Decision', x=4.2, y=.6) +
        wsp('straightConnector1', 1.2, 0, f='', l=ln('tx2', 1.5, '<a:tailEnd type="triangle"/>'), cxn=True, child='Arrow 2', x=7.2, y=1.5) + wsp('flowChartTerminator', 2.6, 1, P(R('Close tap', 'sz=17'), s='ShapeText'), f='bg1', child='End', x=8.4, y=1) + '</wpc:wpc>')


def vgroup(w, h, *kids):
    return f'<w:pict><v:group id="ks_vml{uid("vml")}" style="width:{w * 28.3465:.1f}pt;height:{h * 28.3465:.1f}pt" coordorigin="0,0" coordsize="{round(w * 100)},{round(h * 100)}">' + ''.join(
        f'<v:{t} id="ks_vml{uid("vml")}" style="position:absolute;left:{round(x * 100)};top:{round(y * 100)};width:{round(a * 100)};height:{round(b * 100)}" fillcolor="{f}" strokecolor="#22384F">' +
        (f'<v:textbox inset="1mm,1mm,1mm,1mm"><w:txbxContent>{P(R(s, "sz=17"), s="ShapeText")}</w:txbxContent></v:textbox>' if s else '') + f'</v:{t}>' for t, x, y, a, b, f, s in kids) + '</v:group></w:pict>'


B(P(AC(drawing(NS['wpg'], _grp, 8, 3, 'Group', 'Group with a nested group and a picture'), vgroup(8, 3, ('roundrect', 0, 0, 8, 3, '#EEF2F5', ''), ('oval', .4, .4, 2, 1.4, '#2E6E9E', 'one'), ('rect', 2.7, .5, 2.4, .9, '#4E8F63', ''), ('rect', 2.7, 1.6, 2.4, .9, '#C2553F', '')), 'wpg'), pp='jc=center'), CAP('Figure', 'A group with a nested group and a picture'),
  P(AC(drawing(NS['wpc'], _can, 11.4, 3, 'Canvas', 'Flow chart on a canvas'), vgroup(11.4, 3, ('rect', 0, 0, 11.4, 3, '#F7F3EA', ''), ('roundrect', .4, 1, 2.6, 1, '#FFFFFF', 'Open tap'), ('rect', 4.2, .6, 3, 1.8, '#FAEBDA', 'Full?'), ('roundrect', 8.4, 1, 2.6, 1, '#FFFFFF', 'Close tap')), 'wpc'), pp='jc=center'), CAP('Figure', 'A drawing canvas with connectors'))

# ---------------------------------------------------------------- VML and OLE
H1('VML drawings and embedded objects', 'VML rectangle, ellipse, rounded rectangle, line, polyline, path; gradient fill; shadow; WordArt as a text path; VML group; VML picture; VML text box; embedded workbook as an OLE object with a preview picture', 'VML', 'embedded object')


def VP(x):
    return X(f'<w:pict>{x}</w:pict>')


_s = 'width:85pt;height:42pt'
B(P(VP(f'<v:rect id="ks_v1" style="{_s}" fillcolor="#2E6E9E" strokecolor="#22384F" strokeweight="2pt"><v:shadow on="t" color="#808080" offset="3pt,3pt"/></v:rect>'), '  ', VP(f'<v:oval id="ks_v2" style="{_s}" fillcolor="#D9822B"><v:fill color2="#FFFFFF" angle="45" focus="100%" type="gradient"/></v:oval>'), '  ',
    VP(f'<v:roundrect id="ks_v3" style="{_s}" arcsize="16384f" fillcolor="#4E8F63"><v:stroke dashstyle="dash" weight="2pt"/><v:textbox><w:txbxContent>{P(R("VML text", "color=FFFFFF"), s="ShapeText")}</w:txbxContent></v:textbox></v:roundrect>'), '  ',
    VP(f'<v:shape id="ks_v4" style="{_s}" coordsize="200,100" path="m0,100l100,0,200,100,100,70xe" fillcolor="#C2553F" strokecolor="#22384F"/>')),
  P(VP('<v:line id="ks_v5" style="width:120pt;height:20pt" from="0,0" to="120pt,20pt" strokecolor="#C00000" strokeweight="1.5pt"><v:stroke endarrow="block" startarrow="oval"/></v:line>'), '  ',
    VP('<v:polyline id="ks_v6" style="width:90pt;height:30pt" points="0,30pt,20pt,0,45pt,30pt,65pt,0,90pt,30pt" filled="f" strokecolor="#2E6E9E" strokeweight="2pt"/>')),
  P('VML text path: ', VP(WM + wordart('Kitchen sink', 220, 40, '', '#2E6E9E'))), P('VML picture: ', VP(f'<v:shape id="ks_v7" style="width:85pt;height:57pt" stroked="f"><v:imagedata r:id="{rel("image", IMG["hills"])}" o:title="Hills"/></v:shape>'), '  VML group: ',
    vgroup(6, 1.6, ('rect', 0, 0, 2.6, 1.6, '#DCE9F2', 'left'), ('oval', 3.2, 0, 2.6, 1.6, '#FAEBDA', 'right')).join(('<w:r>', '</w:r>'))))


def xlsx(rows):
    """Smallest workbook that Excel accepts: one sheet, numbers and inline strings."""
    M = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'
    sheet = ''.join(f'<row r="{i + 1}">' + ''.join((f'<c r="{chr(65 + j)}{i + 1}"><v>{v}</v></c>' if not isinstance(v, str) else f'<c r="{chr(65 + j)}{i + 1}" t="inlineStr"><is><t>{escape(v)}</t></is></c>')
                                                 for j, v in enumerate(r) if v != '') + '</row>' for i, r in enumerate(rows))
    CT = 'application/vnd.openxmlformats-officedocument.spreadsheetml.'
    return pack([
        ('[Content_Types].xml', XML + '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/>'
         f'<Override PartName="/xl/workbook.xml" ContentType="{CT}sheet.main+xml"/><Override PartName="/xl/worksheets/sheet1.xml" ContentType="{CT}worksheet+xml"/><Override PartName="/xl/styles.xml" ContentType="{CT}styles+xml"/></Types>'),
        ('_rels/.rels', rels_xml([(RT + '/officeDocument', 'xl/workbook.xml', False)])), ('xl/workbook.xml', XML + f'<workbook xmlns="{M}" xmlns:r="{RT}"><sheets><sheet name="Sheet1" sheetId="1" r:id="rId1"/></sheets></workbook>'),
        ('xl/_rels/workbook.xml.rels', rels_xml([(RT + '/worksheet', 'worksheets/sheet1.xml', False), (RT + '/styles', 'styles.xml', False)])), ('xl/worksheets/sheet1.xml', XML + f'<worksheet xmlns="{M}"><sheetData>{sheet}</sheetData></worksheet>'),
        ('xl/styles.xml', XML + f'<styleSheet xmlns="{M}"><fonts count="1"><font><sz val="11"/><name val="Calibri"/><family val="2"/></font></fonts><fills count="2"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill></fills>'
         '<borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders><cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs><cellXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/></cellXfs>'
         '<cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles></styleSheet>')])


def pack(files):
    b = io.BytesIO()
    with zipfile.ZipFile(b, 'w', zipfile.ZIP_DEFLATED) as z:
        for n, d in files:
            i = zipfile.ZipInfo(n, (2026, 1, 15, 9, 0, 0))
            i.compress_type, i.external_attr = zipfile.ZIP_DEFLATED, 0o600 << 16
            z.writestr(i, d)
    return b.getvalue()


OLE = [['Item', 'Litres'], ['Tap', 12.5], ['Kettle', 1.75], ['Bucket', 9.75]]
add('word/embeddings/Microsoft_Excel_Worksheet.xlsx', xlsx(OLE))
_grid = [('rect', x, y, 118, 30, 'FFFFFF' if y else 'DCE9F2') for y in range(0, 128, 32) for x in (1, 121)] + [('rect', 10 + 120 * c, 12 + 32 * r, 60 - 12 * r + 10 * c, 8, '51616F') for r in range(4) for c in (0, 1)]
IMG['ole'] = media('image9.png', png(240, 128, _grid, '8FA3B5', 1))
B(P('Embedded workbook (double-click to edit): ', X(f'<w:object w:dxaOrig="3600" w:dyaOrig="1920"><v:shape id="ks_ole1" style="width:180pt;height:96pt" o:ole=""><v:imagedata r:id="{rel("image", IMG["ole"])}" o:title=""/></v:shape>'
    f'<o:OLEObject Type="Embed" ProgID="Excel.Sheet.12" ShapeID="ks_ole1" DrawAspect="Content" ObjectID="_1700000001" r:id="{rel("package", "embeddings/Microsoft_Excel_Worksheet.xlsx")}"/></w:object>')))

# ---------------------------------------------------------------- charts
H1('Charts', 'clustered column with data labels; line with markers, trend line and error bars; column and line with a second axis; pie with an exploded slice; doughnut; stacked area in percent; scatter; bubble; radar; stock; 3D column; horizontal bars; '
   'titles, legends, axis titles, grid lines, number formats, log scale; embedded workbook for each chart', 'chart')
CATS = ['Mon', 'Tue', 'Wed', 'Thu', 'Fri']
DATA = [('Cups', [4, 6, 5, 8, 7]), ('Plates', [8, 2, 3, 5, 6]), ('Bowls', [1, 3, 7, 4, 2])]


def ctx(sz=900, b=0):
    return f'<a:bodyPr/><a:lstStyle/><a:p><a:pPr><a:defRPr sz="{sz}" b="{b}"/></a:pPr>'


def ctitle(t, sz=1100):
    return f'<c:title><c:tx><c:rich>{ctx(sz, 1)}<a:r><a:rPr lang="en-US" sz="{sz}" b="1"/><a:t>{t}</a:t></a:r></a:p></c:rich></c:tx><c:overlay val="0"/></c:title>'


def numref(tag, col, v, first=2):
    return f'<c:{tag}><c:numRef><c:f>Sheet1!${col}${first}:${col}${first + len(v) - 1}</c:f><c:numCache><c:formatCode>General</c:formatCode><c:ptCount val="{len(v)}"/>' + ''.join(f'<c:pt idx="{i}"><c:v>{x}</c:v></c:pt>' for i, x in enumerate(v)) + f'</c:numCache></c:numRef></c:{tag}>'


def ser(i, name, v, mid='', end='', kind='cat', color=None, line=False, cats=CATS, vals=None, sp=None):
    col = chr(66 + i)
    c = color or f'accent{i + 1}'
    spx = sp if sp is not None else ('<c:spPr>' + (ln(c, 2.25) if line else fill(c)) + '</c:spPr>')
    cat = f'<c:cat><c:strRef><c:f>Sheet1!$A$2:$A${len(cats) + 1}</c:f><c:strCache><c:ptCount val="{len(cats)}"/>' + ''.join(f'<c:pt idx="{k}"><c:v>{x}</c:v></c:pt>' for k, x in enumerate(cats)) + '</c:strCache></c:strRef></c:cat>'
    return (f'<c:ser><c:idx val="{i}"/><c:order val="{i}"/><c:tx><c:strRef><c:f>Sheet1!${col}$1</c:f><c:strCache><c:ptCount val="1"/><c:pt idx="0"><c:v>{name}</c:v></c:pt></c:strCache></c:strRef></c:tx>{spx}{mid}' + (vals or cat + numref('val', col, v)) + end + '</c:ser>')


def dl(**k):
    d = dict(showLegendKey=0, showVal=0, showCatName=0, showSerName=0, showPercent=0, showBubbleSize=0)
    p = k.pop('pos', '')
    d.update(k)
    return '<c:dLbls>' + (f'<c:dLblPos val="{p}"/>' if p else '') + ''.join(f'<c:{a} val="{b}"/>' for a, b in d.items()) + '</c:dLbls>'


def axes(a=111, b=222, title='', fmt='General', grid=True, val='', cross='autoZero', delc=0, vpos='l', cpos='b', kind='cat', crosses2='', bt='between', xt=''):
    g = '<c:majorGridlines><c:spPr>' + ln('D5DCE2', .5) + '</c:spPr></c:majorGridlines>' if grid else ''
    h = f'<c:axId val="{a}"/><c:scaling><c:orientation val="minMax"/></c:scaling><c:delete val="{delc}"/><c:axPos val="{cpos}"/>{ctitle(xt, 900) if xt else ""}<c:numFmt formatCode="General" sourceLinked="0"/><c:majorTickMark val="out"/><c:minorTickMark val="none"/><c:tickLblPos val="nextTo"/><c:crossAx val="{b}"/><c:crosses val="autoZero"/>'
    ca = f'<c:catAx>{h}<c:auto val="1"/><c:lblAlgn val="ctr"/><c:lblOffset val="100"/><c:noMultiLvlLbl val="0"/></c:catAx>' if kind == 'cat' else f'<c:valAx>{h}<c:crossBetween val="midCat"/></c:valAx>'
    return ca + (f'<c:valAx><c:axId val="{b}"/><c:scaling>{val}</c:scaling><c:delete val="0"/><c:axPos val="{vpos}"/>{g}{ctitle(title, 900) if title else ""}<c:numFmt formatCode="{fmt}" sourceLinked="0"/><c:majorTickMark val="out"/><c:minorTickMark val="none"/>'
                 f'<c:tickLblPos val="nextTo"/><c:crossAx val="{a}"/><c:crosses val="{cross}"/><c:crossBetween val="{bt}"/></c:valAx>')


AX = '<c:axId val="111"/><c:axId val="222"/>'
MM = '<c:orientation val="minMax"/>'
VC = '<c:varyColors val="0"/>'
charts = []


def CHART(title, plot, rows, legend='b', view='', w=8.1, h=5.4, blanks='gap'):
    n = len(charts) + 1
    charts.append(title)
    wb = f'word/embeddings/Microsoft_Excel_Worksheet{n}.xlsx'
    add(wb, xlsx(rows))
    x = (XML + f'<c:chartSpace {ns("c", "a", "r")}><c:date1904 val="0"/><c:lang val="en-US"/><c:roundedCorners val="0"/><c:chart>{ctitle(title)}<c:autoTitleDeleted val="0"/>{view}<c:plotArea><c:layout/>{plot}</c:plotArea>' +
         (f'<c:legend><c:legendPos val="{legend}"/><c:overlay val="0"/></c:legend>' if legend else '') + f'<c:plotVisOnly val="1"/><c:dispBlanksAs val="{blanks}"/></c:chart><c:spPr>{fill("bg1")}{ln("D5DCE2", .75)}</c:spPr>'
         '<c:txPr><a:bodyPr/><a:lstStyle/><a:p><a:pPr><a:defRPr sz="900"/></a:pPr><a:endParaRPr lang="en-US"/></a:p></c:txPr><c:externalData r:id="rId1"><c:autoUpdate val="0"/></c:externalData></c:chartSpace>')
    add(f'word/charts/chart{n}.xml', x, 'application/vnd.openxmlformats-officedocument.drawingml.chart+xml')
    rels[f'charts/chart{n}.xml'] = [(RT + '/package', f'../embeddings/Microsoft_Excel_Worksheet{n}.xlsx', False)]
    return X(drawing(NS['c'], f'<c:chart xmlns:c="{NS["c"]}" r:id="{rel("chart", f"charts/chart{n}.xml")}"/>', w, h, 'Chart', title))


TBLD = [[''] + [n for n, _ in DATA]] + [[c] + [v[i] for _, v in DATA] for i, c in enumerate(CATS)]
S = lambda **k: ''.join(ser(i, n, v, **k) for i, (n, v) in enumerate(DATA))
MK = '<c:marker><c:symbol val="{}"/><c:size val="7"/></c:marker>'
_x, _y1, _y2 = [1, 2, 4, 6, 9], [2, 3, 7, 5, 9], [5, 4, 4, 2, 1]


def xy(i, name, y, extra=''):
    return ser(i, name, y, line=True, mid=MK.format('circle') + extra, vals=numref('xVal', 'A', _x) + numref('yVal', chr(66 + i), y), end='<c:smooth val="1"/>')


HLC = [('High', [9, 8, 9, 7, 8]), ('Low', [3, 2, 4, 3, 5]), ('Close', [6, 7, 5, 4, 7])]
PIEPT = '<c:explosion val="0"/>' + ''.join(f'<c:dPt><c:idx val="{i}"/><c:bubble3D val="0"/>{"<c:explosion val=" + chr(34) + "18" + chr(34) + "/>" if i == 1 else ""}<c:spPr>{fill(f"accent{i + 1}")}{ln("bg1", 1)}</c:spPr></c:dPt>' for i in range(5))
CH = [
    CHART('Column, data labels', f'<c:barChart><c:barDir val="col"/><c:grouping val="clustered"/>{VC}{S(mid="<c:invertIfNegative val=" + chr(34) + "0" + chr(34) + "/>" + dl(showVal=1, pos="outEnd"))}<c:gapWidth val="80"/><c:overlap val="-10"/>{AX}</c:barChart>' + axes(title='Pieces', val=MM), TBLD),
    CHART('Line, trend and error bars', f'<c:lineChart><c:grouping val="standard"/>{VC}' + ser(0, *DATA[0], line=True, mid=MK.format('diamond') + '<c:trendline><c:spPr>' + ln('accent4', 1.5, '<a:prstDash val="dash"/>') + '</c:spPr><c:trendlineType val="linear"/><c:dispRSqr val="0"/><c:dispEq val="0"/></c:trendline>'
          '<c:errBars><c:errDir val="y"/><c:errBarType val="both"/><c:errValType val="fixedVal"/><c:noEndCap val="0"/><c:val val="1"/></c:errBars>', end='<c:smooth val="0"/>') + ser(1, *DATA[1], line=True, mid=MK.format('square'), end='<c:smooth val="1"/>') + f'<c:marker val="1"/>{AX}</c:lineChart>' + axes(val=MM), [r[:3] for r in TBLD]),
    CHART('Two axes', f'<c:barChart><c:barDir val="col"/><c:grouping val="stacked"/>{VC}' + ''.join(ser(i, *DATA[i], mid='<c:invertIfNegative val="0"/>') for i in (0, 1)) + f'<c:gapWidth val="60"/><c:overlap val="100"/>{AX}</c:barChart><c:lineChart><c:grouping val="standard"/>{VC}' +
          ser(2, 'Percent', [.2, .35, .3, .6, .8], line=True, mid=MK.format('triangle'), end='<c:smooth val="0"/>') + '<c:marker val="1"/><c:axId val="333"/><c:axId val="444"/></c:lineChart>' + axes(val=MM) + axes(333, 444, fmt='0%', grid=False, val=MM, cross='max', delc=1, vpos='r'),
          [TBLD[0][:3] + ['Percent']] + [r[:3] + [p] for r, p in zip(TBLD[1:], [.2, .35, .3, .6, .8])], 'r'),
    CHART('Pie, one slice pulled out', '<c:pieChart><c:varyColors val="1"/>' + ser(0, *DATA[0], sp='', mid=PIEPT + dl(showCatName=1, showPercent=1, pos='bestFit')) + '<c:firstSliceAng val="30"/></c:pieChart>', [r[:2] for r in TBLD], ''),
    CHART('Doughnut, two rings', '<c:doughnutChart><c:varyColors val="1"/>' + ''.join(ser(i, *DATA[i], sp='', mid=PIEPT.replace('<c:explosion val="18"/>', '').replace('<c:explosion val="0"/>', '')) for i in (0, 1)) + '<c:firstSliceAng val="0"/><c:holeSize val="45"/></c:doughnutChart>', [r[:3] for r in TBLD], 'r'),
    CHART('Area, 100 % stacked', f'<c:areaChart><c:grouping val="percentStacked"/>{VC}{S()}{AX}</c:areaChart>' + axes(val=MM, fmt='0%', bt='midCat'), TBLD, 't'),
    CHART('Scatter, smooth lines', f'<c:scatterChart><c:scatterStyle val="smoothMarker"/>{VC}' + xy(0, 'Rise', _y1) + xy(1, 'Fall', _y2) + f'{AX}</c:scatterChart>' + axes(kind='val', val=MM, title='Level', xt='Minutes', bt='midCat'), [['X', 'Rise', 'Fall']] + [list(r) for r in zip(_x, _y1, _y2)]),
    CHART('Bubble', f'<c:bubbleChart>{VC}' + ser(0, 'Bubbles', _y1, mid='<c:invertIfNegative val="0"/>', vals=numref('xVal', 'A', _x) + numref('yVal', 'B', _y1) + numref('bubbleSize', 'C', _y2) + '<c:bubble3D val="0"/>') + f'<c:bubbleScale val="60"/><c:showNegBubbles val="0"/>{AX}</c:bubbleChart>' + axes(kind='val', val=MM, bt='midCat'),
          [['X', 'Bubbles', 'Size']] + [list(r) for r in zip(_x, _y1, _y2)], ''),
    CHART('Radar', f'<c:radarChart><c:radarStyle val="marker"/>{VC}' + ''.join(ser(i, *DATA[i], line=True, mid=MK.format('circle')) for i in (0, 1)) + f'{AX}</c:radarChart>' + axes(val=MM), [r[:3] for r in TBLD], 'r'),
    CHART('Stock, high, low, close', '<c:stockChart>' + ''.join(ser(i, n, v, sp='<c:spPr>' + ln('', 2) + '</c:spPr>', mid=MK.format('none' if i < 2 else 'dash'), end='<c:smooth val="0"/>') for i, (n, v) in enumerate(HLC)) + f'<c:hiLowLines><c:spPr>{ln("tx2", 1.25)}</c:spPr></c:hiLowLines>{AX}</c:stockChart>' + axes(val=MM),
          [[''] + [n for n, _ in HLC]] + [[c] + [v[i] for _, v in HLC] for i, c in enumerate(CATS)], ''),
    CHART('3D column', f'<c:bar3DChart><c:barDir val="col"/><c:grouping val="clustered"/>{VC}{S(mid="<c:invertIfNegative val=" + chr(34) + "0" + chr(34) + "/>")}<c:gapWidth val="80"/><c:shape val="cylinder"/>{AX}<c:axId val="0"/></c:bar3DChart>' + axes(val=MM), TBLD, view='<c:view3D><c:rotX val="15"/><c:rotY val="20"/><c:rAngAx val="1"/></c:view3D>'),
    CHART('Horizontal bars, log scale', f'<c:barChart><c:barDir val="bar"/><c:grouping val="clustered"/><c:varyColors val="1"/>' + ser(0, 'Drops', [3, 25, 180, 1400, 9000], mid='<c:invertIfNegative val="0"/>') + f'<c:gapWidth val="50"/>{AX}</c:barChart>' + axes(val='<c:logBase val="10"/>' + MM, fmt='#,##0', cpos='l', vpos='b'),
          [['', 'Drops']] + [[c, v] for c, v in zip(CATS, [3, 25, 180, 1400, 9000])], '')]
for i in range(0, 12, 2):
    B(P(CH[i], ' ', CH[i + 1], pp='jc=center; spacing after=80'))
B(CAP('Figure', f'{len(CH)} chart types, each with an embedded workbook', 'fig_charts'))

# ---------------------------------------------------------------- SmartArt
H1('SmartArt', 'diagram with data, layout, quick style and colour parts; stored drawing part for readers without a layout engine; own layout definition', 'SmartArt')
LO, QS, CS = 'urn:example:kitchen-sink:layout:row', 'urn:example:kitchen-sink:quickstyle:plain', 'urn:example:kitchen-sink:colors:accents'
STEPS = ['Fill the sink', 'Wash up', 'Drain it', 'Dry the plates']


def gid(k, i=0):
    return f'{{4B495300-{k:04X}-4000-8000-{i:012X}}}'


_pts = (f'<dgm:pt modelId="{gid(1)}" type="doc"><dgm:prSet loTypeId="{LO}" loCatId="process" qsTypeId="{QS}" qsCatId="simple" csTypeId="{CS}" csCatId="colorful" phldr="0"/><dgm:spPr/><dgm:t><a:bodyPr/><a:lstStyle/><a:p><a:endParaRPr lang="en-US"/></a:p></dgm:t></dgm:pt>')
_cx, _pp = '', f'<dgm:pt modelId="{gid(5)}" type="pres"><dgm:prSet presAssocID="{gid(1)}" presName="row" presStyleCnt="0"><dgm:presLayoutVars><dgm:dir/><dgm:resizeHandles val="exact"/></dgm:presLayoutVars></dgm:prSet><dgm:spPr/></dgm:pt>'
_pc = f'<dgm:cxn modelId="{gid(9)}" type="presOf" srcId="{gid(1)}" destId="{gid(5)}" srcOrd="0" destOrd="0" presId="{LO}"/>'
_sp, NSTEP, _ord = '', len(STEPS), 0
for i, t in enumerate(STEPS):
    e = '<dgm:spPr/><dgm:t><a:bodyPr/><a:lstStyle/><a:p><a:endParaRPr lang="en-US"/></a:p></dgm:t></dgm:pt>'
    _pts += (f'<dgm:pt modelId="{gid(2, i)}"><dgm:prSet phldr="0"/><dgm:spPr/><dgm:t><a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr lang="en-US"/><a:t>{t}</a:t></a:r></a:p></dgm:t></dgm:pt>'
             f'<dgm:pt modelId="{gid(3, i)}" type="parTrans" cxnId="{gid(8, i)}"><dgm:prSet/>{e}<dgm:pt modelId="{gid(4, i)}" type="sibTrans" cxnId="{gid(8, i)}"><dgm:prSet/>{e}')
    _cx += f'<dgm:cxn modelId="{gid(8, i)}" srcId="{gid(1)}" destId="{gid(2, i)}" srcOrd="{i}" destOrd="0" parTransId="{gid(3, i)}" sibTransId="{gid(4, i)}"/>'
    _pp += f'<dgm:pt modelId="{gid(6, i)}" type="pres"><dgm:prSet presAssocID="{gid(2, i)}" presName="node" presStyleLbl="node1" presStyleIdx="{i}" presStyleCnt="{NSTEP}"><dgm:presLayoutVars><dgm:bulletEnabled val="1"/></dgm:presLayoutVars></dgm:prSet><dgm:spPr/></dgm:pt>'
    _pc += f'<dgm:cxn modelId="{gid(10, i)}" type="presOf" srcId="{gid(2, i)}" destId="{gid(6, i)}" srcOrd="0" destOrd="0" presId="{LO}"/><dgm:cxn modelId="{gid(11, i)}" type="presParOf" srcId="{gid(5)}" destId="{gid(6, i)}" srcOrd="{_ord}" destOrd="0" presId="{LO}"/>'
    _ord += 1
    if i < NSTEP - 1:
        _pp += f'<dgm:pt modelId="{gid(7, i)}" type="pres"><dgm:prSet presAssocID="{gid(4, i)}" presName="gap" presStyleCnt="0"/><dgm:spPr/></dgm:pt>'
        _pc += f'<dgm:cxn modelId="{gid(12, i)}" type="presParOf" srcId="{gid(5)}" destId="{gid(7, i)}" srcOrd="{_ord}" destOrd="0" presId="{LO}"/>'
        _ord += 1
    W, G, HH = 1200000, 160000, 900000
    xf = f'<a:off x="{i * (W + G)}" y="450000"/><a:ext cx="{W}" cy="{HH}"/>'
    _sp += (f'<dsp:sp modelId="{gid(6, i)}"><dsp:nvSpPr><dsp:cNvPr id="0" name=""/><dsp:cNvSpPr/></dsp:nvSpPr><dsp:spPr><a:xfrm>{xf}</a:xfrm><a:prstGeom prst="roundRect"><a:avLst/></a:prstGeom>{fill(f"accent{i + 1}")}{ln("lt1", 1)}</dsp:spPr>'
            '<dsp:style><a:lnRef idx="2"><a:scrgbClr r="0" g="0" b="0"/></a:lnRef><a:fillRef idx="1"><a:scrgbClr r="0" g="0" b="0"/></a:fillRef><a:effectRef idx="0"><a:scrgbClr r="0" g="0" b="0"/></a:effectRef><a:fontRef idx="minor"><a:schemeClr val="lt1"/></a:fontRef></dsp:style>'
            f'<dsp:txBody><a:bodyPr spcFirstLastPara="0" vert="horz" wrap="square" lIns="57150" tIns="57150" rIns="57150" bIns="57150" numCol="1" spcCol="1270" anchor="ctr" anchorCtr="0"><a:noAutofit/></a:bodyPr><a:lstStyle/><a:p><a:pPr marL="0" lvl="0" indent="0" algn="ctr" defTabSz="666750"><a:lnSpc><a:spcPct val="90000"/></a:lnSpc><a:spcBef><a:spcPct val="0"/></a:spcBef><a:buNone/></a:pPr><a:r><a:rPr lang="en-US" sz="1500" kern="1200"/><a:t>{t}</a:t></a:r></a:p></dsp:txBody><dsp:txXfrm>{xf}</dsp:txXfrm></dsp:sp>')
MSREL = 'http://schemas.microsoft.com/office/2007/relationships/diagramDrawing'
DCT = 'application/vnd.openxmlformats-officedocument.drawingml.'
_dr = rel(MSREL, 'diagrams/drawing1.xml')
_dx = ns('dgm', 'a')
add('word/diagrams/data1.xml', XML + f'<dgm:dataModel {_dx}><dgm:ptLst>{_pts}{_pp}</dgm:ptLst><dgm:cxnLst>{_cx}{_pc}</dgm:cxnLst><dgm:bg/><dgm:whole/><dgm:extLst><a:ext uri="http://schemas.microsoft.com/office/drawing/2008/diagram">'
    f'<dsp:dataModelExt xmlns:dsp="{NS["dsp"]}" relId="{_dr}" minVer="http://schemas.openxmlformats.org/drawingml/2006/diagram"/></a:ext></dgm:extLst></dgm:dataModel>', DCT + 'diagramData+xml')
add('word/diagrams/drawing1.xml', XML + f'<dsp:drawing {ns("dgm", "dsp", "a")}><dsp:spTree><dsp:nvGrpSpPr><dsp:cNvPr id="0" name=""/><dsp:cNvGrpSpPr/></dsp:nvGrpSpPr><dsp:grpSpPr/>{_sp}</dsp:spTree></dsp:drawing>', 'application/vnd.ms-office.drawingml.diagramDrawing+xml')


def smp(n):
    p = '<dgm:pt modelId="0" type="doc"/>' + ''.join(f'<dgm:pt modelId="{i}"><dgm:prSet phldr="1"/></dgm:pt>' for i in range(1, n + 1))
    return f'<dgm:dataModel><dgm:ptLst>{p}</dgm:ptLst><dgm:cxnLst>' + ''.join(f'<dgm:cxn modelId="{i + 10}" srcId="0" destId="{i}" srcOrd="{i - 1}" destOrd="0"/>' for i in range(1, n + 1)) + '</dgm:cxnLst><dgm:bg/><dgm:whole/></dgm:dataModel>'


_blank = f'<dgm:shape xmlns:r="{RT}" r:blip=""><dgm:adjLst/></dgm:shape>'
add('word/diagrams/layout1.xml', XML + f'<dgm:layoutDef {_dx} uniqueId="{LO}"><dgm:title val="Kitchen sink row"/><dgm:desc val="Rounded boxes in a row"/><dgm:catLst><dgm:cat type="process" pri="1000"/></dgm:catLst><dgm:sampData>{smp(3)}</dgm:sampData><dgm:styleData>{smp(2)}</dgm:styleData><dgm:clrData>{smp(4)}</dgm:clrData>'
    '<dgm:layoutNode name="row"><dgm:varLst><dgm:dir/><dgm:resizeHandles val="exact"/></dgm:varLst><dgm:choose name="Name0"><dgm:if name="Name1" func="var" arg="dir" op="equ" val="norm"><dgm:alg type="lin"><dgm:param type="linDir" val="fromL"/></dgm:alg></dgm:if><dgm:else name="Name2"><dgm:alg type="lin"><dgm:param type="linDir" val="fromR"/></dgm:alg></dgm:else></dgm:choose>'
    + _blank + '<dgm:presOf/><dgm:constrLst><dgm:constr type="w" for="ch" forName="node" refType="w"/><dgm:constr type="h" for="ch" forName="node" refType="w" refFor="ch" refForName="node" fact="0.75"/><dgm:constr type="w" for="ch" forName="gap" refType="w" refFor="ch" refForName="node" fact="0.13"/>'
    '<dgm:constr type="primFontSz" for="ch" forName="node" op="equ" val="65"/></dgm:constrLst><dgm:ruleLst/><dgm:forEach name="Name3" axis="ch" ptType="node"><dgm:layoutNode name="node"><dgm:varLst><dgm:bulletEnabled val="1"/></dgm:varLst><dgm:alg type="tx"/>'
    f'<dgm:shape xmlns:r="{RT}" type="roundRect" r:blip=""><dgm:adjLst/></dgm:shape><dgm:presOf axis="desOrSelf" ptType="node"/><dgm:constrLst><dgm:constr type="lMarg" refType="primFontSz" fact="0.3"/><dgm:constr type="rMarg" refType="primFontSz" fact="0.3"/><dgm:constr type="tMarg" refType="primFontSz" fact="0.3"/><dgm:constr type="bMarg" refType="primFontSz" fact="0.3"/></dgm:constrLst>'
    '<dgm:ruleLst><dgm:rule type="primFontSz" val="5" fact="NaN" max="NaN"/></dgm:ruleLst></dgm:layoutNode><dgm:forEach name="Name4" axis="followSib" ptType="sibTrans" cnt="1"><dgm:layoutNode name="gap"><dgm:alg type="sp"/>' + _blank + '<dgm:presOf/><dgm:constrLst/><dgm:ruleLst/></dgm:layoutNode></dgm:forEach></dgm:forEach></dgm:layoutNode></dgm:layoutDef>', DCT + 'diagramLayout+xml')
_z = '<a:scrgbClr r="0" g="0" b="0"/>'
_s3 = '<dgm:scene3d><a:camera prst="orthographicFront"/><a:lightRig rig="threePt" dir="t"/></dgm:scene3d>'
add('word/diagrams/quickStyle1.xml', XML + f'<dgm:styleDef {_dx} uniqueId="{QS}"><dgm:title val="Kitchen sink plain"/><dgm:desc val=""/><dgm:catLst><dgm:cat type="simple" pri="1000"/></dgm:catLst><dgm:scene3d><a:camera prst="orthographicFront"/><a:lightRig rig="threePt" dir="t"/></dgm:scene3d>' + ''.join(
    f'<dgm:styleLbl name="{n}">{_s3}<dgm:sp3d/><dgm:txPr/><dgm:style><a:lnRef idx="2">{_z}</a:lnRef><a:fillRef idx="1">{_z}</a:fillRef><a:effectRef idx="0">{_z}</a:effectRef><a:fontRef idx="minor"><a:schemeClr val="lt1"/></a:fontRef></dgm:style></dgm:styleLbl>' for n in ('node0', 'node1', 'lnNode1', 'vennNode1', 'alignNode1', 'sibTrans2D1')) + '</dgm:styleDef>', DCT + 'diagramStyle+xml')
add('word/diagrams/colors1.xml', XML + f'<dgm:colorsDef {_dx} uniqueId="{CS}"><dgm:title val="Kitchen sink accents"/><dgm:desc val=""/><dgm:catLst><dgm:cat type="colorful" pri="1000"/></dgm:catLst>' + ''.join(
    f'<dgm:styleLbl name="{n}"><dgm:fillClrLst meth="repeat">' + ''.join(f'<a:schemeClr val="accent{i}"/>' for i in range(1, 5)) + '</dgm:fillClrLst><dgm:linClrLst meth="repeat"><a:schemeClr val="lt1"/></dgm:linClrLst><dgm:effectClrLst/><dgm:txLinClrLst/><dgm:txFillClrLst/><dgm:txEffectClrLst/></dgm:styleLbl>' for n in ('node0', 'node1', 'lnNode1', 'vennNode1', 'alignNode1', 'sibTrans2D1')) + '</dgm:colorsDef>', DCT + 'diagramColors+xml')
_ids = [rel(t, f'diagrams/{n}1.xml') for t, n in (('diagramData', 'data'), ('diagramLayout', 'layout'), ('diagramQuickStyle', 'quickStyle'), ('diagramColors', 'colors'))]
B(P(X(drawing(NS['dgm'], f'<dgm:relIds xmlns:dgm="{NS["dgm"]}" r:dm="{_ids[0]}" r:lo="{_ids[1]}" r:qs="{_ids[2]}" r:cs="{_ids[3]}"/>', 14.67, 5, 'Diagram', 'Four steps in a row')), pp='jc=center'), CAP('Figure', 'SmartArt with four steps in a row'),
  P('Expected: ' + ', '.join(STEPS) + ', in four rounded boxes with four theme colours.'))

# ---------------------------------------------------------------- equations
H1('Equations', 'inline and display equations; fractions stacked, skewed, linear and without a bar; roots; sub- and superscripts, also in front; sums, products and integrals with limits; delimiters; matrix; '
   'equation array with aligned signs; accents, bars and braces; limits; functions; border box; phantom; math fonts; justification; equation number', 'equation')


def mr(t, p=''):
    return f'<m:r>{f"<m:rPr>{p}</m:rPr>" if p else ""}<w:rPr><w:rFonts w:ascii="Cambria Math" w:hAnsi="Cambria Math"/></w:rPr><m:t xml:space="preserve">{escape(t)}</m:t></m:r>'


CP = '<m:ctrlPr><w:rPr><w:rFonts w:ascii="Cambria Math" w:hAnsi="Cambria Math"/><w:i/></w:rPr></m:ctrlPr>'


def M(tag, p='', **parts_):
    """Math object: M('f', num=..., den=...); plain strings become math runs."""
    return f'<m:{tag}><m:{tag}Pr>{p}{CP}</m:{tag}Pr>' + ''.join(f'<m:{k.rstrip("_")}>{v if v.startswith("<") or not v else mr(v)}</m:{k.rstrip("_")}>' for k, v in parts_.items()) + f'</m:{tag}>'


def mv(n, v):
    return f'<m:{n} m:val="{v}"/>'


def D(e, a='(', b=')'):
    return M('d', mv('begChr', a) + mv('endChr', b), e=e)


def NARY(c, sub, sup, e, loc='undOvr'):
    return M('nary', mv('chr', c) + mv('limLoc', loc) + (mv('subHide', 1) if not sub else '') + (mv('supHide', 1) if not sup else ''), sub=sub, sup=sup, e=e)


def FR(n, d, t=''):
    return M('f', mv('type', t) if t else '', num=n, den=d)


def SUP(e, s):
    return M('sSup', e=e, sup=s)


def OM(*x, jc=''):
    return P(f'<m:oMathPara>{"<m:oMathParaPr>" + mv("jc", jc) + "</m:oMathParaPr>" if jc else ""}' + ''.join(f'<m:oMath>{y}</m:oMath>' for y in x) + '</m:oMathPara>')


def MAT(rows, cols):
    return M('m', '<m:mcs><m:mc><m:mcPr>' + mv('count', cols) + mv('mcJc', 'center') + '</m:mcPr></m:mc></m:mcs>').replace('</m:m>', '') + ''.join('<m:mr>' + ''.join(f'<m:e>{x if x.startswith("<") else mr(x)}</m:e>' for x in r) + '</m:mr>' for r in rows) + '</m:m>'


B(P('Inline: the area is ', f'<m:oMath>{mr("A=\u03c0")}{SUP("r", "2")}</m:oMath>', ' and a fraction in the line is ', f'<m:oMath>{FR("a+b", "2")}</m:oMath>', '.'),
  OM(mr('x=') + FR(mr('-b\u00b1') + M('rad', mv('degHide', 1), deg='', e=SUP('b', '2') + mr('-4ac')), '2a')),
  OM(NARY('\u2211', 'k=1', 'n', 'k') + mr('=') + FR(mr('n') + D('n+1'), '2')), OM(NARY('\u222b', '0', '\u221e', SUP('e', mr('-') + SUP('x', '2')) + mr('dx'), 'subSup') + mr('=') + FR(M('rad', mv('degHide', 1), deg='', e='\u03c0'), '2')),
  OM(NARY('\u220f', 'i=1', '3', M('sSub', e='p', sub='i')) + mr('   ') + NARY('\u222c', 'D', '', 'f(x,y) dA', 'subSup') + mr('   ') + NARY('\u22c3', 'i', '', M('sSub', e='A', sub='i'))),
  OM(mr('A=') + D(MAT([['1', '0', '0'], ['0', 'cos \u03b8', '-sin \u03b8'], ['0', 'sin \u03b8', 'cos \u03b8']], 3), '[', ']') + mr('   ') + D(MAT([['a', 'b'], ['c', 'd']], 2), '|', '|') + mr('=ad-bc')),
  OM(mr('f') + D('x') + mr('=') + D(M('eqArr', e=mr('x,  &x\u22650')).replace('</m:eqArr>', '<m:e>' + mr('-x,  &x<0') + '</m:e></m:eqArr>'), '{', '')),
  OM(FR('1', '2') + mr('   ') + FR('1', '2', 'skw') + mr('   ') + FR('1', '2', 'lin') + mr('   ') + D(FR('n', 'k', 'noBar')) + mr('   ') + M('rad', '', deg='3', e='x+1') + mr('   ') + M('sSubSup', e='T', sub='i', sup='j') + mr('   ') + M('sPre', sub='92', sup='235', e='U'), jc='left'),
  OM(M('acc', mv('chr', '\u0302'), e='a') + mr('  ') + M('acc', mv('chr', '\u20d7'), e='v') + mr('  ') + M('bar', mv('pos', 'top'), e='x+y') + mr('  ') + M('groupChr', mv('chr', '\u23df') + mv('pos', 'bot') + mv('vertJc', 'top'), e='a+b+c') + mr('  ') +
     M('limUpp', e=M('groupChr', mv('chr', '\u23de') + mv('pos', 'top') + mv('vertJc', 'bot'), e='n+n'), lim='2n') + mr('  ') + M('borderBox', e='E=m') + mr('  a') + M('phant', mv('show', 0), e='gap') + mr('b'), jc='center'),
  OM(M('func', fName=M('limLow', e=mr('lim', mv('sty', 'p')), lim='x\u21920'), e=FR(M('func', fName=mr('sin', mv('sty', 'p')), e='x'), 'x')) + mr('=1'), mr('second equation in the same paragraph'), jc='right'),
  OM(mr('ABC', mv('scr', 'double-struck')) + mr(' ABC', mv('scr', 'fraktur')) + mr(' ABC', mv('scr', 'script')) + mr(' bold', mv('sty', 'b')) + mr(' upright', mv('sty', 'p')) + mr(' plain text', '<m:nor/>')),
  OM(M('eqArr', mv('maxDist', 1), e=mr('E=m') + SUP('c', '2') + mr('#') + D('1'))))

# ---------------------------------------------------------------- tracked changes
H1('Tracked changes', 'insertion and deletion by two authors; deletion inside an insertion; inserted and deleted paragraph mark; moved text; character format change; paragraph format and style change; '
   'inserted and deleted table rows; inserted and deleted table cells; table, row, cell and grid property change; inserted numbering; numbering change; inserted picture; section property change', 'tracked changes')
H2('Text and paragraphs')
B(P('Alice adds ', INS('an inserted phrase'), ' and removes ', DEL('a deleted phrase'), '. Bob ', INS('adds his own words', 'Bob Example'), ' and ', DEL('takes some away', 'Bob Example'), '.'),
  P('Bob deletes part of what Alice inserted: ', INS('kept words ' if False else R('kept words ') + DEL('and dropped words', 'Bob Example') + R(' and more kept words')), '.'),
  P('This paragraph mark is inserted, so it was one paragraph with the next.', raw='').replace('<w:p>', f'<w:p><w:pPr><w:rPr><w:ins {TA()}/></w:rPr></w:pPr>', 1), P('The second half of the split paragraph.'),
  P('This paragraph mark is deleted, ').replace('<w:p>', f'<w:p><w:pPr><w:rPr><w:del {TA("Bob Example")}/></w:rPr></w:pPr>', 1), P('so both lines become one when the change is accepted.'),
  P('Format change: ', R('now bold and red', 'b; color=C00000', f'<w:rPrChange {TA()}><w:rPr><w:i/></w:rPr></w:rPrChange>'), ' was italic before.'),
  P('Paragraph format change: this was left aligned with the default style, now it is centred and shaded.', pp='shd=clear color=auto fill=E3EEF5; jc=center', raw=f'<w:pPrChange {TA("Bob Example")}><w:pPr><w:jc w:val="left"/></w:pPr></w:pPrChange>'),
  P('Style change from Quote to the default style.', raw=f'<w:pPrChange {TA()}><w:pPr><w:pStyle w:val="Quote"/></w:pPr></w:pPrChange>'))
_mf, _mt = uid(), uid()
B(P('Moved text, old place: ', f'<w:moveFromRangeStart w:id="{_mf}" w:author="Alice Example" w:date="{DATE}" w:name="move1"/><w:moveFrom {TA()}>{R("this sentence moves down. ")}</w:moveFrom><w:moveFromRangeEnd w:id="{_mf}"/>', 'The rest stays.'),
  P('Moved text, new place: ', f'<w:moveToRangeStart w:id="{_mt}" w:author="Alice Example" w:date="{DATE}" w:name="move1"/><w:moveTo {TA()}>{R("this sentence moves down. ")}</w:moveTo><w:moveToRangeEnd w:id="{_mt}"/>', 'End.'),
  P('Inserted numbering', s='ListParagraph').replace('<w:pStyle w:val="ListParagraph"/>', f'<w:pStyle w:val="ListParagraph"/><w:numPr><w:ilvl w:val="0"/><w:numId w:val="{N_BUL}"/><w:ins {TA()}/></w:numPr>'),
  LI('Numbering changed from a bullet to a number', N_FIVE, raw=f'<w:pPrChange {TA("Bob Example")}><w:pPr><w:pStyle w:val="ListParagraph"/><w:numPr><w:ilvl w:val="0"/><w:numId w:val="{N_BUL}"/></w:numPr></w:pPr></w:pPrChange>'),
  P('Inserted picture: ', INS(PIC('star', 1, .97, 'Inserted star')), '.'))
H2('Tables')


def tp(t, how):
    """Table paragraph whose text and mark are inserted or deleted."""
    x = INS(R(t)) if how == 'ins' else DEL(t)
    return f'<w:p><w:pPr><w:pStyle w:val="TableText"/><w:rPr><w:{how} {TA()}/></w:rPr></w:pPr>{x}</w:p>'


B(P('An inserted row, a deleted row, an inserted cell and a deleted cell:'),
  T([2409] * 4, [['Row 1', 'b', 'c', 'd'], ('', [C(tp(t, 'ins')) for t in ('Inserted row', 'b', 'c', 'd')], f'<w:ins {TA()}/>'), ('', [C(tp(t, 'del')) for t in ('Deleted row', 'b', 'c', 'd')], f'<w:del {TA()}/>'),
                 ['Row 4', C(tp('inserted cell', 'ins'), ('', f'<w:cellIns {TA("Bob Example")}/>')), C(tp('deleted cell', 'del'), ('', f'<w:cellDel {TA("Bob Example")}/>')), 'd']]), P(),
  P('Changed table, row and cell properties (was left aligned, without a fixed row height and without shading):'),
  T([2000, 2000], [('trHeight=600 hRule=atLeast', [C('New shading', ('shd=clear color=auto fill=FAEBDA; vAlign=center', f'<w:tcPrChange {TA()}><w:tcPr><w:tcW w:w="2000" w:type="dxa"/></w:tcPr></w:tcPrChange>')), 'b'], f'<w:trPrChange {TA()}><w:trPr/></w:trPrChange>'), ['c', 'd']], pr='jc=center',
    raw=f'<w:tblPrChange {TA("Bob Example")}><w:tblPr><w:tblStyle w:val="KsGrid"/><w:tblW w:w="4000" w:type="dxa"/></w:tblPr></w:tblPrChange>')
  .replace('</w:tblGrid>', f'<w:tblGridChange w:id="{uid()}"><w:tblGrid><w:gridCol w:w="2500"/><w:gridCol w:w="1500"/></w:tblGrid></w:tblGridChange></w:tblGrid>', 1), P('The section ends below with a tracked change of its margins.'))
_x = sect('type=nextPage', STD)
B(P(s='SectionEnd', raw=_x.replace('</w:sectPr>', f'<w:sectPrChange {TA()}>' + sect('type=nextPage', page=PAGE.replace('right=1134', 'right=1701')) + '</w:sectPrChange></w:sectPr>')))

# ---------------------------------------------------------------- comments
H1('Comments', 'comment on a range; comment over two paragraphs; reply; resolved thread; comment without a range; comment with formatting and two paragraphs; second author; comment on a picture; comment in a table; overlapping comments', 'comment')
_c1 = len(comments)
B(P('This ', CR(CR(R('phrase has a comment'), 'Is this the right word?'), 'Yes, and this is a reply.', 'Bob Example', parent=_c1), ' and this ', CR(CR(R('phrase has a resolved thread'), 'Please check the drain.', 'Bob Example', done=1), 'Done.', parent=_c1 + 2, done=1), '.'))
# replies share the range of their parent
_i = len(comments)
_two = CR('@@MID@@', [R('A comment over two paragraphs with ') + R('bold', 'b') + R(' text.'), 'And a second paragraph.'])
_s, _e = _two.split('@@MID@@')
B(P('Comment range starts here ', _s, 'and goes on'), P('until here', _e, ' in the next paragraph.'), P('A comment on a single point', CR('', 'No text is selected here.', 'Bob Example'), ' has no range text.'),
  P('A picture with a comment: ', CR(PIC('star', 1, .97, 'Star'), 'Nice star.', 'Bob Example')), T([4000, 4000], [[C(P(CR(R('Comment in a cell'), 'In a table cell.'), s='TableText')), 'plain cell']]))
_ov1 = CR('@@MID@@', 'First of two overlapping comments.').split('@@MID@@')
_ov2 = CR('@@MID@@', 'Second of two overlapping comments.', 'Bob Example').split('@@MID@@')
B(P('Overlap: ', _ov1[0], 'one ', _ov2[0], 'both ', _ov1[1], 'two', _ov2[1], '.'))

# ---------------------------------------------------------------- content controls
H1('Content controls', 'rich text; plain text; combo box; drop-down list; date picker; check box; picture; group; building block gallery; inline, block, row and cell level; placeholder text; locked control; '
   'title and tag; appearance and colour (w15); data binding to a custom XML part; two controls bound to the same value; repeating section', 'content control')
PH = 'rStyle=PlaceholderText'


def dd(tag, opts, last=''):
    return f'<w:{tag}{last}>' + ''.join(f'<w:listItem w:displayText="{t}" w:value="{v}"/>' for t, v in opts) + f'</w:{tag}>'


def w15(a='', c=''):
    return (f'<w15:color w15:val="{c}"/>' if False else (f'<w15:color w:val="{c}"/>' if c else '')) + (f'<w15:appearance w15:val="{a}"/>' if a else '')


_opt = [('Steel', 'steel'), ('Ceramic', 'ceramic'), ('Stone', 'stone')]


def CB(on, title):
    return SDT(R('\u2612' if on else '\u2610', 'rFonts ascii="MS Gothic" hAnsi="MS Gothic" eastAsia="MS Gothic" hint=eastAsia'),
               f'<w14:checkbox><w14:checked w14:val="{on}"/><w14:checkedState w14:val="2612" w14:font="MS Gothic"/><w14:uncheckedState w14:val="2610" w14:font="MS Gothic"/></w14:checkbox>', title)


B(P('Rich text: ', SDT(R('some ') + R('bold', 'b') + R(' text'), title='Rich text', tag='rich'), ', plain text: ', SDT(R('one style only'), '<w:text w:multiLine="1"/>', 'Plain text', 'plain'), ', placeholder: ', SDT(R('Click or tap here to enter text.', PH), '<w:text/>', 'Empty', plc=True), '.'),
  P('Combo box: ', SDT(R('Copper (typed in)'), dd('comboBox', _opt), 'Material'), ', drop-down: ', SDT(R('Ceramic'), dd('dropDownList', _opt, ' w:lastValue="ceramic"'), 'Material'), ', date: ',
    SDT(R('15 January 2026'), '<w:date w:fullDate="2026-01-15T00:00:00Z"><w:dateFormat w:val="d MMMM yyyy"/><w:lid w:val="en-GB"/><w:storeMappedDataAs w:val="dateTime"/><w:calendar w:val="gregorian"/></w:date>', 'Date'), ', check boxes: ', CB(1, 'On'), ' on, ', CB(0, 'Off'), ' off.'),
  P('Shown as tags: ', SDT(R('green tags'), '<w:text/>', 'Tags', raw15=w15('tags', '4E8F63')), ', hidden frame: ', SDT(R('no frame'), '<w:text/>', 'Hidden', raw15=w15('hidden')), ', cannot be deleted: ', SDT(R('locked control'), '<w:text/>', 'Locked', lock='sdtLocked'), ', cannot be edited: ', SDT(R('locked content'), '<w:text/>', 'Locked content', lock='contentLocked'), '.'),
  P('Picture control: ', SDT(PIC('sink', 2.4, 1.6, 'Picture in a control'), '<w:picture/>', 'Picture'), ', gallery: ', SDT(R('Choose a building block.', PH), '<w:docPartList><w:docPartGallery w:val="Quick Parts"/></w:docPartList>', 'Gallery', plc=True), '.'),
  SDT(P('A block-level control around two paragraphs.') + P('Second paragraph in the same control.'), title='Block', raw15=w15('boundingBox', 'D9822B')),
  SDT(P('A group: only the control inside can be edited: ', SDT(R('edit me'), '<w:text/>', 'Inside')), '<w:group/>', 'Group'))


def bound(path, text, kind='<w:text/>', title=''):
    return SDT(R(text), kind, title, bind=(path, DATA_ID, KSMAP))


ITEMS = [('Tap', '2'), ('Drain', '1'), ('Sponge', '5')]
H2('Data binding and repeating section')
B(P('Bound to the custom XML part: ', bound('/ks:data[1]/ks:owner[1]', 'Alice Example', title='Owner'), ', and again (edit one, the other follows): ', bound('/ks:data[1]/ks:owner[1]', 'Alice Example', title='Owner again'), ', bound date: ',
    bound('/ks:data[1]/ks:checked[1]', '15/01/2026', '<w:date w:fullDate="2026-01-15T00:00:00Z"><w:dateFormat w:val="dd/MM/yyyy"/><w:lid w:val="en-GB"/><w:storeMappedDataAs w:val="date"/><w:calendar w:val="gregorian"/></w:date>', 'Checked on'), '.'),
  T([4000, 2000], [['Part (repeating section)', 'Count'], SDT(''.join(SDT('<w:tr>' + ''.join(
      f'<w:tc><w:tcPr><w:tcW w:w="{w}" w:type="dxa"/></w:tcPr>{P(bound(f"/ks:data[1]/ks:item[{i + 1}]/ks:{k}[1]", v), s="TableText")}</w:tc>' for w, k, v in ((4000, 'name', n), (2000, 'count', c))) + '</w:tr>',
      '<w15:repeatingSectionItem/>') for i, (n, c) in enumerate(ITEMS)), f'<w15:repeatingSection><w15:sectionTitle w15:val="Part"/></w15:repeatingSection>'.replace('w15:val', 'w:val'), 'Parts',
      raw15=f'<w15:dataBinding w:prefixMappings="{KSMAP}" w:xpath="/ks:data[1]/ks:item" w:storeItemID="{DATA_ID}"/>')], style='KsTable', look='0420'), P(),
  T([3000, 3000], [['Cell-level control in the next cell', C('@@CELL@@')], SDT('<w:tr>' + ''.join(f'<w:tc><w:tcPr><w:tcW w:w="3000" w:type="dxa"/></w:tcPr>{P(t, s="TableText")}</w:tc>' for t in ('Row-level', 'control')) + '</w:tr>', title='Row')]))
body[-1] = re.sub(r'<w:tc>(?:(?!<w:tc>).)*@@CELL@@.*?</w:tc>', lambda m: SDT('<w:tc><w:tcPr><w:tcW w:w="3000" w:type="dxa"/></w:tcPr>' + P('in a cell', s='TableText') + '</w:tc>', title='Cell'), body[-1])

# ---------------------------------------------------------------- legacy forms
H1('Legacy form fields', 'text field; text field with a default, a maximum length and an upper-case format; number and date field; calculated field; check box on and off, exact size; drop-down with a chosen entry; help and status text; disabled field', 'form field')


def FFL(name, kind, inner, res, enabled=1, helpt=''):
    ff = f'<w:ffData><w:name w:val="{name}"/><w:enabled w:val="{enabled}"/><w:calcOnExit w:val="0"/>' + (f'<w:helpText w:type="text" w:val="{helpt}"/><w:statusText w:type="text" w:val="{helpt}"/>' if helpt else '') + inner + '</w:ffData>'
    return BM(name, F(kind, res, ff=ff) if res is not None else X(f'<w:fldChar w:fldCharType="begin">{ff}</w:fldChar>') + X(f'<w:instrText xml:space="preserve"> {kind} </w:instrText>') + X('<w:fldChar w:fldCharType="end"/>'))


def TI(x=''):
    return f'<w:textInput>{x}</w:textInput>'


B(P('Name: ', FFL('Text1', 'FORMTEXT', TI(), '\u2002' * 5, helpt='Type your name'), ', upper case, 10 characters: ', FFL('Text2', 'FORMTEXT', TI('<w:default w:val="SINK"/><w:maxLength w:val="10"/><w:format w:val="UPPERCASE"/>'), 'SINK'), '.'),
  P('Number: ', FFL('Number1', 'FORMTEXT', TI('<w:type w:val="number"/><w:default w:val="12.5"/><w:format w:val="0.00"/>'), '12.50'), ', date: ', FFL('Date1', 'FORMTEXT', TI('<w:type w:val="date"/><w:default w:val="15/01/2026"/><w:format w:val="dd/MM/yyyy"/>'), '15/01/2026'), ', calculated: ',
    FFL('Calc1', 'FORMTEXT', TI('<w:type w:val="calculated"/><w:default w:val="=Number1*2"/><w:format w:val="0.00"/>'), '25.00', 0), '.'),
  P('Check boxes: ', FFL('Check1', 'FORMCHECKBOX', '<w:checkBox><w:sizeAuto/><w:default w:val="1"/></w:checkBox>', None), ' on, ', FFL('Check2', 'FORMCHECKBOX', '<w:checkBox><w:size w:val="32"/><w:default w:val="0"/></w:checkBox>', None), ' off, 16 pt, ', FFL('Check3', 'FORMCHECKBOX', '<w:checkBox><w:sizeAuto/><w:default w:val="0"/><w:checked/></w:checkBox>', None, 0), ' on and disabled.'),
  P('Drop-down: ', FFL('Dropdown1', 'FORMDROPDOWN', '<w:ddList><w:result w:val="1"/><w:listEntry w:val="Steel"/><w:listEntry w:val="Ceramic"/><w:listEntry w:val="Stone"/></w:ddList>', None), ' (the second entry, Ceramic, is chosen).'))

# ---------------------------------------------------------------- scripts
H1('Scripts and writing directions', 'Arabic; Hebrew; mixed directions with numbers; direction override and embedding; Arabic justification; right-to-left list; Chinese simplified and traditional; Japanese with ruby; Korean; East Asian line breaking and spacing; two lines in one; '
   'horizontal text in vertical text; Thai; Devanagari; Greek, Cyrillic, Vietnamese; emoji and a character outside the BMP; right-to-left section; vertical section with a character grid', 'script', 'right-to-left')
AR = 'rtl; cs; rFonts cs=Arial; lang bidi=ar-SA'
HE = 'rtl; cs; rFonts cs="Times New Roman"; lang bidi=he-IL'
AT = '\u0627\u0644\u0645\u0627\u0621 \u064a\u062c\u0631\u064a \u0641\u064a \u062d\u0648\u0636 \u0627\u0644\u0645\u0637\u0628\u062e \u0648\u0627\u0644\u0623\u0637\u0628\u0627\u0642 \u062a\u0646\u062a\u0638\u0631 \u0639\u0644\u0649 \u0627\u0644\u0631\u0641. '
HT = '\u05d4\u05de\u05d9\u05dd \u05d6\u05d5\u05e8\u05de\u05d9\u05dd \u05d1\u05db\u05d9\u05d5\u05e8 \u05d4\u05de\u05d8\u05d1\u05d7 \u05d5\u05d4\u05e6\u05dc\u05d7\u05d5\u05ea \u05de\u05d7\u05db\u05d5\u05ea \u05e2\u05dc \u05d4\u05de\u05d3\u05e3. '
EA = 'rFonts eastAsia="{}" ascii="{}" hAnsi="{}" hint=eastAsia; lang eastAsia={}'


def ea(t, f, l, x=''):
    return R(t, EA.format(f, f, f, l) + '; ' + x)


JA = '\u53f0\u6240\u306e\u6d41\u3057\u53f0\u306b\u6c34\u304c\u6d41\u308c\u3001\u304a\u76bf\u304c\u68da\u3067\u5f85\u3063\u3066\u3044\u307e\u3059\u3002\u300c\u6d17\u3044\u7269\u306f\u7d42\u308f\u308a\u307e\u3057\u305f\u304b\u3002\u300d\u30b9\u30dd\u30f3\u30b8\u306f\u4e09\u3064\u3042\u308a\u307e\u3059\u3002'
H2('Arabic and Hebrew')
B(P(R(AT * 2, AR), pp='bidi'), P(R(HT * 2, HE), pp='bidi'), P(R(AT, AR), R('Kitchen Sink 2026', 'lang=en-US'), R(' \u0661\u0662\u0663 (45 kg) ', AR), R(HT, HE), pp='bidi'),
  P('English with ', R('\u062d\u0648\u0636 \u0627\u0644\u0645\u0637\u0628\u062e', AR), ' and ', R('\u05db\u05d9\u05d5\u05e8 \u05d4\u05de\u05d8\u05d1\u05d7', HE), ', 12.5 litres.'), P(R(AT * 3, AR + '; b; bCs; szCs=28'), pp='bidi; jc=lowKashida'),
  P('Override: ', f'<w:bdo w:val="rtl">{R("abc 123")}</w:bdo>', ' (shown as 321 cba), embedding: ', f'<w:dir w:val="rtl">{R("abc 123")}</w:dir>', '.'),
  LI([R('\u0623\u0648\u0644\u0627', AR)], N_FMT['arabicAlpha'], pp='bidi'), LI([R('\u062b\u0627\u0646\u064a\u0627', AR)], N_FMT['arabicAlpha'], pp='bidi'))
H2('East Asian')


def ruby(b, r):
    f = 'rFonts ascii="MS Mincho" hAnsi="MS Mincho" eastAsia="MS Mincho" hint=eastAsia'
    return X('<w:ruby><w:rubyPr><w:rubyAlign w:val="distributeSpace"/><w:hps w:val="12"/><w:hpsRaise w:val="22"/><w:hpsBaseText w:val="24"/><w:lid w:val="ja-JP"/></w:rubyPr>'
             f'<w:rt>{R(r, f + "; sz=12")}</w:rt><w:rubyBase>{R(b, f + "; sz=24")}</w:rubyBase></w:ruby>')


ZH = '\u53a8\u623f\u6c34\u69fd\u91cc\u7684\u6c34\u5728\u6d41\uff0c\u76d8\u5b50\u5728\u67b6\u5b50\u4e0a\u7b49\u5f85\u3002\u6211\u4eec\u6709\u4e09\u5757\u6d77\u7ef5\u548c\u4e24\u628a\u5237\u5b50\u3002'
B(P(ea(ZH * 2, 'SimSun', 'zh-CN'), pp='ind firstLineChars=200 firstLine=420; kinsoku; overflowPunct; autoSpaceDE; autoSpaceDN; topLinePunct'), P(ea('\u5eda\u623f\u6c34\u69fd\u88e1\u7684\u6c34\u5728\u6d41\uff0c\u76e4\u5b50\u5728\u67b6\u5b50\u4e0a\u7b49\u5f85\u3002', 'PMingLiU', 'zh-TW')),
  P(ea(JA, 'MS Mincho', 'ja-JP'), ea(' Kitchen2026\u5e74 ', 'MS Mincho', 'ja-JP')), P(ruby('\u53f0\u6240', '\u3060\u3044\u3069\u3053\u308d'), ea('\u306e', 'MS Mincho', 'ja-JP', 'sz=24'), ruby('\u6c34', '\u307f\u305a'), ea(' (ruby text)', 'MS Mincho', 'ja-JP')),
  P(ea('\ubd80\uc5cc \uc2f1\ud06c\ub300\uc5d0 \ubb3c\uc774 \ud750\ub974\uace0 \uc811\uc2dc\uac00 \uc120\ubc18\uc5d0\uc11c \uae30\ub2e4\ub9bd\ub2c8\ub2e4. \uc2a4\ud3f0\uc9c0\ub294 \uc138 \uac1c \uc788\uc2b5\ub2c8\ub2e4.', 'Malgun Gothic', 'ko-KR'), pp='wordWrap'),
  P('Two lines in one: ', ea('\u7e26\u66f8\u304d\u6a2a\u66f8\u304d', 'MS Mincho', 'ja-JP', 'sz=28; eastAsianLayout id=1001 combine=1 combineBrackets=round'), ' and emphasis dots: ', ea('\u6ce8\u610f', 'MS Mincho', 'ja-JP', 'em=dot'), '.'))
H2('Thai, Indic and other scripts')
B(P(R('\u0e19\u0e49\u0e33\u0e44\u0e2b\u0e25\u0e43\u0e19\u0e2d\u0e48\u0e32\u0e07\u0e25\u0e49\u0e32\u0e07\u0e08\u0e32\u0e19 \u0e41\u0e25\u0e30\u0e08\u0e32\u0e19\u0e23\u0e2d\u0e2d\u0e22\u0e39\u0e48\u0e1a\u0e19\u0e0a\u0e31\u0e49\u0e19 ' * 3, 'cs; rFonts cs=Tahoma ascii=Tahoma hAnsi=Tahoma; lang bidi=th-TH'), pp='jc=thaiDistribute'),
  P(R('\u0930\u0938\u094b\u0908 \u0915\u0947 \u0938\u093f\u0902\u0915 \u092e\u0947\u0902 \u092a\u093e\u0928\u0940 \u092c\u0939 \u0930\u0939\u093e \u0939\u0948 \u0914\u0930 \u0925\u093e\u0932\u093f\u092f\u093e\u0901 \u0936\u0947\u0932\u094d\u092b \u092a\u0930 \u0939\u0948\u0902\u0964', 'cs; rFonts cs=Mangal ascii=Mangal hAnsi=Mangal; lang bidi=hi-IN')),
  P(R('\u03a4\u03bf \u03bd\u03b5\u03c1\u03cc \u03c4\u03c1\u03ad\u03c7\u03b5\u03b9 \u03c3\u03c4\u03bf\u03bd \u03bd\u03b5\u03c1\u03bf\u03c7\u03cd\u03c4\u03b7. ', 'lang=el-GR'), R('\u0412\u043e\u0434\u0430 \u0442\u0435\u0447\u0451\u0442 \u0432 \u0440\u0430\u043a\u043e\u0432\u0438\u043d\u0443. ', 'lang=ru-RU'), R('N\u01b0\u1edbc ch\u1ea3y trong b\u1ed3n r\u1eeda. ', 'lang=vi-VN'),
    'Combining: e\u0301 a\u0308 n\u0303. Emoji: ', R('\U0001f6b0 \U0001f37d\ufe0f', 'rFonts ascii="Segoe UI Emoji" hAnsi="Segoe UI Emoji"'), '. Outside the BMP: ', ea('\U00020bb7', 'MS Mincho', 'ja-JP'), '.'))
SEC('type=nextPage', STD, text='Next: a right-to-left section with two columns.')
B(P(R('\u0642\u0633\u0645 \u0645\u0646 \u0627\u0644\u064a\u0645\u064a\u0646 \u0625\u0644\u0649 \u0627\u0644\u064a\u0633\u0627\u0631', AR + '; bCs; szCs=32'), pp='bidi'), P(R(AT * 8, AR), pp='bidi; jc=both'), P(R(HT * 8, HE), pp='bidi; jc=both'), P('The first column is on the right.', pp='bidi=0'))
SEC('type=nextPage; bidi; rtlGutter; cols num=2 sep=1 space=567', text='End of the right-to-left section.')
B(P(ea('\u7e26\u66f8\u304d\u306e\u30da\u30fc\u30b8', 'MS Mincho', 'ja-JP', 'sz=32')), P(ea(JA * 2, 'MS Mincho', 'ja-JP')), P(ruby('\u53f0\u6240', '\u3060\u3044\u3069\u3053\u308d'), ea('\u306b\u306f\u76bf\u304c', 'MS Mincho', 'ja-JP', 'sz=24'), ea('12', 'MS Mincho', 'ja-JP', 'sz=24; eastAsianLayout id=1002 vert=1 vertCompress=1'), ea('\u679a\u3042\u308a\u307e\u3059\u3002', 'MS Mincho', 'ja-JP', 'sz=24')),
  P('Latin text in a vertical section is turned by 90 degrees.'))
SEC('type=nextPage; textDirection=tbRl; docGrid type=linesAndChars linePitch=400 charSpace=1000', page='pgSz w=16838 h=11906 orient=landscape; pgMar top=1417 right=1134 bottom=1134 left=1134 header=709 footer=567 gutter=0', text='End of the vertical section.')

# ---------------------------------------------------------------- breaks and characters
H1('Breaks and special characters', 'line break; line break that clears a wrapped picture; page break inside a paragraph; no-break space and no-break hyphen; soft hyphen; tab and position tab with a leader; symbol element; carriage return element; spaces of different widths; zero-width characters; typographic quotes; '
   'permission range; proofing marks', 'special characters')
B(P('Line one\nline two after a line break.'), P(PIC('star', 2, 1.93, 'Star', dict(x='left', y=.1, wrap='square')), 'Text beside the picture', X('<w:br w:type="textWrapping" w:clear="all"/>'), 'and text below it, after a break that clears both sides.'),
  P('No-break space: 10\u00a0kg, no-break hyphen: 555', X('<w:noBreakHyphen/>'), '1234, soft hyphens: extra', X('<w:softHyphen/>'), 'ordi', X('<w:softHyphen/>'), 'nary, carriage return element:', X('<w:cr/>'), 'next line.'),
  P('Position tabs: left', X('<w:ptab w:relativeTo="margin" w:alignment="center" w:leader="dot"/>'), 'centre', X('<w:ptab w:relativeTo="margin" w:alignment="right" w:leader="underscore"/>'), 'right'),
  P('Symbols: ', *[z for f, c in (('Wingdings', 'F0FC'), ('Wingdings', 'F04A'), ('Symbol', 'F0B7'), ('Symbol', 'F061')) for z in (X(f'<w:sym w:font="{f}" w:char="{c}"/>'), ' ')], ' (tick, smile, bullet, alpha).'),
  P('Spaces: en[\u2002] em[\u2003] thin[\u2009] figure[\u2007] narrow no-break[\u202f] zero width[\u200b] word joiner[\u2060] ideographic[\u3000]'), P('Quotes: \u201cdouble\u201d \u2018single\u2019 \u201eGerman\u201c \u00abFrench\u00bb, ellipsis \u2026, en dash 1\u20132, section \u00a7 5, \u20ac 12.50, 50 \u2030, \u00bd, \u2122'),
  P(f'<w:permStart w:id="{uid()}" w:edGrp="everyone"/>', R('A range that everyone may edit'), f'<w:permEnd w:id="{_n["mark"]}"/>', ' if the document were protected. ', '<w:proofErr w:type="spellStart"/>', R('Mispeled'), '<w:proofErr w:type="spellEnd"/>', ' word with stored proofing marks.'),
  P('Before a page break in the same paragraph', X('<w:br w:type="page"/>'), 'and after it.'))

# ---------------------------------------------------------------- settings
H1('Document settings', 'compatibility mode 15; automatic hyphenation with zone and limit; default tab stop; even and odd headers; document variables; protection stored but switched off; theme colour mapping; math defaults; footnote and endnote settings; core, extended and custom properties; web settings; font table; people part; latent style defaults', 'settings', 'hyphenation')
B(T([4800, 4838], [['Setting', 'Value in this file'], *[[a, b] for a, b in (('Compatibility mode', '15'), ('Default tab stop', '1.25 cm (709 twips)'), ('Automatic hyphenation', 'on, zone 0.63 cm, at most 2 lines in a row, words in capitals not hyphenated'), ('Different odd and even headers', 'on'), ('Track changes', 'off'), ('Document protection', 'forms only, enforcement off'),
                                                                               ('Document variable KsVariable', 'value of a document variable'), ('Default language', 'en-GB, East Asian ja-JP, complex scripts ar-SA'))]], style='KsTable', look='0420'), P(),
  P('Hyphenation sample: extraordinarily uncharacteristic dishwashing responsibilities notwithstanding, internationalisation considerations unquestionably necessitate comprehensive documentation.', pp='jc=both; ind left=2835 right=3685; pBdr{left=single sz=4 space=4 color=8CBBDB; right=single sz=4 space=4 color=8CBBDB}'))
H1('The end', 'end of the document; endnotes follow; last section with its own properties')
B(P('The endnotes come after this line, separated by their own separator.'))
LAST = sect('endnotePr{numFmt=lowerRoman}; type=nextPage; pgNumType fmt=decimal', STD)

# ================================================================ generated lists
nums_by = {}
for lv, n, t, m in heads:
    nums_by.setdefault(t, (n, m))


def toc():
    out = []
    for i, (lv, n, t, m) in enumerate(heads):
        link = f'<w:hyperlink w:anchor="{m}" w:history="1">{R(n + chr(9) + t, "rStyle=Hyperlink; noProof")}{X("<w:tab/>", "noProof; webHidden")}{F(f"PAGEREF {m} \\h", pg("h", i), "noProof; webHidden")}</w:hyperlink>'
        pre = (X('<w:fldChar w:fldCharType="begin"/>') + X('<w:instrText xml:space="preserve"> TOC \\o "1-2" \\h \\z \\u </w:instrText>') + X('<w:fldChar w:fldCharType="separate"/>')) if i == 0 else ''
        out.append(P(pre + link, s=f'TOC{lv}'))
    out.append(P(X('<w:fldChar w:fldCharType="end"/>')))
    return SDT(''.join(out), '<w:docPartObj><w:docPartGallery w:val="Table of Contents"/><w:docPartUnique/></w:docPartObj>')


def tof(kind):
    lst, key = (figs, 'f') if kind == 'Figure' else (tabs_, 't')
    out = ''
    for i, (t, m) in enumerate(lst):
        link = f'<w:hyperlink w:anchor="{m}" w:history="1">{R(f"{kind} {i + 1}: {t}", "rStyle=Hyperlink; noProof")}{X("<w:tab/>", "noProof; webHidden")}{F(f"PAGEREF {m} \\h", pg(key, i), "noProof; webHidden")}</w:hyperlink>'
        pre = (X('<w:fldChar w:fldCharType="begin"/>') + X(f'<w:instrText xml:space="preserve"> TOC \\h \\z \\c "{kind}" </w:instrText>') + X('<w:fldChar w:fldCharType="separate"/>')) if i == 0 else ''
        out += P(pre + link + (X('<w:fldChar w:fldCharType="end"/>') if i == len(lst) - 1 else ''), s='TableofFigures')
    return out


def index():
    ent = {}
    for t, i in xe:
        ent.setdefault(t, []).append(pg('h', i))
    ent['long table'] = [pg('t', 1)]
    ent['basin'], ent['sink'], ent['sink:kitchen'] = ['See sink'], [], [pg('h', _sink)]
    out, letter = [], ''
    for t in sorted(ent, key=str.lower):
        if t[0].upper() != letter:
            letter = t[0].upper()
            out.append(P(letter, s='IndexHeading', pp='keepNext'))
        t2 = t.split(':')[-1]
        pages = ', '.join(dict.fromkeys(ent[t]))
        out.append(P(t2 + (f', {pages}' if pages and t != 'basin' else '. See sink' if t == 'basin' else ''), s='Index2' if ':' in t else 'Index1'))
    b = X('<w:fldChar w:fldCharType="begin"/>') + X('<w:instrText xml:space="preserve"> INDEX \\h "A" \\c "1" \\e ", " \\z "2057" </w:instrText>') + X('<w:fldChar w:fldCharType="separate"/>')
    out[0] = out[0].replace('<w:r>', b + '<w:r>', 1)
    out[-1] = out[-1].replace('</w:p>', X('<w:fldChar w:fldCharType="end"/>') + '</w:p>')
    return ''.join(out)


doc = ''.join(body)
for k, f in (('@@TOC@@', toc), ('@@TOF:Figure@@', lambda: tof('Figure')), ('@@TOF:Table@@', lambda: tof('Table')), ('@@INDEX@@', index)):
    doc = doc.replace(k, f())
doc = re.sub(r'@@H:(.*?)@@', lambda m: nums_by[m[1]][1], doc)
doc = re.sub(r'@@N:(.*?)@@', lambda m: nums_by[m[1]][0], doc)
WML = 'application/vnd.openxmlformats-officedocument.wordprocessingml.'
add('word/document.xml', XML + f'<w:document {WNS}><w:body>{doc}{LAST}</w:body></w:document>', WML + 'document.main+xml')


# ================================================================ other parts
def bord(k='single', z=4, c='8FA3B5', sides='top left bottom right insideH insideV'):
    return '; '.join(f'{s}={k} sz={z} space=0 color={c}' for s in sides.split())


styles = []


def ST(sid, name, typ='paragraph', based='', nxt='', link='', ui=99, flags='', ppr='', rpr='', raw='', default=False, custom=None, alias=''):
    c = custom if custom is not None else sid.startswith(('Ks', 'Covers', 'Section', 'Shape', 'Table', 'Tabbed', 'Code')) and sid not in ('TableNormal', 'TableofFigures')
    styles.append(f'<w:style w:type="{typ}"' + (' w:default="1"' if default else '') + (' w:customStyle="1"' if c else '') + f' w:styleId="{sid}"><w:name w:val="{name}"/>' + (f'<w:aliases w:val="{alias}"/>' if alias else '') +
                  (f'<w:basedOn w:val="{based}"/>' if based else '') + (f'<w:next w:val="{nxt}"/>' if nxt else '') + (f'<w:link w:val="{link}"/>' if link else '') + f'<w:uiPriority w:val="{ui}"/>' +
                  ''.join(f'<w:{x}/>' for x in flags.split()) + props('pPr', ppr) + props('rPr', rpr) + raw + '</w:style>')


HU = 'semiHidden unhideWhenUsed'
HF_ = 'rFonts asciiTheme=majorHAnsi hAnsiTheme=majorHAnsi eastAsiaTheme=majorEastAsia cstheme=majorBidi'
ST('Normal', 'Normal', ui=0, flags='qFormat', default=True)
ST('DefaultParagraphFont', 'Default Paragraph Font', 'character', ui=1, flags=HU, default=True)
ST('TableNormal', 'Normal Table', 'table', flags=HU, raw=props('tblPr', 'tblInd w=0 type=dxa; tblCellMar{top w=0 type=dxa; left w=108 type=dxa; bottom w=0 type=dxa; right w=108 type=dxa}'), default=True)
ST('NoList', 'No List', 'numbering', flags=HU, default=True)
ST('Title', 'Title', based='Normal', nxt='Subtitle', ui=10, flags='qFormat', ppr='spacing after=240; jc=center; contextualSpacing', rpr=HF_ + '; color=22384F themeColor=text2; sz=52; szCs=52')
ST('Subtitle', 'Subtitle', based='Normal', nxt='Normal', ui=11, flags='qFormat', ppr='spacing after=480; jc=center', rpr='color=51616F; sz=26; szCs=26')
for i, (z, b, a, c, x) in enumerate(((36, 0, 160, '2E6E9E themeColor=accent1', '; pageBreakBefore'), (28, 320, 120, '22384F themeColor=text2', ''), (24, 240, 80, '22384F themeColor=text2', '')), 1):
    ST(f'Heading{i}', f'heading {i}', based='Normal', nxt='Normal', link=f'Heading{i}Char', ui=9, flags='qFormat' if i == 1 else 'unhideWhenUsed qFormat', ppr=f'keepNext; keepLines; numPr{{{f"ilvl={i - 1}; " if i > 1 else ""}numId={N_HEAD}}}; spacing before={b} after={a}; outlineLvl={i - 1}{x}', rpr=f'{HF_}; b; bCs; color={c}; sz={z}; szCs={z}')
    ST(f'Heading{i}Char', f'Heading {i} Char', 'character', 'DefaultParagraphFont', link=f'Heading{i}', ui=9, rpr=f'{HF_}; b; bCs; color={c}; sz={z}; szCs={z}', custom=True)
ST('Covers', 'Covers', based='Normal', nxt='Normal', ui=20, flags='qFormat', ppr='suppressAutoHyphens; spacing after=160', rpr='color=6B7782; sz=17; szCs=17')
ST('SectionEnd', 'Section End', based='Normal', ui=20, rpr='i; color=6B7782; sz=17; szCs=17')
ST('ShapeText', 'Shape Text', based='Normal', ui=20, ppr='spacing before=0 after=0 line=240 lineRule=auto; jc=center')
ST('TableText', 'Table Text', based='Normal', ui=20, ppr='spacing before=20 after=20 line=240 lineRule=auto', rpr='sz=20; szCs=20')
ST('TabbedStyle', 'Tabbed Style', based='Normal', ui=20, ppr='tabs{tab=center pos=5670}')
ST('ListParagraph', 'List Paragraph', based='Normal', ui=34, flags='qFormat', ppr='spacing after=40; contextualSpacing')
ST('Caption', 'caption', based='Normal', nxt='Normal', ui=35, flags='unhideWhenUsed qFormat', ppr='spacing before=80 after=200', rpr='i; iCs; color=22384F themeColor=text2; sz=18; szCs=18')
ST('Quote', 'Quote', based='Normal', nxt='Normal', link='QuoteChar', ui=29, flags='qFormat', ppr='spacing before=160; ind left=850 right=850; jc=center', rpr='i; iCs; color=4E8F63 themeColor=accent3')
ST('QuoteChar', 'Quote Char', 'character', 'DefaultParagraphFont', link='Quote', ui=29, rpr='i; iCs; color=4E8F63 themeColor=accent3', custom=True)
ST('Strong', 'Strong', 'character', 'DefaultParagraphFont', ui=22, flags='qFormat', rpr='b; bCs')
ST('Emphasis', 'Emphasis', 'character', 'DefaultParagraphFont', ui=20, flags='qFormat', rpr='i; iCs')
ST('CodeChar', 'Code Char', 'character', 'DefaultParagraphFont', ui=21, flags='qFormat', rpr='rFonts ascii="Courier New" hAnsi="Courier New" cs="Courier New"; noProof; sz=20; shd=clear color=auto fill=EEF2F5')
ST('KsBase', 'Ks Base', based='Normal', nxt='KsChild', ui=40, flags='qFormat', ppr='ind left=567', rpr='rFonts ascii=Arial hAnsi=Arial cs=Arial; color=2E6E9E; sz=20', alias='Kitchen Sink Base')
ST('KsChild', 'Ks Child', based='KsBase', ui=40, rpr='b')
ST('KsGrandChild', 'Ks Grand Child', based='KsChild', ui=40, ppr='pBdr{top=single sz=6 space=4 color=D9822B}', rpr='b=0; i')
ST('KsHidden', 'Ks Hidden', based='Normal', ui=99, flags='semiHidden', rpr='strike')
ST('KsListStyle', 'Ks List Style', 'numbering', based='NoList', ui=99, ppr=f'numPr{{numId={N_LSTYLE}}}')
for k, al, st, z in (('Header', '', 'header', ''), ('Footer', '', 'footer', '')):
    ST(k, st, based='Normal', flags='unhideWhenUsed', ppr='tabs{tab=center pos=4819; tab=right pos=9638}; spacing after=0 line=240 lineRule=auto', rpr='color=6B7782; sz=18; szCs=18')
ST('Hyperlink', 'Hyperlink', 'character', 'DefaultParagraphFont', flags='unhideWhenUsed', rpr='color=1F5FAF themeColor=hyperlink; u=single')
ST('FollowedHyperlink', 'FollowedHyperlink', 'character', 'DefaultParagraphFont', flags=HU, rpr='color=7A4E8F themeColor=followedHyperlink; u=single')
ST('PlaceholderText', 'Placeholder Text', 'character', 'DefaultParagraphFont', flags='semiHidden', rpr='color=808080', custom=False)
for k in ('footnote', 'endnote'):
    ST(f'{k.title()}Text', f'{k} text', based='Normal', flags='unhideWhenUsed', ppr='spacing after=0 line=240 lineRule=auto', rpr='sz=18; szCs=18')
    ST(f'{k.title()}Reference', f'{k} reference', 'character', 'DefaultParagraphFont', flags='unhideWhenUsed', rpr='vertAlign=superscript')
ST('CommentText', 'annotation text', based='Normal', flags='unhideWhenUsed', ppr='spacing line=240 lineRule=auto', rpr='sz=20; szCs=20')
ST('CommentReference', 'annotation reference', 'character', 'DefaultParagraphFont', flags=HU, rpr='sz=16; szCs=16')
ST('TOCHeading', 'TOC Heading', based='Normal', nxt='Normal', ui=39, flags='unhideWhenUsed qFormat', ppr='keepNext; spacing before=240 after=120', rpr=HF_ + '; b; sz=28')
ST('TOC1', 'toc 1', based='Normal', nxt='Normal', ui=39, flags='unhideWhenUsed', ppr='tabs{tab=left pos=567; tab=right pos=9628 leader=dot}; spacing before=60 after=20 line=240 lineRule=auto', rpr='b; sz=20')
ST('TOC2', 'toc 2', based='Normal', nxt='Normal', ui=39, flags='unhideWhenUsed', ppr='tabs{tab=left pos=1134; tab=right pos=9628 leader=dot}; spacing after=10 line=240 lineRule=auto; ind left=567', rpr='sz=20')
ST('TableofFigures', 'table of figures', based='Normal', nxt='Normal', flags='unhideWhenUsed', ppr='tabs{tab=right pos=9628 leader=dot}; spacing after=0')
ST('IndexHeading', 'index heading', based='Normal', nxt='Index1', flags='unhideWhenUsed', ppr='spacing before=120 after=40', rpr=HF_ + '; b; color=2E6E9E')
ST('Index1', 'index 1', based='Normal', nxt='Normal', flags='unhideWhenUsed', ppr='spacing after=0; ind left=220 hanging=220')
ST('Index2', 'index 2', based='Normal', nxt='Normal', flags='unhideWhenUsed', ppr='spacing after=0; ind left=440 hanging=220')
ST('Bibliography', 'Bibliography', based='Normal', nxt='Normal', ui=37, flags='unhideWhenUsed', ppr='spacing after=80; ind left=567 hanging=567')
CM_ = 'tblCellMar{top w=28 type=dxa; left w=85 type=dxa; bottom w=28 type=dxa; right w=85 type=dxa}'
ST('KsGrid', 'Ks Grid', 'table', 'TableNormal', ui=39, raw=props('tblPr', f'tblBorders{{{bord()}}}; {CM_}'))


def cond(t, tc='', rp='', pp=''):
    return f'<w:tblStylePr w:type="{t}">{props("pPr", pp)}{props("rPr", rp)}{props("tcPr", tc)}</w:tblStylePr>'


def SHD(c, t=''):
    return f'shd=clear color=auto fill={c}{t}'


ST('KsTable', 'Ks Table', 'table', 'TableNormal', ui=40, flags='qFormat', ppr='spacing after=0 line=240 lineRule=auto', raw=props('tblPr', f'tblStyleRowBandSize=1; tblStyleColBandSize=1; tblBorders{{{bord(c="22384F", sides="top bottom")}; {bord(c="C9D3DC", sides="insideH")}}}; {CM_}') +
   cond('firstRow', SHD('2E6E9E', ' themeFill=accent1') + '; tcBorders{bottom=single sz=12 space=0 color=22384F}', 'b; bCs; color=FFFFFF themeColor=background1') + cond('lastRow', 'tcBorders{top=double sz=6 space=0 color=22384F}', 'b; bCs') + cond('firstCol', '', 'b; bCs; color=22384F') +
   cond('lastCol', SHD('EEF2F5'), 'i; iCs') + cond('band1Vert', SHD('E3EEF5')) + cond('band2Vert', SHD('FFFFFF')) + cond('band1Horz', SHD('F1F5F8')) + cond('band2Horz', SHD('FFFFFF')) + cond('nwCell', SHD('D9822B'), 'color=FFFFFF') + cond('neCell', SHD('22384F'), 'color=FFFFFF') +
   cond('swCell', SHD('FAEBDA')) + cond('seCell', SHD('F9D85E'), 'b; color=C00000'))
_lat = [('Normal', 0, 0, 0, 1), ('heading 1', 9, 0, 0, 1), ('heading 2', 9, 1, 1, 1), ('Title', 10, 0, 0, 1), ('Strong', 22, 0, 0, 1), ('Emphasis', 20, 0, 0, 1), ('Table Grid', 39, 0, 0, 0), ('List Paragraph', 34, 0, 0, 1), ('Placeholder Text', 99, 1, 0, 0), ('Hashtag', 99, 1, 1, 0)]
add('word/styles.xml', XML + f'<w:styles {ns("w", "mc", "w14")} mc:Ignorable="w14"><w:docDefaults><w:rPrDefault>' + props('rPr', 'rFonts asciiTheme=minorHAnsi hAnsiTheme=minorHAnsi eastAsiaTheme=minorEastAsia cstheme=minorBidi; sz=22; szCs=22; lang=en-GB eastAsia=ja-JP bidi=ar-SA') + '</w:rPrDefault><w:pPrDefault>' +
    props('pPr', 'spacing after=120 line=259 lineRule=auto') + '</w:pPrDefault></w:docDefaults><w:latentStyles w:defLockedState="0" w:defUIPriority="99" w:defSemiHidden="0" w:defUnhideWhenUsed="0" w:defQFormat="0" w:count="376">' +
    ''.join(f'<w:lsdException w:name="{n}" w:uiPriority="{u}" w:semiHidden="{s}" w:unhideWhenUsed="{h}" w:qFormat="{k}"/>' for n, u, s, h, k in _lat) + '</w:latentStyles>' + ''.join(styles) + '</w:styles>', WML + 'styles+xml')

add('word/numbering.xml', XML + f'<w:numbering {WNS}><w:numPicBullet w:numPicBulletId="0"><w:pict><v:shape id="ks_bullet" style="width:9pt;height:9pt" o:bullet="t"><v:imagedata r:id="rId1" o:title="bullet"/></v:shape></w:pict></w:numPicBullet>' + ''.join(absnums) + ''.join(nums) + '</w:numbering>', WML + 'numbering+xml')
rels['numbering.xml'] = [(RT + '/image', IMG['bullet'], False)]


def sepnotes(kind):
    s = f'<w:{kind} w:type="separator" w:id="-1">' + P(X('<w:separator/>'), R(f' {kind}s ', 'color=6B7782; sz=14') if kind == 'endnote' else '<w:r/>', pp='spacing after=0 line=240 lineRule=auto') + f'</w:{kind}>'
    s += f'<w:{kind} w:type="continuationSeparator" w:id="0">' + P(X('<w:continuationSeparator/>'), pp='spacing after=0 line=240 lineRule=auto') + f'</w:{kind}>'
    nn = len(notes[kind]) + 1
    s += f'<w:{kind} w:type="continuationNotice" w:id="{nn}">' + P(R('(continued on the next page)', 'i; sz=16'), pp='jc=right; spacing after=0 line=240 lineRule=auto') + f'</w:{kind}>'
    return s, nn


_sepids = {}
for kind in ('footnote', 'endnote'):
    s, _sepids[kind] = sepnotes(kind)
    add(f'word/{kind}s.xml', XML + f'<w:{kind}s {WNS}>{s}{"".join(notes[kind])}</w:{kind}s>'.replace('{FNLINK}', 'rId1'), WML + f'{kind}s+xml')
rels['footnotes.xml'] = [(RT + '/hyperlink', 'https://example.org/note', True)]
add('word/comments.xml', XML + f'<w:comments {WNS}>' + ''.join(f'<w:comment w:id="{i}" w:author="{a}" w:date="2026-01-15T{9 + i // 6:02d}:{i % 6}0:00Z" w:initials="{a[0]}E">{x}</w:comment>' for i, a, x, *_ in comments) + '</w:comments>', WML + 'comments+xml')
add('word/commentsExtended.xml', XML + f'<w15:commentsEx {ns("w15", "mc")} mc:Ignorable="w15">' + ''.join(f'<w15:commentEx w15:paraId="{p}"' + (f' w15:paraIdParent="{comments[par][3]}"' if par is not None else '') + f' w15:done="{d}"/>' for _, _, _, p, par, d in comments) + '</w15:commentsEx>', WML + 'commentsExtended+xml')
add('word/people.xml', XML + f'<w15:people {ns("w15", "mc")} mc:Ignorable="w15">' + ''.join(f'<w15:person w15:author="{n}"><w15:presenceInfo w15:providerId="None" w15:userId="{n}"/></w15:person>' for n in ('Alice Example', 'Bob Example')) + '</w15:people>', WML + 'people+xml')
_cs = ''.join(f'<w:compatSetting w:name="{n}" w:uri="http://schemas.microsoft.com/office/word" w:val="{v}"/>' for n, v in (('compatibilityMode', 15), ('overrideTableStyleFontSizeAndJustification', 1), ('enableOpenTypeFeatures', 1), ('doNotFlipMirrorIndents', 1), ('differentiateMultirowTableHeaders', 1), ('useWord2013TrackBottomHyphenation', 0)))


def fnset(k):
    return ''.join(f'<w:{k} w:id="{i}"/>' for i in (-1, 0, _sepids[k]))


add('word/settings.xml', XML + f'<w:settings {WNS}>' + q('zoom percent=100') + q('documentProtection edit=forms enforcement=0; defaultTabStop=709; autoHyphenation; consecutiveHyphenLimit=2; hyphenationZone=357; doNotHyphenateCaps; evenAndOddHeaders; characterSpacingControl=doNotCompress') +
    f'<w:footnotePr>{fnset("footnote")}</w:footnotePr><w:endnotePr><w:numFmt w:val="lowerRoman"/>{fnset("endnote")}</w:endnotePr><w:compat>{_cs}</w:compat><w:docVars><w:docVar w:name="KsVariable" w:val="value of a document variable"/></w:docVars>'
    '<m:mathPr><m:mathFont m:val="Cambria Math"/><m:brkBin m:val="before"/><m:brkBinSub m:val="--"/><m:smallFrac m:val="0"/><m:dispDef/><m:lMargin m:val="0"/><m:rMargin m:val="0"/><m:defJc m:val="centerGroup"/><m:wrapIndent m:val="1440"/><m:intLim m:val="subSup"/><m:naryLim m:val="undOvr"/></m:mathPr>' +
    q('themeFontLang=en-GB eastAsia=ja-JP bidi=ar-SA; clrSchemeMapping bg1=light1 t1=dark1 bg2=light2 t2=dark2 accent1=accent1 accent2=accent2 accent3=accent3 accent4=accent4 accent5=accent5 accent6=accent6 hyperlink=hyperlink followedHyperlink=followedHyperlink; decimalSymbol=.; listSeparator=,') + '</w:settings>', WML + 'settings+xml')
add('word/webSettings.xml', XML + f'<w:webSettings {ns("w")}><w:optimizeForBrowser/><w:allowPNG/></w:webSettings>', WML + 'webSettings+xml')
FONTS = [('Arial', 'swiss', 'variable'), ('Times New Roman', 'roman', 'variable'), ('Calibri', 'swiss', 'variable'), ('Cambria', 'roman', 'variable'), ('Cambria Math', 'roman', 'variable'), ('Courier New', 'modern', 'fixed'), ('Symbol', 'roman', 'variable'), ('Wingdings', 'auto', 'variable'),
         ('MS Mincho', 'modern', 'fixed'), ('MS Gothic', 'modern', 'fixed'), ('SimSun', 'auto', 'variable'), ('PMingLiU', 'roman', 'variable'), ('Malgun Gothic', 'swiss', 'variable'), ('Tahoma', 'swiss', 'variable'), ('Mangal', 'roman', 'variable'), ('Segoe UI Emoji', 'swiss', 'variable')]
_chs = {'Symbol': '02', 'Wingdings': '02', 'MS Mincho': '80', 'MS Gothic': '80', 'SimSun': '86', 'PMingLiU': '88', 'Malgun Gothic': '81'}
add('word/fontTable.xml', XML + f'<w:fonts {ns("w")}>' + ''.join(f'<w:font w:name="{n}"><w:charset w:val="{_chs.get(n, "00")}"/><w:family w:val="{f}"/><w:pitch w:val="{p}"/></w:font>' for n, f, p in FONTS) + '</w:fonts>', WML + 'fontTable+xml')


def thf(tag, latin):
    return f'<a:{tag}><a:latin typeface="{latin}"/><a:ea typeface=""/><a:cs typeface=""/><a:font script="Jpan" typeface="MS Mincho"/><a:font script="Hang" typeface="Malgun Gothic"/><a:font script="Hans" typeface="SimSun"/><a:font script="Hant" typeface="PMingLiU"/><a:font script="Arab" typeface="Arial"/><a:font script="Hebr" typeface="Arial"/><a:font script="Thai" typeface="Tahoma"/><a:font script="Deva" typeface="Mangal"/></a:{tag}>'


_ph = '<a:solidFill><a:schemeClr val="phClr"/></a:solidFill>'


def _pg(a, b):
    return f'<a:gradFill rotWithShape="1"><a:gsLst><a:gs pos="0"><a:schemeClr val="phClr"><a:tint val="{a}"/></a:schemeClr></a:gs><a:gs pos="100000"><a:schemeClr val="phClr"><a:shade val="{b}"/></a:schemeClr></a:gs></a:gsLst><a:lin ang="5400000" scaled="0"/></a:gradFill>'


add('word/theme/theme1.xml', XML + f'<a:theme {ns("a")} name="Kitchen sink"><a:themeElements><a:clrScheme name="Kitchen sink">' + ''.join(f'<a:{n}><a:srgbClr val="{c}"/></a:{n}>' for n, c, _ in THEME) + '</a:clrScheme>'
    f'<a:fontScheme name="Kitchen sink">{thf("majorFont", "Cambria")}{thf("minorFont", "Calibri")}</a:fontScheme><a:fmtScheme name="Kitchen sink"><a:fillStyleLst>{_ph}{_pg(60000, 95000)}{_pg(85000, 80000)}</a:fillStyleLst><a:lnStyleLst>' +
    ''.join(f'<a:ln w="{w}" cap="flat" cmpd="sng" algn="ctr">{_ph}<a:prstDash val="solid"/><a:miter lim="800000"/></a:ln>' for w in (6350, 12700, 19050)) + '</a:lnStyleLst><a:effectStyleLst><a:effectStyle><a:effectLst/></a:effectStyle><a:effectStyle><a:effectLst/></a:effectStyle>'
    '<a:effectStyle><a:effectLst><a:outerShdw blurRad="57150" dist="19050" dir="5400000" algn="ctr" rotWithShape="0"><a:srgbClr val="000000"><a:alpha val="60000"/></a:srgbClr></a:outerShdw></a:effectLst></a:effectStyle></a:effectStyleLst>'
    f'<a:bgFillStyleLst>{_ph}{_ph}{_pg(90000, 95000)}</a:bgFillStyleLst></a:fmtScheme></a:themeElements><a:objectDefaults/><a:extraClrSchemeLst/></a:theme>', 'application/vnd.openxmlformats-officedocument.theme+xml')


# ---------------------------------------------------------------- custom XML parts
def cxml(n, xml, sid, uri):
    add(f'customXml/item{n}.xml', XML + xml)
    add(f'customXml/itemProps{n}.xml', XML + f'<ds:datastoreItem ds:itemID="{sid}" xmlns:ds="http://schemas.openxmlformats.org/officeDocument/2006/customXml"><ds:schemaRefs><ds:schemaRef ds:uri="{uri}"/></ds:schemaRefs></ds:datastoreItem>', 'application/vnd.openxmlformats-officedocument.customXmlProperties+xml')
    parts[f'customXml/_rels/item{n}.xml.rels'] = rels_xml([(RT + '/customXmlProps', f'itemProps{n}.xml', False)]).encode()
    rel('customXml', f'../customXml/item{n}.xml')


cxml(1, '<ks:data xmlns:ks="http://example.org/kitchen-sink/data"><ks:owner>Alice Example</ks:owner><ks:checked>2026-01-15</ks:checked>' + ''.join(f'<ks:item><ks:name>{n}</ks:name><ks:count>{c}</ks:count></ks:item>' for n, c in ITEMS) + '</ks:data>', DATA_ID, 'http://example.org/kitchen-sink/data')
BNS = 'http://schemas.openxmlformats.org/officeDocument/2006/bibliography'


def src(i, tag, typ, year, title, people, **k):
    au = ''.join(f'<b:Person><b:Last>Example</b:Last><b:First>{p}</b:First></b:Person>' for p in people)
    return (f'<b:Source><b:Tag>{tag}</b:Tag><b:SourceType>{typ}</b:SourceType><b:Guid>{gid(20, i)}</b:Guid><b:Author><b:Author><b:NameList>{au}</b:NameList></b:Author></b:Author><b:Title>{title}</b:Title><b:Year>{year}</b:Year>' +
            ''.join(f'<b:{a}>{v}</b:{a}>' for a, v in k.items()) + f'<b:RefOrder>{i}</b:RefOrder></b:Source>')


cxml(2, f'<b:Sources SelectedStyle="\\APASixthEditionOfficeOnline.xsl" StyleName="APA" Version="6" xmlns:b="{BNS}" xmlns="{BNS}">'.replace(' Version="6"', '') + src(1, 'Exa21', 'Book', 2021, 'A Short History of Sinks', ['Alice'], City='Sample Town', Publisher='Example Press') +
     src(2, 'Exb22', 'JournalArticle', 2022, 'Why Taps Drip', ['Bob'], JournalName='Journal of Made-up Plumbing', Volume=3, Issue=1, Pages='10-19') + src(3, 'Exc23', 'InternetSite', 2023, 'Drains Online', ['Alice', 'Bob'], URL='https://example.org/drains') +
     src(4, 'Exd24', 'Report', 2024, 'Report on Water Use', ['Alice'], Institution='Example Institute') + '</b:Sources>', BIB_ID, BNS)

# ---------------------------------------------------------------- document properties and package
add('docProps/core.xml', XML + '<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" xmlns:dc="http://purl.org/dc/elements/1.1/" xmlns:dcterms="http://purl.org/dc/terms/" xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance">'
    f'<dc:title>{DOC_TITLE}</dc:title><dc:subject>Test file</dc:subject><dc:creator>kitchen-sink test generator</dc:creator><cp:keywords>test, OOXML, WordprocessingML</cp:keywords><dc:description>Generated test document</dc:description><cp:lastModifiedBy>kitchen-sink test generator</cp:lastModifiedBy><cp:revision>1</cp:revision>'
    f'<dcterms:created xsi:type="dcterms:W3CDTF">{DATE}</dcterms:created><dcterms:modified xsi:type="dcterms:W3CDTF">{DATE}</dcterms:modified><cp:category>Test</cp:category></cp:coreProperties>', 'application/vnd.openxmlformats-package.core-properties+xml')
VT = 'http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes'
add('docProps/app.xml', XML + f'<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties" xmlns:vt="{VT}"><Pages>{PG["n"]}</Pages><Application>kitchen-sink test generator</Application><DocSecurity>0</DocSecurity><Company>Example</Company></Properties>', 'application/vnd.openxmlformats-officedocument.extended-properties+xml')
add('docProps/custom.xml', XML + f'<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/custom-properties" xmlns:vt="{VT}">' + ''.join(f'<property fmtid="{{D5CDD505-2E9C-101B-9397-08002B2CF9AE}}" pid="{i + 2}" name="{n}"><vt:{t}>{v}</vt:{t}></property>' for i, (n, t, v) in enumerate(
    (('Sink material', 'lpwstr', 'Steel'), ('Litres', 'i4', 12), ('Depth', 'r8', 18.5), ('Has a tap', 'bool', 'true'), ('Installed', 'filetime', DATE)))) + '</Properties>', 'application/vnd.openxmlformats-officedocument.custom-properties+xml')
for t, n in (('styles', 'styles'), ('numbering', 'numbering'), ('settings', 'settings'), ('webSettings', 'webSettings'), ('fontTable', 'fontTable'), ('theme', 'theme/theme1'), ('footnotes', 'footnotes'), ('endnotes', 'endnotes'), ('comments', 'comments')):
    rel(t, n + '.xml')
rel('http://schemas.microsoft.com/office/2011/relationships/commentsExtended', 'commentsExtended.xml')
rel('http://schemas.microsoft.com/office/2011/relationships/people', 'people.xml')
rels['document.xml'] = rels.pop('document')
for k, v in rels.items():
    d, _, f = k.rpartition('/')
    parts[f'word/{d + "/" if d else ""}_rels/{f}.rels'] = rels_xml(v).encode()
root = rels_xml([(RT + '/officeDocument', 'word/document.xml', False), ('http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties', 'docProps/core.xml', False), (RT + '/extended-properties', 'docProps/app.xml', False), (RT + '/custom-properties', 'docProps/custom.xml', False)])
DEF = {'rels': 'application/vnd.openxmlformats-package.relationships+xml', 'xml': 'application/xml', 'png': 'image/png', 'jpeg': 'image/jpeg', 'gif': 'image/gif', 'emf': 'image/x-emf', 'svg': 'image/svg+xml', 'xlsx': 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'}
ctypes = XML + '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">' + ''.join(f'<Default Extension="{k}" ContentType="{v}"/>' for k, v in DEF.items()) + ''.join(f'<Override PartName="/{k}" ContentType="{v}"/>' for k, v in overrides.items()) + '</Types>'
data = pack([('[Content_Types].xml', ctypes), ('_rels/.rels', root)] + sorted(parts.items()))
assert '\u2014' not in doc and '@@' not in doc
if __name__ == '__main__':
    out = sys.argv[1] if len(sys.argv) > 1 else os.path.join(os.path.dirname(os.path.abspath(__file__)), OUT)
    with open(out, 'wb') as fh:
        fh.write(data)
    print(f'{out}: {len(data)} bytes, {len(parts) + 2} parts, {_h[0]} chapters, {features} features')
