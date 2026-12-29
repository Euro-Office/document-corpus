"""Small helpers shared by the generators in this folder: package writer and the parts every document needs.

Standard library only, same bytes on every run. Content and the interesting markup stay in the generators.
"""
import pathlib, struct, sys, zipfile, zlib
from xml.sax.saxutils import escape

BUGS = pathlib.Path(__file__).resolve().parents[2] / 'bugs'
DATE = '2026-01-15T09:00:00Z'
XML = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
PKG = 'http://schemas.openxmlformats.org/package/2006'
REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'
S = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'
A = 'http://schemas.openxmlformats.org/drawingml/2006/main'
P = 'http://schemas.openxmlformats.org/presentationml/2006/main'


def target(ext):
    """bugs/<name of the running script>.<ext>"""
    return BUGS / f'{pathlib.Path(sys.argv[0]).stem}.{ext}'


def save(path, files):
    """Write a zip package. An ODF mimetype entry goes first and uncompressed."""
    with zipfile.ZipFile(path, 'w', zipfile.ZIP_DEFLATED) as z:
        for name in sorted(files, key=lambda n: (n != 'mimetype', n != '[Content_Types].xml', n)):
            info = zipfile.ZipInfo(name, (2026, 1, 15, 9, 0, 0))
            info.compress_type = zipfile.ZIP_STORED if name == 'mimetype' else zipfile.ZIP_DEFLATED
            data = files[name]
            z.writestr(info, data.encode() if isinstance(data, str) else data)
    print(path)


def rels(*items):
    """items: (id, type, target); a type without a slash is an officeDocument relationship"""
    return XML + f'<Relationships xmlns="{PKG}/relationships">' + ''.join(
        f'<Relationship Id="{i}" Type="{t if "/" in t else REL + "/" + t}" Target="{escape(g)}"/>' for i, t, g in items) + '</Relationships>'


def ooxml(main, title, types, files):
    """Add content types, package relationships and document properties. types: {part name: content type}"""
    vnd = 'application/vnd.openxmlformats-'
    types = types | {'docProps/core.xml': 'package.core-properties+xml', 'docProps/app.xml': 'officedocument.extended-properties+xml'}
    return files | {
        '[Content_Types].xml': XML + f'<Types xmlns="{PKG}/content-types"><Default Extension="rels" ContentType="{vnd}package.relationships+xml"/>'
        '<Default Extension="xml" ContentType="application/xml"/>'
        + ''.join(f'<Override PartName="/{n}" ContentType="{vnd}{t}"/>' for n, t in types.items()) + '</Types>',
        '_rels/.rels': rels(('rId1', 'officeDocument', main), ('rId2', PKG + '/relationships/metadata/core-properties', 'docProps/core.xml'),
                            ('rId3', 'extended-properties', 'docProps/app.xml')),
        'docProps/core.xml': XML + f'<cp:coreProperties xmlns:cp="{PKG}/metadata/core-properties" xmlns:dc="http://purl.org/dc/elements/1.1/" '
        'xmlns:dcterms="http://purl.org/dc/terms/" xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance">'
        f'<dc:title>{escape(title)}</dc:title><dc:creator>Alice Example</dc:creator>'
        f'<dcterms:created xsi:type="dcterms:W3CDTF">{DATE}</dcterms:created><dcterms:modified xsi:type="dcterms:W3CDTF">{DATE}</dcterms:modified></cp:coreProperties>',
        'docProps/app.xml': XML + '<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties"/>',
    }


ODF_NS = ' '.join(f'xmlns:{k}="urn:oasis:names:tc:opendocument:xmlns:{v}:1.0"' for k, v in {
    'office': 'office', 'style': 'style', 'text': 'text', 'table': 'table', 'draw': 'drawing', 'fo': 'xsl-fo-compatible',
    'svg': 'svg-compatible', 'number': 'datastyle', 'meta': 'meta', 'presentation': 'presentation'}.items()) + \
    ' xmlns:dc="http://purl.org/dc/elements/1.1/" xmlns:xlink="http://www.w3.org/1999/xlink"'


FONTS = '<office:font-face-decls><style:font-face style:name="Liberation Sans" svg:font-family="\'Liberation Sans\'" style:font-family-generic="swiss"/></office:font-face-decls>'


def png(width, height, pixel):
    """pixel(x, y) -> (red, green, blue)"""
    chunk = lambda t, d: struct.pack('>I', len(d)) + t + d + struct.pack('>I', zlib.crc32(t + d))
    data = b''.join(b'\0' + bytes(v for x in range(width) for v in pixel(x, y)) for y in range(height))
    return b'\x89PNG\r\n\x1a\n' + chunk(b'IHDR', struct.pack('>IIBBBBB', width, height, 8, 2, 0, 0, 0)) + chunk(b'IDAT', zlib.compress(data, 9)) + chunk(b'IEND', b'')


def odf(kind, title, automatic, body, styles, extra={}):
    """kind: text, spreadsheet or presentation; styles: everything inside office:document-styles; extra: {path: (media type, data)}"""
    mime = f'application/vnd.oasis.opendocument.{kind}'
    root = lambda name, inner: XML + f'<office:document-{name} {ODF_NS} office:version="1.3">{inner}</office:document-{name}>'
    return {
        'mimetype': mime,
        'META-INF/manifest.xml': XML + '<manifest:manifest xmlns:manifest="urn:oasis:names:tc:opendocument:xmlns:manifest:1.0" manifest:version="1.3">'
        f'<manifest:file-entry manifest:full-path="/" manifest:version="1.3" manifest:media-type="{mime}"/>'
        + ''.join(f'<manifest:file-entry manifest:full-path="{n}.xml" manifest:media-type="text/xml"/>' for n in ('content', 'styles', 'meta'))
        + ''.join(f'<manifest:file-entry manifest:full-path="{n}" manifest:media-type="{t}"/>' for n, (t, _) in extra.items()) + '</manifest:manifest>',
        'meta.xml': root('meta', f'<office:meta><dc:title>{escape(title)}</dc:title><meta:initial-creator>Alice Example</meta:initial-creator>'
                         f'<dc:creator>Alice Example</dc:creator><meta:creation-date>{DATE}</meta:creation-date><dc:date>{DATE}</dc:date></office:meta>'),
        'styles.xml': root('styles', styles),
        'content.xml': root('content', f'{FONTS}<office:automatic-styles>{automatic}</office:automatic-styles><office:body><office:{kind}>{body}</office:{kind}></office:body>'),
    } | {n: d for n, (_, d) in extra.items()}
