#!/usr/bin/env python3
"""Short travel report (DOCX) with two WebP pictures."""
import struct
from office import A, REL, W, XML, escape, ooxml, rels, save, target


def r(text, rpr=''):
    return f'<w:r><w:rPr>{rpr}</w:rPr><w:t xml:space="preserve">{escape(text)}</w:t></w:r>'


def p(content, style='BodyText', extra=''):
    """content: plain text, or runs"""
    ppr = (f'<w:pStyle w:val="{style}"/>' if style else '') + extra
    return f'<w:p><w:pPr>{ppr}</w:pPr>{content if content.startswith("<") else r(content) if content else ""}</w:p>'


def section(refs='', kind='', size='<w:pgSz w:w="11906" w:h="16838"/>'):
    return (f'<w:sectPr>{refs}' + (f'<w:type w:val="{kind}"/>' if kind else '') + size +
            '<w:pgMar w:top="1418" w:right="1418" w:bottom="1134" w:left="1418" w:header="709" w:footer="709" w:gutter="0"/></w:sectPr>')


def style(sid, name, ppr='', rpr='', base='Normal'):
    return (f'<w:style w:type="paragraph" w:styleId="{sid}"><w:name w:val="{name}"/><w:basedOn w:val="{base}"/>'
            f'<w:pPr>{ppr}</w:pPr><w:rPr>{rpr}</w:rPr></w:style>')


def document(title, body, named='', parts={}, media={}, extra_ns='', compat='<w:doNotUseHTMLParagraphAutoSpacing/>', fonts='w:ascii="Liberation Sans" w:hAnsi="Liberation Sans" w:cs="Liberation Sans"'):
    """parts: {name in word/: (type, inner XML)}, the relationship id is the name without .xml. media: {name in word/media/: (id, content type, bytes)}"""
    tight = '<w:spacing w:before="0" w:after="0"/>'
    ns = f'xmlns:w="{W}" xmlns:r="{REL}"{extra_ns}'
    styles = (f'<w:styles {ns}><w:docDefaults><w:rPrDefault><w:rPr><w:rFonts {fonts}/><w:sz w:val="22"/><w:lang w:val="en-GB"/></w:rPr></w:rPrDefault>'
              '<w:pPrDefault/></w:docDefaults>'
              '<w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style>'
              + style('BodyText', 'Body Text', '<w:spacing w:after="140" w:line="276" w:lineRule="auto"/>') + style('Title', 'Title', '<w:spacing w:after="200"/>', '<w:b/><w:color w:val="2B4A5E"/><w:sz w:val="40"/>')
              + style('Heading1', 'heading 1', '<w:keepNext/><w:spacing w:before="240" w:after="80"/><w:outlineLvl w:val="0"/>', '<w:b/><w:color w:val="2B4A5E"/><w:sz w:val="27"/>')
              + style('TableText', 'Table Text', tight, '<w:sz w:val="20"/>') + style('TableHead', 'Table Head', '', '<w:b/>', 'TableText') + named + '</w:styles>')
    settings = f'<w:settings {ns}><w:compat>{compat}<w:compatSetting w:name="compatibilityMode" w:uri="http://schemas.microsoft.com/office/word" w:val="15"/></w:compat></w:settings>'
    files = {'document.xml': ('document.main', f'<w:document {ns}><w:body>{body}</w:body></w:document>'), 'styles.xml': ('styles', styles), 'settings.xml': ('settings', settings)} | parts
    files = ooxml('word/document.xml', title, {f'word/{n}': f'officedocument.wordprocessingml.{t}+xml' for n, (t, _) in files.items()},
                 {f'word/{n}': XML + x for n, (_, x) in files.items()}
                 | {'word/_rels/document.xml.rels': rels(*((n[:-4], t, n) for n, (t, _) in files.items() if n != 'document.xml'),
                                                         *((i, 'image', f'media/{n}') for n, (i, _, _) in media.items()))}
                 | {f'word/media/{n}': d for n, (_, _, d) in media.items()})
    for n, (_, t, _) in media.items():
        files['[Content_Types].xml'] = files['[Content_Types].xml'].replace('<Override', f'<Default Extension="{n.split(".")[-1]}" ContentType="{t}"/><Override', 1)
    return files


def webp(width, height, pixel):
    """Lossless WebP without transforms. Runs of equal pixels are copied from the left or from the row above. pixel(x, y) -> (red, green, blue)"""
    bits = []
    put = lambda value, n: bits.extend(value >> i & 1 for i in range(n))
    code = lambda value, n: bits.extend(value >> i & 1 for i in reversed(range(n)))
    put(0x2F, 8), put(width - 1, 14), put(height - 1, 14), put(0, 1), put(0, 3)
    put(0, 3)  # no transform, no colour cache, one group of prefix codes
    order = (17, 18, 0, 1, 2, 3, 4, 5, 16, 6, 7, 8, 9)
    for lengths in ([8] * 232 + [9] * 48, [8] * 256, [8] * 256):  # green and copy lengths, red, blue
        used = sorted(set(lengths))
        put(0, 1), put(len(order) - 4, 4)
        for n in order:
            put(n in used, 3)
        put(0, 1)
        if len(used) > 1:
            bits.extend(used.index(n) for n in lengths)
    put(1, 1), put(0, 1), put(1, 1), put(255, 8)  # alpha: always 255
    put(1, 1), put(1, 1), put(0, 1), put(0, 1), put(1, 8)  # distance: 0 = row above, 1 = pixel to the left
    green = lambda s: code(s, 8) if s < 232 else code(464 + s - 232, 9)
    data = [pixel(x, y) for y in range(height) for x in range(width)]
    i = 0
    while i < len(data):
        best, back = 0, 0
        for symbol, distance in enumerate((width, 1)):
            n = 0
            while distance <= i and i + n < len(data) and n < 4096 and data[i + n] == data[i + n - distance]:
                n += 1
            if n > best:
                best, back = n, symbol
        if best < 3:
            green(data[i][1]), code(data[i][0], 8), code(data[i][2], 8)
            i += 1
            continue
        m = best - 1
        if m < 4:
            green(256 + m)
        else:
            top = m.bit_length() - 1
            green(256 + 2 * top + (m >> top - 1 & 1)), put(m & (1 << top - 1) - 1, top - 1)
        code(back, 1)
        i += best
    bits += [0] * (-len(bits) % 8)
    stream = bytes(sum(b << k for k, b in enumerate(bits[j:j + 8])) for j in range(0, len(bits), 8))
    chunk = b'VP8L' + struct.pack('<I', len(stream)) + stream + b'\0' * (len(stream) % 2)
    return b'RIFF' + struct.pack('<I', len(chunk) + 4) + b'WEBP' + chunk


def lake(x, y):
    """Lake with two mountains"""
    if y > 150:
        return (70, 130, 170) if y % 12 > 1 else (110, 165, 200)
    if y > 60 + abs(x - 120) * 0.7:
        return (245, 245, 250) if y < 85 else (105, 115, 130)
    if y > 80 + abs(x - 270) * 0.6:
        return 135, 145, 155
    return (255, 225, 120) if (x - 340) ** 2 + (y - 35) ** 2 < 400 else (185, 215, 240)


def climb(x, y):
    """Height profile of the walk"""
    top = 170 - (x / 3 if x < 240 else 80 - (x - 240) / 2)
    return (245, 247, 249) if y < top else (43, 74, 94) if y < top + 4 else (170, 195, 175)


def picture(n, name, points):
    size = f'cx="{points[0] * 12700}" cy="{points[1] * 12700}"'
    return ('<w:r><w:drawing><wp:inline distT="0" distB="0" distL="0" distR="0">' f'<wp:extent {size}/><wp:docPr id="{n}" name="{name}" descr="{name}"/>'
            f'<a:graphic><a:graphicData uri="{A.replace("main", "picture")}"><pic:pic><pic:nvPicPr><pic:cNvPr id="{n}" name="{name}"/><pic:cNvPicPr/></pic:nvPicPr>'
            f'<pic:blipFill><a:blip r:embed="image{n}"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill>'
            f'<pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext {size}/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr></pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing></w:r>')


NS = f' xmlns:a="{A}" xmlns:pic="{A.replace("main", "picture")}" xmlns:wp="{A.replace("main", "wordprocessingDrawing")}"'
body = (
    p('Three days at Example Lake', 'Title') + p('Report by Alice Example for the walking group, September 2025')
    + p('Arrival', 'Heading1') + p('We took the early train to Sampletown and the bus up the valley. From the hostel you see the whole lake, with the two peaks behind it.')
    + p(picture(1, 'View of the lake', (300, 165)), 'BodyText', '<w:keepNext/>') + p('Picture 1: view from the hostel', 'Caption')
    + p('The walk', 'Heading1') + p('The path climbs slowly through the forest for four hours. After the hut it goes down steeply, walking poles help here. The profile shows the whole way.')
    + p(picture(2, 'Height profile', (300, 150)), 'BodyText', '<w:keepNext/>') + p('Picture 2: height profile of the second day', 'Caption')
    + p('Costs', 'Heading1') + p('Two nights with breakfast were 84 euros per person, the train and the bus 31 euros. We would go there again.') + section())
save(target('docx'), document('Three days at Example Lake', body, style('Caption', 'caption', '<w:spacing w:after="160"/>', '<w:i/><w:color w:val="5C6B75"/><w:sz w:val="18"/>'),
                              media={'image1.webp': ('image1', 'image/webp', webp(400, 220, lake)), 'image2.webp': ('image2', 'image/webp', webp(400, 200, climb))}, extra_ns=NS))
