#!/usr/bin/env python3
"""Room booking sheets (DOCX, A5), one section per room, each with a footer of its own."""
from office import REL, W, XML, escape, ooxml, rels, save, target


def p(content, style='Normal', extra=''):
    """content: plain text or ready-made runs"""
    return f'<w:p><w:pPr><w:pStyle w:val="{style}"/>{extra}</w:pPr>' + (content if content.startswith('<') else f'<w:r><w:t>{escape(content)}</w:t></w:r>') + '</w:p>'


def table(widths, rows):
    """The first row is the table head"""
    borders = ''.join(f'<w:{s} w:val="single" w:sz="4" w:space="0" w:color="8A9BA8"/>' for s in ('top', 'left', 'bottom', 'right', 'insideH', 'insideV'))
    out = (f'<w:tbl><w:tblPr><w:tblW w:w="{sum(widths)}" w:type="dxa"/><w:tblBorders>{borders}</w:tblBorders><w:tblLayout w:type="fixed"/>'
           '<w:tblCellMar><w:left w:w="108" w:type="dxa"/><w:right w:w="108" w:type="dxa"/></w:tblCellMar></w:tblPr>'
           '<w:tblGrid>' + ''.join(f'<w:gridCol w:w="{w}"/>' for w in widths) + '</w:tblGrid>')
    for n, row in enumerate(rows):
        out += '<w:tr>' + ''.join(f'<w:tc><w:tcPr><w:tcW w:w="{w}" w:type="dxa"/></w:tcPr>{p(t, "TableText" if n else "TableHead")}</w:tc>' for w, t in zip(widths, row)) + '</w:tr>'
    return out + '</w:tbl>'


ROOMS = [('Oak', 'ground floor', 12, 'Alice Example', '101'), ('Birch', 'ground floor', 8, 'Bob Example', '102'), ('Maple', 'first floor', 20, 'Carol Example', '201'),
         ('Willow', 'first floor', 6, 'Dan Example', '202'), ('Cedar', 'second floor', 30, 'Erin Example', '301')]


def color(text, rgb, more=''):
    return f'<w:r><w:rPr>{more}<w:color w:val="{rgb}"/></w:rPr><w:t xml:space="preserve">{escape(text)}</w:t></w:r>'


body, footers = '', {}
for n, (room, floor, seats, contact, phone) in enumerate(ROOMS, 1):
    # A footer with direct formatting: every converted copy adds styles to the result
    footers[f'footer{n}'] = XML + f'<w:ftr xmlns:w="{W}">' + p(
        color(f'Room {room}  ', '1F6F8B', '<w:b/>') + color(f'{contact}, ', '444444', '<w:i/>') + color(f'extension {phone}', 'A23B2A'), 'Header') + '</w:ftr>'
    body += p(f'Room {room}', 'Title') + p(f'Bookings for 26 to 30 January 2026, {floor}, {seats} seats')
    body += table((1500, 2300, 2700), [('Day', 'Morning', 'Afternoon')] + [(d, ' ', ' ') for d in ('Monday', 'Tuesday', 'Wednesday', 'Thursday', 'Friday')])
    section = (f'<w:sectPr><w:footerReference w:type="default" r:id="footer{n}"/><w:pgSz w:w="8391" w:h="11906"/>'
               '<w:pgMar w:top="1134" w:right="850" w:bottom="1134" w:left="850" w:header="1134" w:footer="567" w:gutter="0"/></w:sectPr>')
    note = 'Write your name into a free field. Leave the room tidy and close the windows.'
    body += p(note, 'Normal', '<w:spacing w:before="200"/>' + (section if n < len(ROOMS) else '')) + (section if n == len(ROOMS) else '')


def style(sid, name, ppr='', rpr='', base='Normal'):
    return (f'<w:style w:type="paragraph" w:styleId="{sid}"><w:name w:val="{name}"/><w:basedOn w:val="{base}"/>'
            f'<w:pPr>{ppr}</w:pPr><w:rPr>{rpr}</w:rPr></w:style>')


styles = XML + (
    f'<w:styles xmlns:w="{W}"><w:docDefaults><w:rPrDefault><w:rPr><w:rFonts w:ascii="Liberation Sans" w:hAnsi="Liberation Sans" w:cs="Liberation Sans"/>'
    '<w:sz w:val="22"/><w:lang w:val="en-GB"/></w:rPr></w:rPrDefault></w:docDefaults>'
    '<w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/><w:pPr><w:spacing w:after="140" w:line="276" w:lineRule="auto"/></w:pPr></w:style>'
    + style('Title', 'Title', '<w:spacing w:after="80"/>', '<w:b/><w:color w:val="1F6F8B"/><w:sz w:val="40"/>')
    + style('Header', 'header', '<w:spacing w:after="0"/>', '<w:color w:val="1F6F8B"/><w:sz w:val="18"/>')
    + style('TableText', 'Table Text', '<w:spacing w:before="60" w:after="60"/>', '<w:sz w:val="20"/>') + style('TableHead', 'Table Head', '', '<w:b/>', 'TableText')
    + '</w:styles>')

wml = 'officedocument.wordprocessingml.'
# Spaces between paragraphs add up, before and after the fix of core#348
settings = XML + f'<w:settings xmlns:w="{W}"><w:compat><w:doNotUseHTMLParagraphAutoSpacing/></w:compat></w:settings>'
parts = {'styles': styles, **footers, 'settings': settings}
save(target('docx'), ooxml('word/document.xml', 'Room booking sheets, week 5', {'word/document.xml': wml + 'document.main+xml'}
                           | {f'word/{n}.xml': f'{wml}{n.rstrip("0123456789")}+xml' for n in parts}, {
    'word/document.xml': XML + f'<w:document xmlns:w="{W}" xmlns:r="{REL}"><w:body>{body}</w:body></w:document>',
    'word/_rels/document.xml.rels': rels(*((n, n.rstrip('0123456789'), f'{n}.xml') for n in parts))} | {f'word/{n}.xml': x for n, x in parts.items()}))
