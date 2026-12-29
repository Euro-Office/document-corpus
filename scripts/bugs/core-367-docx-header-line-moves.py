#!/usr/bin/env python3
"""Course handout (DOCX): the same header with a drawn line on both pages, the second page starts with a table."""
from office import A, REL, W, XML, escape, ooxml, rels, save, target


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


WP = 'http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing'
WPS = 'http://schemas.microsoft.com/office/word/2010/wordprocessingShape'
MC = 'http://schemas.openxmlformats.org/markup-compatibility/2006'
line = (
    f'<w:r><mc:AlternateContent><mc:Choice Requires="wps"><w:drawing><wp:anchor distT="0" distB="0" distL="0" distR="0" simplePos="0" relativeHeight="2" behindDoc="0" locked="0" layoutInCell="1" allowOverlap="1">'
    '<wp:simplePos x="0" y="0"/><wp:positionH relativeFrom="column"><wp:posOffset>0</wp:posOffset></wp:positionH><wp:positionV relativeFrom="paragraph"><wp:posOffset>216000</wp:posOffset></wp:positionV>'
    '<wp:extent cx="5760000" cy="0"/><wp:effectExtent l="0" t="0" r="0" b="0"/><wp:wrapNone/><wp:docPr id="1" name="Header line" descr="Line below the header text"/><wp:cNvGraphicFramePr/>'
    f'<a:graphic xmlns:a="{A}"><a:graphicData uri="{WPS}"><wps:wsp><wps:cNvCnPr/><wps:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="5760000" cy="0"/></a:xfrm><a:prstGeom prst="line"><a:avLst/></a:prstGeom>'
    '<a:ln w="19050"><a:solidFill><a:srgbClr val="B3261E"/></a:solidFill></a:ln></wps:spPr><wps:bodyPr/></wps:wsp></a:graphicData></a:graphic></wp:anchor></w:drawing></mc:Choice></mc:AlternateContent></w:r>')
header = XML + f'<w:hdr xmlns:w="{W}" xmlns:mc="{MC}" xmlns:wp="{WP}" xmlns:wps="{WPS}">' + p(
    line + '<w:r><w:t>First aid course, January 2026</w:t></w:r>', 'Header', '<w:spacing w:before="120"/>') + p(' ', 'Header') + '</w:hdr>'
section = ('<w:sectPr><w:headerReference w:type="default" r:id="header1"/><w:pgSz w:w="11906" w:h="16838"/>'
           '<w:pgMar w:top="1701" w:right="1418" w:bottom="1134" w:left="1418" w:header="709" w:footer="1134" w:gutter="0"/></w:sectPr>')
body = (
    p('First aid course: handout', 'Title') + p('Sampletown community room, Saturday 24 January 2026, 9:00 to 16:00. Trainer: Alice Example.')
    + p('What we practise', 'Subhead') + p('Checking whether a person is responsive, making an emergency call, the recovery position, chest compressions and the use of a defibrillator.')
    + p('What to bring', 'Subhead') + p('Comfortable clothes and something to write with. Drinks are provided. Lunch is from 12:00 to 13:00, the canteen next door is open.')
    + p('Certificate', 'Subhead') + p('You receive the certificate at the end of the day if you have taken part in all exercises. It is valid for two years. The timetable is on the next page.', 'Normal', section)
    # The second section starts with the table, there is no paragraph before it
    + table((1500, 4700, 2800), [('Time', 'Topic', 'Room'), ('9:00', 'Welcome, checking the scene', 'Main room'), ('9:45', 'Emergency call', 'Main room'), ('10:30', 'Recovery position', 'Gym'),
                                 ('12:00', 'Lunch', 'Canteen'), ('13:00', 'Chest compressions', 'Gym'), ('14:15', 'Defibrillator', 'Gym'), ('15:30', 'Questions, certificates', 'Main room')])
    + p('Please be back in the room on time after the breaks.', 'Normal', '<w:spacing w:before="200"/>') + section)


def style(sid, name, ppr='', rpr='', base='Normal'):
    return (f'<w:style w:type="paragraph" w:styleId="{sid}"><w:name w:val="{name}"/><w:basedOn w:val="{base}"/>'
            f'<w:pPr>{ppr}</w:pPr><w:rPr>{rpr}</w:rPr></w:style>')


styles = XML + (
    f'<w:styles xmlns:w="{W}"><w:docDefaults><w:rPrDefault><w:rPr><w:rFonts w:ascii="Liberation Sans" w:hAnsi="Liberation Sans" w:cs="Liberation Sans"/>'
    '<w:sz w:val="22"/><w:lang w:val="en-GB"/></w:rPr></w:rPrDefault></w:docDefaults>'
    '<w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/><w:pPr><w:spacing w:after="140" w:line="276" w:lineRule="auto"/></w:pPr></w:style>'
    + style('Title', 'Title', '<w:spacing w:after="80"/>', '<w:b/><w:color w:val="B3261E"/><w:sz w:val="40"/>')
    + style('Subhead', 'Subhead', '<w:keepNext/><w:spacing w:before="240" w:after="80"/>', '<w:b/><w:color w:val="B3261E"/><w:sz w:val="26"/>')
    + style('Header', 'header', '<w:spacing w:after="0"/>', '<w:color w:val="B3261E"/><w:sz w:val="18"/>')
    + style('TableText', 'Table Text', '<w:spacing w:before="60" w:after="60"/>', '<w:sz w:val="20"/>') + style('TableHead', 'Table Head', '', '<w:b/>', 'TableText')
    + '</w:styles>')

wml = 'officedocument.wordprocessingml.'
# Spaces between paragraphs add up, before and after the fix of core#348
settings = XML + f'<w:settings xmlns:w="{W}"><w:compat><w:doNotUseHTMLParagraphAutoSpacing/></w:compat></w:settings>'
parts = {'styles': styles, 'header1': header, 'settings': settings}
save(target('docx'), ooxml('word/document.xml', 'First aid course: handout', {'word/document.xml': wml + 'document.main+xml'}
                           | {f'word/{n}.xml': f'{wml}{n.rstrip("0123456789")}+xml' for n in parts}, {
    'word/document.xml': XML + f'<w:document xmlns:w="{W}" xmlns:r="{REL}"><w:body>{body}</w:body></w:document>',
    'word/_rels/document.xml.rels': rels(*((n, n.rstrip('0123456789'), f'{n}.xml') for n in parts))} | {f'word/{n}.xml': x for n, x in parts.items()}))
