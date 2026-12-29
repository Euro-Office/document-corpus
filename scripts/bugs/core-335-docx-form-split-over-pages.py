#!/usr/bin/env python3
"""Registration form (DOCX), one page, whose fill-in part is a section of its own between continuous section breaks."""
from office import W, XML, escape, ooxml, rels, save, target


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


def section(kind, protected):
    """Word protects forms per section, so the part to fill in stands between continuous breaks"""
    return (f'<w:sectPr>{kind}<w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1418" w:right="1418" w:bottom="1134" w:left="1418" w:header="1418" w:footer="1134" w:gutter="0"/>'
            f'<w:formProt w:val="{protected}"/></w:sectPr>')


CONTINUOUS = '<w:type w:val="continuous"/>'
body = (
    p('Holiday workshop: build your own kite', 'Title')
    + p('Tuesday to Thursday, 7 to 9 April 2026, 10:00 to 15:00, Sampletown youth centre')
    + p('For children from 8 to 13 years. The fee of 24 euros covers material and lunch. Please hand in this form by 20 March.', 'Normal', section('', 1))
    + p('Please fill in', 'Subhead')
    + table((3000, 6000), [('Question', 'Your answer')] + [(t, ' ') for t in ('Name of the child', 'Date of birth', 'Name of a parent', 'Phone during the day', 'Food allergies')])
    + p('My child may go home alone:   yes / no', 'Normal', '<w:spacing w:before="200"/>' + section(CONTINUOUS, 0))
    + p('What to bring', 'Subhead') + p('Old clothes, a pencil, a ruler and something to drink. We fly the kites on Thursday afternoon if the wind allows it.')
    + p('Contact', 'Subhead') + p('Alice Example, youth centre, 5 Example Square, Sampletown, workshop@example.org')
    + p('Date and signature: ____________________________________', 'Normal', '<w:spacing w:before="600"/>') + section(CONTINUOUS, 1))


def style(sid, name, ppr='', rpr='', base='Normal'):
    return (f'<w:style w:type="paragraph" w:styleId="{sid}"><w:name w:val="{name}"/><w:basedOn w:val="{base}"/>'
            f'<w:pPr>{ppr}</w:pPr><w:rPr>{rpr}</w:rPr></w:style>')


styles = XML + (
    f'<w:styles xmlns:w="{W}"><w:docDefaults><w:rPrDefault><w:rPr><w:rFonts w:ascii="Liberation Sans" w:hAnsi="Liberation Sans" w:cs="Liberation Sans"/>'
    '<w:sz w:val="22"/><w:lang w:val="en-GB"/></w:rPr></w:rPrDefault></w:docDefaults>'
    '<w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/><w:pPr><w:spacing w:after="140" w:line="276" w:lineRule="auto"/></w:pPr></w:style>'
    + style('Title', 'Title', '<w:spacing w:after="80"/>', '<w:b/><w:color w:val="5A2E7A"/><w:sz w:val="40"/>')
    + style('Subhead', 'Subhead', '<w:keepNext/><w:spacing w:before="240" w:after="80"/>', '<w:b/><w:color w:val="5A2E7A"/><w:sz w:val="26"/>')
    + style('TableText', 'Table Text', '<w:spacing w:before="60" w:after="60"/>', '<w:sz w:val="20"/>') + style('TableHead', 'Table Head', '', '<w:b/>', 'TableText')
    + '</w:styles>')

wml = 'officedocument.wordprocessingml.'
# Spaces between paragraphs add up, before and after the fix of core#348
settings = XML + f'<w:settings xmlns:w="{W}"><w:compat><w:doNotUseHTMLParagraphAutoSpacing/></w:compat></w:settings>'
parts = {'styles': styles, 'settings': settings}
save(target('docx'), ooxml('word/document.xml', 'Registration for the holiday workshop', {'word/document.xml': wml + 'document.main+xml'}
                           | {f'word/{n}.xml': f'{wml}{n.rstrip("0123456789")}+xml' for n in parts}, {
    'word/document.xml': XML + f'<w:document xmlns:w="{W}"><w:body>{body}</w:body></w:document>',
    'word/_rels/document.xml.rels': rels(*((n, n.rstrip('0123456789'), f'{n}.xml') for n in parts))} | {f'word/{n}.xml': x for n, x in parts.items()}))
