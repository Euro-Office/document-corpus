#!/usr/bin/env python3
"""Laboratory report (DOCX) with formulas for a mean value, written with a bar over the letter."""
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


M = 'http://schemas.openxmlformats.org/officeDocument/2006/math'


def t(text):
    return f'<m:r><m:t>{escape(text)}</m:t></m:r>'


def bar(text):
    """Line over the letter, from the Accent menu of the equation editor"""
    return f'<m:bar><m:barPr><m:pos m:val="top"/></m:barPr><m:e>{t(text)}</m:e></m:bar>'


def fraction(top, bottom):
    return f'<m:f><m:num>{top}</m:num><m:den>{bottom}</m:den></m:f>'


def formula(*parts):
    return p('<m:oMathPara><m:oMath>' + ''.join(parts) + '</m:oMath></m:oMathPara>')


TIMES = (1.98, 2.03, 2.01, 1.99, 2.04)
body = (
    p('Laboratory report: pendulum', 'Title') + p('Physics course, group 3: Alice Example and Bob Example, 14 January 2026')
    + p('Task', 'Subhead') + p('Measure the period of a pendulum with a length of 1.00 m five times, calculate the mean value and use it to find the gravitational acceleration.')
    + p('Measurements', 'Subhead')
    + table((2400,) + (1300,) * 5, [('Measurement', '1', '2', '3', '4', '5'), ('Period in s', *(f'{x:.2f}' for x in TIMES))])
    + p('Mean value', 'Subhead') + p('The mean value of the period is the sum of all measurements divided by their number:')
    + formula(bar('T'), t('='), fraction(t('1.98+2.03+2.01+1.99+2.04'), t('5')), t(f'={sum(TIMES) / 5:.2f} s'))
    + p('Result', 'Subhead') + p('With the length l and the mean value of the period:')
    + formula(t('g='), fraction(t('4\u22c5\u03c0\u22c5\u03c0\u22c5l'), bar('T') + t('\u22c5') + bar('T')), t(f'={4 * 3.14159265 ** 2 / (sum(TIMES) / 5) ** 2:.2f} m/s\u00b2'))
    + p('The value is close to the expected 9.81 m/s\u00b2. The largest error comes from starting and stopping the watch by hand.')
    + '<w:sectPr><w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1418" w:right="1418" w:bottom="1134" w:left="1418" w:header="1418" w:footer="1134" w:gutter="0"/></w:sectPr>')


def style(sid, name, ppr='', rpr='', base='Normal'):
    return (f'<w:style w:type="paragraph" w:styleId="{sid}"><w:name w:val="{name}"/><w:basedOn w:val="{base}"/>'
            f'<w:pPr>{ppr}</w:pPr><w:rPr>{rpr}</w:rPr></w:style>')


styles = XML + (
    f'<w:styles xmlns:w="{W}"><w:docDefaults><w:rPrDefault><w:rPr><w:rFonts w:ascii="Liberation Sans" w:hAnsi="Liberation Sans" w:cs="Liberation Sans"/>'
    '<w:sz w:val="22"/><w:lang w:val="en-GB"/></w:rPr></w:rPrDefault></w:docDefaults>'
    '<w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/><w:pPr><w:spacing w:after="140" w:line="276" w:lineRule="auto"/></w:pPr></w:style>'
    + style('Title', 'Title', '<w:spacing w:after="80"/>', '<w:b/><w:color w:val="26447A"/><w:sz w:val="40"/>')
    + style('Subhead', 'Subhead', '<w:keepNext/><w:spacing w:before="240" w:after="80"/>', '<w:b/><w:color w:val="26447A"/><w:sz w:val="26"/>')
    + style('TableText', 'Table Text', '<w:spacing w:before="60" w:after="60"/>', '<w:sz w:val="20"/>') + style('TableHead', 'Table Head', '', '<w:b/>', 'TableText')
    + '</w:styles>')

wml = 'officedocument.wordprocessingml.'
# Spaces between paragraphs add up, before and after the fix of core#348
settings = XML + f'<w:settings xmlns:w="{W}"><w:compat><w:doNotUseHTMLParagraphAutoSpacing/></w:compat></w:settings>'
parts = {'styles': styles, 'settings': settings}
save(target('docx'), ooxml('word/document.xml', 'Laboratory report: pendulum', {'word/document.xml': wml + 'document.main+xml'}
                           | {f'word/{n}.xml': f'{wml}{n.rstrip("0123456789")}+xml' for n in parts}, {
    'word/document.xml': XML + f'<w:document xmlns:w="{W}" xmlns:m="{M}"><w:body>{body}</w:body></w:document>',
    'word/_rels/document.xml.rels': rels(*((n, n.rstrip('0123456789'), f'{n}.xml') for n in parts))} | {f'word/{n}.xml': x for n, x in parts.items()}))
