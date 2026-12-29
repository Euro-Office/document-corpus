#!/usr/bin/env python3
"""Parcel return form (DOCX). The box for the stamp is an old VML rectangle whose size is given by its right and bottom edge only."""
from office import REL, W, XML, escape, ooxml, rels, save, target


def r(text, rpr=''):
    return f'<w:r><w:rPr>{rpr}</w:rPr><w:t xml:space="preserve">{escape(text)}</w:t></w:r>'


def p(content, style='BodyText', extra=''):
    """content: plain text, or runs"""
    ppr = (f'<w:pStyle w:val="{style}"/>' if style else '') + extra
    return f'<w:p><w:pPr>{ppr}</w:pPr>{content if content.startswith("<") else r(content) if content else ""}</w:p>'


def table(widths, rows, first=''):
    """First row is the head. first: paragraph properties of the first paragraph"""
    borders = ''.join(f'<w:{s} w:val="single" w:sz="4" w:space="0" w:color="8A9BA8"/>' for s in ('top', 'left', 'bottom', 'right', 'insideH', 'insideV'))
    xml = (f'<w:tbl><w:tblPr><w:tblW w:w="{sum(widths)}" w:type="dxa"/><w:tblBorders>{borders}</w:tblBorders><w:tblLayout w:type="fixed"/>'
           '<w:tblCellMar><w:top w:w="60" w:type="dxa"/><w:left w:w="108" w:type="dxa"/><w:bottom w:w="60" w:type="dxa"/><w:right w:w="108" w:type="dxa"/></w:tblCellMar></w:tblPr>'
           '<w:tblGrid>' + ''.join(f'<w:gridCol w:w="{w}"/>' for w in widths) + '</w:tblGrid>')
    for n, row in enumerate(rows):
        shade = '' if n else '<w:shd w:val="clear" w:color="auto" w:fill="DCE6EC"/>'
        xml += '<w:tr>' + ''.join(f'<w:tc><w:tcPr><w:tcW w:w="{widths[i]}" w:type="dxa"/>{shade}</w:tcPr>'
                                  + p(t, 'TableText' if n else 'TableHead', '' if n or i else first) + '</w:tc>' for i, t in enumerate(row)) + '</w:tr>'
    return xml + '</w:tbl>'


def section(refs='', kind='', size='<w:pgSz w:w="11906" w:h="16838"/>'):
    return (f'<w:sectPr>{refs}' + (f'<w:type w:val="{kind}"/>' if kind else '') + size +
            '<w:pgMar w:top="1418" w:right="1418" w:bottom="1134" w:left="1418" w:header="709" w:footer="709" w:gutter="0"/></w:sectPr>')


def style(sid, name, ppr='', rpr='', base='Normal'):
    return (f'<w:style w:type="paragraph" w:styleId="{sid}"><w:name w:val="{name}"/><w:basedOn w:val="{base}"/>'
            f'<w:pPr>{ppr}</w:pPr><w:rPr>{rpr}</w:rPr></w:style>')


def document(title, body, named='', parts={}, extra_ns='', compat='<w:doNotUseHTMLParagraphAutoSpacing/>', fonts='w:ascii="Liberation Sans" w:hAnsi="Liberation Sans" w:cs="Liberation Sans"'):
    """parts: {name in word/: (type, inner XML)}, the relationship id is the name without .xml"""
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
    return ooxml('word/document.xml', title, {f'word/{n}': f'officedocument.wordprocessingml.{t}+xml' for n, (t, _) in files.items()},
                 {f'word/{n}': XML + x for n, (_, x) in files.items()}
                 | {'word/_rels/document.xml.rels': rels(*((n[:-4], t, n) for n, (t, _) in files.items() if n != 'document.xml'))})


VML = ' xmlns:v="urn:schemas-microsoft-com:vml"'
# No width and height: the edges are at 300 and 440 points, and at 10 and 90 points
stamp = ('<w:r><w:pict><v:rect id="stamp" style="position:absolute;margin-left:300pt;margin-top:10pt;margin-right:440pt;margin-bottom:90pt" fillcolor="#fff2cc" strokecolor="#7f6000" strokeweight="1.5pt"/></w:pict></w:r>')
line = '______________________________'
body = (
    p('Return form', 'Title') + p('Example Online Shop, returns department, 3 Sample Square, Sampletown')
    + p('Put this form into the parcel. The yellow box on the right is for the stamp of our warehouse, please leave it empty.')
    + p(stamp + r('Your details'), 'Heading1') + p(f'Name: {line}') + p(f'Order number: {line}') + p(f'Date: {line}')
    + p('Articles you send back', 'Heading1')
    + table([1500, 4060, 1200, 2300], [('Article', 'Name', 'Pieces', 'Reason (1 to 4)')] + [('', '', '', '')] * 5)
    + p('Reasons: 1 does not fit, 2 damaged, 3 wrong article, 4 other', 'BodyText', '<w:spacing w:before="120"/>')
    + p('How you get your money', 'Heading1') + p('We pay the amount back within 14 days, in the same way as you paid. Questions go to returns@example.org.') + section())
save(target('docx'), document('Return form', body, extra_ns=VML))
