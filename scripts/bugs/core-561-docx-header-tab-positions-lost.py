#!/usr/bin/env python3
"""Rehearsal plan of a choir (DOCX). Positional tabs put the parts of the header and footer in the centre and at the right margin."""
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


def document(title, body, named='', parts={}, compat='<w:doNotUseHTMLParagraphAutoSpacing/>', fonts='w:ascii="Liberation Sans" w:hAnsi="Liberation Sans" w:cs="Liberation Sans"'):
    """parts: {name in word/: (type, inner XML)}, the relationship id is the name without .xml"""
    tight = '<w:spacing w:before="0" w:after="0"/>'
    ns = f'xmlns:w="{W}" xmlns:r="{REL}"'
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


def ptab(where, leader='none'):
    return f'<w:r><w:ptab w:relativeTo="margin" w:alignment="{where}" w:leader="{leader}"/></w:r>'


def field(code, shown):
    return f'<w:fldSimple w:instr=" {code} ">{r(shown)}</w:fldSimple>'


NS = f'xmlns:w="{W}"'
header = f'<w:hdr {NS}>' + p(r('Sampletown Choir') + ptab('center') + r('Rehearsal plan') + ptab('right') + r('Spring 2026'), 'HeaderLine') + '</w:hdr>'
footer = f'<w:ftr {NS}>' + p(r('Questions: choir@example.org') + ptab('right', 'dot') + r('Page ') + field('PAGE', '1'), 'HeaderLine') + '</w:ftr>'
body = (
    p('Rehearsals for the spring concert', 'Title')
    + p('We meet every Thursday from 19:30 to 21:30 in the hall of the primary school, 7 Placeholder Lane. Please be there ten minutes earlier for the warm-up.')
    + table([1700, 4300, 3060], [('Date', 'Pieces', 'Who'), ('5 February', 'Opening song, first verse', 'Everyone'), ('12 February', 'Opening song, all verses', 'Everyone'),
                                 ('19 February', 'Two folk songs', 'Sopranos and altos'), ('26 February', 'Two folk songs', 'Tenors and basses'),
                                 ('5 March', 'Evening song in four parts', 'Everyone'), ('12 March', 'Full programme', 'Everyone, with piano'), ('19 March', 'Dress rehearsal', 'Everyone, with piano')])
    + p('What to bring', 'Heading1') + p('Bring your folder, a pencil and something to drink. Sheet music for new members is on the table next to the entrance.')
    + p('Concert day', 'Heading1') + p('The concert is on Saturday, 21 March 2026, at 18:00. Meet at 16:30 for a short sound check. Alice Example collects the folders afterwards.')
    + section('<w:headerReference w:type="default" r:id="header1"/><w:footerReference w:type="default" r:id="footer1"/>'))
save(target('docx'), document('Rehearsal plan, spring 2026', body, style('HeaderLine', 'Header Line', '', '<w:color w:val="5C6B75"/><w:sz w:val="18"/>'),
                              {'header1.xml': ('header', header), 'footer1.xml': ('footer', footer)}))
