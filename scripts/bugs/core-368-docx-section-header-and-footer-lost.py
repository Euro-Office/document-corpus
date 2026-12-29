#!/usr/bin/env python3
"""Course handout (DOCX) with two sections on separate pages. Each section has its own header and footer."""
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


def part(tag, text):
    line = '<w:pBdr><w:bottom w:val="single" w:sz="6" w:space="4" w:color="2B4A5E"/></w:pBdr>' if tag == 'hdr' else '<w:jc w:val="center"/>'
    return f'<w:{tag} xmlns:w="{W}">' + p(r(text, '<w:color w:val="2B4A5E"/><w:sz w:val="18"/>'), '', line) + f'</w:{tag}>'


def refs(n):
    return f'<w:headerReference w:type="default" r:id="header{n}"/><w:footerReference w:type="default" r:id="footer{n}"/>'


body = (
    p('First aid for sports trainers', 'Title')
    + p('This evening course lasts three hours. You learn what to do in the first ten minutes after an accident in the sports hall.')
    + p('Programme', 'Heading1')
    + table([2000, 7060], [('Time', 'Topic'), ('18:00', 'Welcome, emergency call'), ('18:30', 'Sprains and bruises'), ('19:15', 'Break'), ('19:30', 'Recovery position, practice in pairs'), ('20:15', 'Heart massage, practice with a dummy')])
    + p('Remember', 'Heading1')
    + p('Stay calm and look after your own safety first. Then call for help and stay with the injured person until help arrives.', 'BodyText', section(refs(1)))
    + p('Material list for the instructor', 'Title')
    + p('Please check the material the day before the course and order what is missing.')
    + table([6060, 3000], [('Material', 'Quantity'), ('Dummy with spare lungs', '4'), ('Blankets', '10'), ('Triangular bandages', '20'), ('Cold packs', '10'), ('Disinfectant wipes', '2 packets'), ('Course certificates', '16')])
    + p('After the course', 'Heading1')
    + p('Clean the dummies, count the blankets and send the list of participants to the office.')
    + section(refs(2), 'nextPage'))
parts = {'header1.xml': ('header', part('hdr', 'Handout for participants')), 'footer1.xml': ('footer', part('ftr', 'Sampletown sports club, courses@example.org')),
         'header2.xml': ('header', part('hdr', 'Instructor only, do not hand out')), 'footer2.xml': ('footer', part('ftr', 'Storage room 3, key at the front desk'))}
save(target('docx'), document('First aid for sports trainers', body, parts=parts))
