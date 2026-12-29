#!/usr/bin/env python3
"""Report about a village survey (DOCX). A footnote contains a table whose row continues on the next page."""
from office import A, REL, W, XML, escape, ooxml, rels, save, target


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


MARK = '<w:vertAlign w:val="superscript"/>'
QUESTIONS = ('How do you usually get to work? How long does it take, and do you change on the way? ', 'Which bus stops do you use, and at what time of the day? ', 'Do you feel safe when you walk to the stop in the dark? ',
             'Would you use a bus that has to be ordered by phone or on the web? ', 'How much would you pay for one ride within the village? ', 'Do you own a bicycle, and do you use it in winter? ',
             'Which roads do you avoid with a bicycle, and why? ', 'Is there a safe place for your bicycle at the station? ', 'Do your children walk to school alone? If not, what would have to change? ',
             'Do you share a car with neighbours? Could you imagine doing so? ', 'How often do you order goods that are delivered to your door? ', 'What would you change first if you could decide alone? ')
note = (p(f'<w:r><w:rPr>{MARK}</w:rPr><w:footnoteRef/></w:r>' + r(' The questions in full:'), 'TableText')
        + table([1600, 7460], [('Part', 'Questions'), ('Travel', ''.join(f'{n}. {q}' for n, q in enumerate(QUESTIONS * 3, 1)))]) + p('', 'TableText'))
footnotes = (f'<w:footnotes xmlns:w="{W}"><w:footnote w:type="separator" w:id="-1"><w:p><w:r><w:separator/></w:r></w:p></w:footnote>'
             f'<w:footnote w:type="continuationSeparator" w:id="0"><w:p><w:r><w:continuationSeparator/></w:r></w:p></w:footnote><w:footnote w:id="1">{note}</w:footnote></w:footnotes>')
body = (
    p('Getting around in Sampletown', 'Title') + p('Results of the survey of autumn 2025, summary for the council meeting on 20 January 2026')
    + p('Background', 'Heading1')
    + p('The bus to the station runs once an hour and not at all on Sundays. The council wants to know what people need before it signs a new contract with the bus company. All 640 households got a form with questions, 212 of them sent it back.')
    + p('Most answers came from the old centre and from the houses along the main road. Only a few came from the new estate on the hill, although the way to the station is longest there. A second round in spring is meant to close this gap.')
    + p('Results', 'Heading1')
    + p('More than half of the people who answered drive to work alone. One in five would leave the car at home if there were a bus every half hour in the morning. A bus that can be ordered by phone was popular with older people.')
    + p('Many answers are about the road to the school. There is no pavement between the bridge and the sports ground, and cars drive fast here. Parents ask for a speed limit and better lights.')
    + p(r('The form had two pages. It asked about the way to work, about shopping and about the way to school.') + f'<w:r><w:rPr>{MARK}</w:rPr><w:footnoteReference w:id="1"/></w:r>')
    + p('Bicycles', 'Heading1') + p('Four out of ten people have a bicycle that they use every week. In winter it is only one out of ten. The bicycle stands at the station are full by 07:30, and there is no roof over them.')
    + p('Next steps', 'Heading1') + p('The council discusses the results on 20 January. Bob Example prepares a proposal for a bus every half hour and asks the county about the speed limit on the school road.')
    + p('The full table with all answers is available at the town hall or from survey@example.org.') + section())
save(target('docx'), document('Getting around in Sampletown', body, parts={'footnotes.xml': ('footnotes', footnotes)}))
