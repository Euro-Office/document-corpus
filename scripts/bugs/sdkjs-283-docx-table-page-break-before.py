#!/usr/bin/env python3
"""Safety walk report (DOCX) whose action list, a table, has to start on a new page."""
from office import W, XML, escape, ooxml, rels, save, target


def p(text, style='', extra=''):
    ppr = (f'<w:pStyle w:val="{style}"/>' if style else '') + extra
    return f'<w:p><w:pPr>{ppr}</w:pPr><w:r><w:t>{escape(text)}</w:t></w:r></w:p>'


WIDTHS = (700, 4300, 2500, 1560)


def cell(i, content, span=1, fill=''):
    pr = f'<w:tcW w:w="{sum(WIDTHS[i:i + span])}" w:type="dxa"/>' + (f'<w:gridSpan w:val="{span}"/>' if span > 1 else '')
    return f'<w:tc><w:tcPr>{pr}' + (f'<w:shd w:val="clear" w:color="auto" w:fill="{fill}"/>' if fill else '') + f'</w:tcPr>{content}</w:tc>'


def row(*cells):
    return '<w:tr><w:trPr><w:cantSplit/></w:trPr>' + ''.join(cells) + '</w:tr>'


ACTIONS = [('Repair the handrail on the north stairs', 'Building maintenance', '30 January'), ('Move the pallets away from emergency exit B', 'Warehouse', 'done'),
           ('Replace the empty eyewash bottle in the workshop', 'Workshop', '23 January'), ('Mark the new forklift route on the floor', 'Warehouse', '13 February'),
           ('Order a second first-aid kit for the packing area', 'Office', '23 January'), ('Check the battery of the exit sign in corridor 2', 'Building maintenance', '30 January'),
           ('Repeat the ladder training for new colleagues', 'Safety officer', '27 February')]
borders = ''.join(f'<w:{s} w:val="single" w:sz="4" w:space="0" w:color="8A9BA8"/>' for s in ('top', 'left', 'bottom', 'right', 'insideH', 'insideV'))
table = (
    f'<w:tbl><w:tblPr><w:tblW w:w="{sum(WIDTHS)}" w:type="dxa"/><w:tblBorders>{borders}</w:tblBorders><w:tblLayout w:type="fixed"/>'
    '<w:tblCellMar><w:top w:w="60" w:type="dxa"/><w:left w:w="108" w:type="dxa"/><w:bottom w:w="60" w:type="dxa"/><w:right w:w="108" w:type="dxa"/></w:tblCellMar></w:tblPr>'
    '<w:tblGrid>' + ''.join(f'<w:gridCol w:w="{w}"/>' for w in WIDTHS) + '</w:tblGrid>'
    # The page break belongs to the first paragraph of the first cell: the action list is handed out as a separate sheet
    + row(cell(0, p('Action list', 'TableTitle', '<w:pageBreakBefore/>'), 4, 'DCE6EC'))
    + row(*(cell(i, p(t, 'TableHead')) for i, t in enumerate(('No.', 'Action', 'Responsible', 'Due'))))
    + ''.join(row(*(cell(i, p(t, 'TableText')) for i, t in enumerate((str(n), *a)))) for n, a in enumerate(ACTIONS, 1)) + '</w:tbl>')

body = (
    p('Safety walk, January 2026', 'Title') + p('Example Logistics, warehouse and workshop, 14 January 2026', 'Subtitle')
    + p('Summary', 'Heading1')
    + p('Alice Example (safety officer) and Bob Example (warehouse) walked through all areas between 09:00 and 11:30. The overall impression is good: '
        'walkways are clear, fire extinguishers are in date and the machines have their guards. Seven points need attention, one of them was solved on the spot.')
    + p('Observations', 'Heading1')
    + p('The handrail on the north stairs is loose at the upper end. The stairs stay open, but the rail has to be fixed this month.')
    + p('Two pallets stood in front of emergency exit B. They were moved during the walk. The reason is the missing parking space for returns, which the new forklift route will provide.')
    + p('In the workshop, the eyewash bottle next to the grinding machine is empty. In the packing area there is only one first-aid kit for two shifts.')
    + p('Next steps', 'Heading1')
    + p('The action list on the next page goes to all team leads. The next safety walk is planned for 15 April 2026.')
    + table + p('Questions go to safety@example.org.')
    + '<w:sectPr><w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1418" w:right="1418" w:bottom="1134" w:left="1418" w:header="709" w:footer="709" w:gutter="0"/></w:sectPr>')


def style(sid, name, ppr='', rpr='', base='Normal'):
    return (f'<w:style w:type="paragraph" w:styleId="{sid}"><w:name w:val="{name}"/><w:basedOn w:val="{base}"/>'
            f'<w:pPr>{ppr}</w:pPr><w:rPr>{rpr}</w:rPr></w:style>')


tight = '<w:spacing w:before="0" w:after="0"/>'
styles = XML + (
    f'<w:styles xmlns:w="{W}"><w:docDefaults><w:rPrDefault><w:rPr><w:rFonts w:ascii="Liberation Sans" w:hAnsi="Liberation Sans" w:cs="Liberation Sans"/>'
    '<w:sz w:val="22"/><w:lang w:val="en-GB"/></w:rPr></w:rPrDefault><w:pPrDefault><w:pPr><w:spacing w:after="140" w:line="276" w:lineRule="auto"/></w:pPr></w:pPrDefault></w:docDefaults>'
    '<w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style>'
    + style('Title', 'Title', tight, '<w:b/><w:color w:val="2B4A5E"/><w:sz w:val="44"/>')
    + style('Subtitle', 'Subtitle', '<w:spacing w:after="240"/>', '<w:color w:val="5C6B75"/>')
    + style('Heading1', 'heading 1', '<w:keepNext/><w:spacing w:before="280" w:after="80"/><w:outlineLvl w:val="0"/>', '<w:b/><w:color w:val="2B4A5E"/><w:sz w:val="28"/>')
    + style('TableText', 'Table Text', tight, '<w:sz w:val="20"/>') + style('TableHead', 'Table Head', '', '<w:b/>', 'TableText')
    + style('TableTitle', 'Table Title', '', '<w:b/><w:color w:val="2B4A5E"/><w:sz w:val="28"/>', 'TableText') + '</w:styles>')

wml = 'officedocument.wordprocessingml.'
save(target('docx'), ooxml('word/document.xml', 'Safety walk, January 2026', {'word/document.xml': wml + 'document.main+xml', 'word/styles.xml': wml + 'styles+xml'}, {
    'word/document.xml': XML + f'<w:document xmlns:w="{W}"><w:body>{body}</w:body></w:document>', 'word/styles.xml': styles,
    'word/_rels/document.xml.rels': rels(('rId1', 'styles', 'styles.xml'))}))
