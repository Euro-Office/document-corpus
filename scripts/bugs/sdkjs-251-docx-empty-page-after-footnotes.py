#!/usr/bin/env python3
"""Guide to a village archive (DOCX). A page with footnotes ends a section, the next section is continuous and its first paragraph has a page break before."""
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


def note(n):
    return f'<w:r><w:rPr><w:vertAlign w:val="superscript"/></w:rPr><w:footnoteReference w:id="{n}"/></w:r>'


NOTES = ('Closed on public holidays and in the first week of August.', 'The reading room has eight places. Two of them have a screen for microfilm.')
separators = ''.join(f'<w:footnote w:type="{t}" w:id="{i}"><w:p><w:r><w:{t}/></w:r></w:p></w:footnote>' for i, t in ((-1, 'separator'), (0, 'continuationSeparator')))
footnotes = (f'<w:footnotes xmlns:w="{W}">{separators}' + ''.join(
    f'<w:footnote w:id="{n}">' + p('<w:r><w:rPr><w:vertAlign w:val="superscript"/></w:rPr><w:footnoteRef/></w:r>' + r(' ' + t), 'FootnoteText') + '</w:footnote>' for n, t in enumerate(NOTES, 1)) + '</w:footnotes>')
body = (
    p('Sampletown village archive', 'Title')
    + p('A short guide for visitors')
    + p('Opening hours', 'Heading1')
    + p(r('The archive is open on Tuesday and Thursday from 14:00 to 18:00.') + note(1) + r(' Please register by e-mail at archive@example.org at least two days before your visit.'))
    + p('The reading room', 'Heading1')
    + p(r('Files are read in the reading room on the first floor.') + note(2) + r(' Bags and coats stay in the lockers at the entrance. Pencils and paper are at every place, pens are not allowed.'))
    + p('You may take photographs without flash. Copies cost 20 cents a page and are ready the next opening day.')
    # Section 1 ends here. Section 2 is continuous and has the same page size
    + p('Alice Example and Bob Example look after the archive as volunteers.', extra=section())
    + p('What the archive holds', 'Heading1', '<w:pageBreakBefore/>')
    + p('The oldest file is the tax list of 1712. The records of the parish council are complete from 1848 on.')
    + table([2400, 4260, 2400], [('Shelf', 'Content', 'Years'), ('A', 'Parish council, minutes', '1848 to 1972'), ('B', 'School, class registers', '1880 to 1965'),
                                 ('C', 'Fire brigade, logbooks', '1901 to 1988'), ('D', 'Maps and building plans', '1790 to 1950'), ('E', 'Photographs, 2,300 prints', '1895 to 1990')])
    + p('Files that are less than thirty years old, and files with personal data, can only be read with a permit from the parish council.', extra='<w:spacing w:before="200" w:after="140"/>')
    + section(kind='continuous'))
save(target('docx'), document('Sampletown village archive', body, style('FootnoteText', 'footnote text', '', '<w:sz w:val="18"/>'), {'footnotes.xml': ('footnotes', footnotes)}, ''))
