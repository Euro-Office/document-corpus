#!/usr/bin/env python3
"""Annual report of a garden club (DOCX) with ordinary Word headings on two levels."""
from office import W, XML, escape, ooxml, rels, save, target


def p(content, style='Normal', extra=''):
    """content: plain text or ready-made runs"""
    return f'<w:p><w:pPr><w:pStyle w:val="{style}"/>{extra}</w:pPr>' + (content if content.startswith('<') else f'<w:r><w:t>{escape(content)}</w:t></w:r>') + '</w:p>'


body = (
    p('Annual report 2025', 'Title') + p('Sampletown Garden Club, for the members\' meeting on 27 February 2026')
    + p('The year at a glance', 'Heading1')
    + p('The club had 84 members at the end of the year, six more than in 2024. All 52 plots are in use and nine people are on the waiting list.')
    + p('Garden', 'Heading1')
    + p('Water', 'Heading2') + p('The dry May made the old well run low. Since June, two rainwater tanks with 3,000 litres each supply the lower plots.')
    + p('Paths', 'Heading2') + p('The main path was covered with new gravel on two working days. The side path to the compost area follows in spring.')
    + p('Tool shed', 'Heading2') + p('The shed has a new lock. Keys are available from Bob Example. Two wheelbarrows were replaced.')
    + p('Events', 'Heading1')
    + p('Plant swap', 'Heading2') + p('About 60 visitors came to the plant swap in April. Tomatoes and herbs went fastest.')
    + p('Harvest festival', 'Heading2') + p('The festival in September brought in 640 euros, which pay for the gravel on the side path.')
    + p('Finances', 'Heading1')
    + p('Income was 5,180 euros and spending 4,730 euros. The auditors found no errors.')
    + p('Plans for 2026', 'Heading1')
    + p('Building a second compost area, a course on pruning fruit trees in March and an open day in June.')
    + '<w:sectPr><w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1418" w:right="1418" w:bottom="1134" w:left="1418" w:header="1418" w:footer="1134" w:gutter="0"/></w:sectPr>')


def style(sid, name, ppr='', rpr='', base='Normal'):
    return (f'<w:style w:type="paragraph" w:styleId="{sid}"><w:name w:val="{name}"/><w:basedOn w:val="{base}"/>'
            f'<w:pPr>{ppr}</w:pPr><w:rPr>{rpr}</w:rPr></w:style>')


styles = XML + (
    f'<w:styles xmlns:w="{W}"><w:docDefaults><w:rPrDefault><w:rPr><w:rFonts w:ascii="Liberation Sans" w:hAnsi="Liberation Sans" w:cs="Liberation Sans"/>'
    '<w:sz w:val="22"/><w:lang w:val="en-GB"/></w:rPr></w:rPrDefault></w:docDefaults>'
    '<w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/><w:pPr><w:spacing w:after="140" w:line="276" w:lineRule="auto"/></w:pPr></w:style>'
    + style('Title', 'Title', '<w:spacing w:after="80"/>', '<w:b/><w:color w:val="3B6B1E"/><w:sz w:val="40"/>')
    # The level of a heading is a property of its style, as in every Word document
    + style('Heading1', 'heading 1', '<w:keepNext/><w:spacing w:before="280" w:after="80"/><w:outlineLvl w:val="0"/>', '<w:b/><w:color w:val="3B6B1E"/><w:sz w:val="28"/>')
    + style('Heading2', 'heading 2', '<w:keepNext/><w:spacing w:before="160" w:after="40"/><w:outlineLvl w:val="1"/>', '<w:b/><w:sz w:val="23"/>')
    + '</w:styles>')

wml = 'officedocument.wordprocessingml.'
# Spaces between paragraphs add up, before and after the fix of core#348
settings = XML + f'<w:settings xmlns:w="{W}"><w:compat><w:doNotUseHTMLParagraphAutoSpacing/></w:compat></w:settings>'
parts = {'styles': styles, 'settings': settings}
save(target('docx'), ooxml('word/document.xml', 'Garden club: annual report 2025', {'word/document.xml': wml + 'document.main+xml'}
                           | {f'word/{n}.xml': f'{wml}{n.rstrip("0123456789")}+xml' for n in parts}, {
    'word/document.xml': XML + f'<w:document xmlns:w="{W}"><w:body>{body}</w:body></w:document>',
    'word/_rels/document.xml.rels': rels(*((n, n.rstrip('0123456789'), f'{n}.xml') for n in parts))} | {f'word/{n}.xml': x for n, x in parts.items()}))
