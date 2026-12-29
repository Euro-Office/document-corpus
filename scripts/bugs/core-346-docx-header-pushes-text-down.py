#!/usr/bin/env python3
"""Minutes (DOCX) that fill one page exactly, with a header and a footer inside the page margins."""
from office import REL, W, XML, escape, ooxml, rels, save, target


def p(content, style='Normal', extra=''):
    """content: plain text or ready-made runs"""
    return f'<w:p><w:pPr><w:pStyle w:val="{style}"/>{extra}</w:pPr>' + (content if content.startswith('<') else f'<w:r><w:t>{escape(content)}</w:t></w:r>') + '</w:p>'


body = (
    p('Minutes of the parents\' council', 'Title') + p('Tuesday, 20 January 2026, 19:00 to 20:40, music room. Present: 14 parents, two teachers. Minutes: Bob Example.')
    + p('1. School yard', 'Subhead')
    + p('The new climbing frame was approved by the town. It will be built during the Easter holidays. Until then the sand area stays open, the swings are closed for repair.')
    + p('2. Lunch', 'Subhead')
    + p('The survey had 118 answers. Most families are content with the food, but 41 ask for a vegetarian dish every day. The kitchen will try this in March and report the numbers in April.')
    + p('3. Way to school', 'Subhead')
    + p('Cars that stop on the crossing in Example Road are still a problem in the morning. The council will write to the town and ask for a barrier. Volunteers will stand at the crossing in the first week of February.')
    + p('4. Summer party', 'Subhead')
    + p('The party takes place on Friday, 26 June, from 15:00. Each class prepares one game. The council looks after drinks and cakes. Alice Example collects the lists of helpers.')
    + p('5. Library', 'Subhead')
    + p('The library needs readers for the youngest pupils, one hour per week. Three parents have offered to help, two more are needed.')
    + p('6. Homework club', 'Subhead')
    + p('Since November, 22 pupils have come to the homework club on Mondays and Wednesdays. The room is too small for them. The school will offer the music room as a second room from February.')
    + p('7. Money', 'Subhead')
    + p('The account holds 1,312 euros. The council agrees to spend up to 200 euros on new balls and skipping ropes for the breaks. The class trips get 400 euros.')
    + p('8. Next meeting', 'Subhead')
    + p('Tuesday, 17 March 2026, 19:00, music room. Topics can be sent to council@example.org until 10 March.')
    + p('Alice Example, chair                                        Bob Example, minutes', 'Normal', '<w:spacing w:before="600"/>')
    # Header and footer start 1.25 cm from the page edge, the text 2.3 cm from the top and 2 cm from the bottom
    + '<w:sectPr><w:headerReference w:type="default" r:id="header1"/><w:footerReference w:type="default" r:id="footer1"/><w:pgSz w:w="11906" w:h="16838"/>'
    '<w:pgMar w:top="1304" w:right="1418" w:bottom="1134" w:left="1418" w:header="709" w:footer="709" w:gutter="0"/></w:sectPr>')
header = XML + f'<w:hdr xmlns:w="{W}">' + p('Sampletown Primary School, parents\' council', 'Header') + '</w:hdr>'
footer = XML + f'<w:ftr xmlns:w="{W}">' + p('Minutes of 20 January 2026', 'Header', '<w:jc w:val="center"/>') + '</w:ftr>'


def style(sid, name, ppr='', rpr='', base='Normal'):
    return (f'<w:style w:type="paragraph" w:styleId="{sid}"><w:name w:val="{name}"/><w:basedOn w:val="{base}"/>'
            f'<w:pPr>{ppr}</w:pPr><w:rPr>{rpr}</w:rPr></w:style>')


styles = XML + (
    f'<w:styles xmlns:w="{W}"><w:docDefaults><w:rPrDefault><w:rPr><w:rFonts w:ascii="Liberation Sans" w:hAnsi="Liberation Sans" w:cs="Liberation Sans"/>'
    '<w:sz w:val="22"/><w:lang w:val="en-GB"/></w:rPr></w:rPrDefault></w:docDefaults>'
    '<w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/><w:pPr><w:spacing w:after="140" w:line="276" w:lineRule="auto"/></w:pPr></w:style>'
    + style('Title', 'Title', '<w:spacing w:after="80"/>', '<w:b/><w:color w:val="2B4A5E"/><w:sz w:val="40"/>')
    + style('Subhead', 'Subhead', '<w:keepNext/><w:spacing w:before="240" w:after="80"/>', '<w:b/><w:color w:val="2B4A5E"/><w:sz w:val="26"/>')
    + style('Header', 'header', '<w:spacing w:after="0"/>', '<w:color w:val="2B4A5E"/><w:sz w:val="18"/>')
    + '</w:styles>')

wml = 'officedocument.wordprocessingml.'
# Spaces between paragraphs add up, before and after the fix of core#348
settings = XML + f'<w:settings xmlns:w="{W}"><w:compat><w:doNotUseHTMLParagraphAutoSpacing/></w:compat></w:settings>'
parts = {'styles': styles, 'header1': header, 'footer1': footer, 'settings': settings}
save(target('docx'), ooxml('word/document.xml', 'Minutes, 20 January 2026', {'word/document.xml': wml + 'document.main+xml'}
                           | {f'word/{n}.xml': f'{wml}{n.rstrip("0123456789")}+xml' for n in parts}, {
    'word/document.xml': XML + f'<w:document xmlns:w="{W}" xmlns:r="{REL}"><w:body>{body}</w:body></w:document>',
    'word/_rels/document.xml.rels': rels(*((n, n.rstrip('0123456789'), f'{n}.xml') for n in parts))} | {f'word/{n}.xml': x for n, x in parts.items()}))
