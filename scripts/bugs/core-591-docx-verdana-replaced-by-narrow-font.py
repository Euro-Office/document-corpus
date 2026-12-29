#!/usr/bin/env python3
"""House rules of a holiday flat (DOCX) in Verdana, with the contact line in Trebuchet MS."""
from office import W, XML, escape, ooxml, rels, save, target


def p(text, style='', props='', run=''):
    ppr = (f'<w:pStyle w:val="{style}"/>' if style else '') + props
    return f'<w:p>{f"<w:pPr>{ppr}</w:pPr>" if ppr else ""}<w:r>{f"<w:rPr>{run}</w:rPr>" if run else ""}<w:t xml:space="preserve">{escape(text)}</w:t></w:r></w:p>'


RULES = [
    ('Arrival', 'The flat is ready from 15:00. The key is in the grey box next to the front door, the code is sent to you by e-mail two days before you arrive. Please close the box again and turn the numbers.',
     'You can park one car in the yard, space 4. Bicycles go into the shed behind the house, where you also find a pump and a small repair kit.'),
    ('In the flat', 'Beds are made and towels are in the bathroom cupboard. Spare blankets are in the chest at the end of the hallway. The heating follows a timer, press the round button once for two more hours of warmth.',
     'The stove switches on only when the window is closed or tilted. The dishwasher takes one tab, you find them under the sink together with bags for the bins.'),
    ('Quiet hours', 'The neighbours start work early. Please keep the noise down between 22:00 and 07:00, also on the balcony. Music with headphones is welcome at any time.',),
    ('Waste', 'Paper goes into the blue bin, packaging into the yellow bin and glass to the container at the corner of Mill Lane. Food waste is collected on Tuesdays, everything else on the first Friday of the month.',),
    ('Pets and smoking', 'One dog may stay with you if you told us when you booked. Dogs do not sleep in the beds and are not left alone in the flat. Smoking is allowed on the balcony only, please use the tin on the table.',),
    ('Damage', 'Things break. Tell us the same day and we find a solution, usually without any costs. Please do not repair electrical devices yourself.',),
    ('Departure', 'Please leave the flat by 10:30 on the last day. Start the dishwasher, empty the fridge, close all windows and put the key back into the box. The flat is cleaned after you leave, you only need to sweep it.',
     'If you want to stay longer, ask us the evening before. Often another hour or two is possible, and sometimes even another night.'),
]
body = p('House rules, holiday flat at the lake', 'Title') + ''.join(p(f'{i}. {rule[0]}', 'Heading1') + ''.join(p(t) for t in rule[1:]) for i, rule in enumerate(RULES, 1))
body += p('Questions? Call Alice Example on 01632 960 144 or write to flat@example.org. We wish you a pleasant stay in Sampletown.', props='<w:spacing w:before="240"/>',
          run='<w:rFonts w:ascii="Trebuchet MS" w:hAnsi="Trebuchet MS" w:cs="Trebuchet MS"/><w:sz w:val="22"/>')
styles = XML + (f'<w:styles xmlns:w="{W}"><w:docDefaults><w:rPrDefault><w:rPr><w:rFonts w:ascii="Verdana" w:hAnsi="Verdana" w:eastAsia="Verdana" w:cs="Verdana"/><w:sz w:val="20"/><w:lang w:val="en-GB"/></w:rPr></w:rPrDefault>'
                '<w:pPrDefault><w:pPr><w:spacing w:after="120" w:line="276" w:lineRule="auto"/></w:pPr></w:pPrDefault></w:docDefaults>'
                '<w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style>'
                '<w:style w:type="paragraph" w:styleId="Title"><w:name w:val="Title"/><w:basedOn w:val="Normal"/><w:pPr><w:spacing w:after="240"/></w:pPr><w:rPr><w:b/><w:color w:val="2F5D62"/><w:sz w:val="36"/></w:rPr></w:style>'
                '<w:style w:type="paragraph" w:styleId="Heading1"><w:name w:val="heading 1"/><w:basedOn w:val="Normal"/><w:pPr><w:keepNext/><w:spacing w:before="240"/><w:outlineLvl w:val="0"/></w:pPr><w:rPr><w:b/><w:color w:val="2F5D62"/><w:sz w:val="26"/></w:rPr></w:style></w:styles>')

document = XML + f'<w:document xmlns:w="{W}"><w:body>{body}' + (
    '<w:sectPr><w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1134" w:right="1247" w:bottom="1134" w:left="1247" w:header="567" w:footer="567" w:gutter="0"/></w:sectPr></w:body></w:document>')
types = {f'word/{n}.xml': f'officedocument.wordprocessingml.{t}+xml' for n, t in (('document', 'document.main'), ('styles', 'styles'))}
save(target('docx'), ooxml('word/document.xml', 'House rules', types, {
    'word/document.xml': document, 'word/styles.xml': styles, 'word/_rels/document.xml.rels': rels(('rId1', 'styles', 'styles.xml'))}))
