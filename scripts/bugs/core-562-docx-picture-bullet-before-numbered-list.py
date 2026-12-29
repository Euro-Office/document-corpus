#!/usr/bin/env python3
"""Instructions for a compost bin (DOCX): a list with a picture as bullet and a numbered list."""
from office import REL, W, XML, escape, ooxml, png, rels, save, target


def p(text, style='', props='', run=''):
    ppr = (f'<w:pStyle w:val="{style}"/>' if style else '') + props
    return f'<w:p>{f"<w:pPr>{ppr}</w:pPr>" if ppr else ""}<w:r>{f"<w:rPr>{run}</w:rPr>" if run else ""}<w:t xml:space="preserve">{escape(text)}</w:t></w:r></w:p>'


def items(num, *lines):
    return ''.join(p(t, props=f'<w:numPr><w:ilvl w:val="0"/><w:numId w:val="{num}"/></w:numPr>') for t in lines)


body = (
    p('Building a compost bin', 'Title') + p('The bin takes the garden waste of a small garden. Two people need about an hour.')
    + p('What you need', 'Heading1') + items(1, '16 boards, 100 x 10 x 2 cm, untreated', '4 posts, 100 cm long', '64 screws, 4 x 50 mm', 'Wire mesh, 1 x 1 m, against mice')
    + p('How to build it', 'Heading1') + items(2, 'Choose a level place in half shade and lay out the wire mesh.', 'Screw four boards to two posts, with gaps of 3 cm. This is the first side.',
                                              'Build the second side in the same way.', 'Stand both sides up and join them with the other eight boards.', 'Start with a layer of twigs so that air gets in from below.')
    + p('Turn the compost after six months. It is ready when it smells like forest soil.', props='<w:spacing w:before="240"/>')
)


def level(kind, text, extra=''):
    return (f'<w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="{kind}"/><w:lvlText w:val="{text}"/>{extra}<w:lvlJc w:val="left"/>'
            '<w:pPr><w:ind w:left="567" w:hanging="567"/></w:pPr></w:lvl>')


# The picture bullet comes first in the numbering part, the definitions of both lists follow
numbering = XML + (
    f'<w:numbering xmlns:w="{W}" xmlns:r="{REL}" xmlns:v="urn:schemas-microsoft-com:vml" xmlns:o="urn:schemas-microsoft-com:office:office">'
    '<w:numPicBullet w:numPicBulletId="0"><w:pict><v:shape id="Leaf" style="width:9pt;height:9pt" o:bullet="t"><v:imagedata r:id="rId1" o:title="Leaf"/></v:shape></w:pict></w:numPicBullet>'
    '<w:abstractNum w:abstractNumId="0"><w:multiLevelType w:val="singleLevel"/>' + level('bullet', '\u2022', '<w:lvlPicBulletId w:val="0"/>')
    + '</w:abstractNum><w:abstractNum w:abstractNumId="1"><w:multiLevelType w:val="singleLevel"/>' + level('decimal', '%1.')
    + '</w:abstractNum><w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num><w:num w:numId="2"><w:abstractNumId w:val="1"/></w:num></w:numbering>')
leaf = png(24, 24, lambda x, y: (106, 141, 58) if (x - 23) ** 2 + (y - 23) ** 2 < 530 and x * x + y * y < 530 else (255, 255, 255))
styles = XML + (f'<w:styles xmlns:w="{W}"><w:docDefaults><w:rPrDefault><w:rPr><w:rFonts w:ascii="Liberation Sans" w:hAnsi="Liberation Sans" w:eastAsia="Liberation Sans" w:cs="Liberation Sans"/><w:sz w:val="22"/><w:lang w:val="en-GB"/></w:rPr></w:rPrDefault>'
                '<w:pPrDefault><w:pPr><w:spacing w:after="120" w:line="276" w:lineRule="auto"/></w:pPr></w:pPrDefault></w:docDefaults>'
                '<w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style>'
                '<w:style w:type="paragraph" w:styleId="Title"><w:name w:val="Title"/><w:basedOn w:val="Normal"/><w:pPr><w:spacing w:after="240"/></w:pPr><w:rPr><w:b/><w:color w:val="355A27"/><w:sz w:val="36"/></w:rPr></w:style>'
                '<w:style w:type="paragraph" w:styleId="Heading1"><w:name w:val="heading 1"/><w:basedOn w:val="Normal"/><w:pPr><w:keepNext/><w:spacing w:before="240"/><w:outlineLvl w:val="0"/></w:pPr><w:rPr><w:b/><w:color w:val="355A27"/><w:sz w:val="26"/></w:rPr></w:style></w:styles>')

document = XML + f'<w:document xmlns:w="{W}"><w:body>{body}' + (
    '<w:sectPr><w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1134" w:right="1247" w:bottom="1134" w:left="1247" w:header="567" w:footer="567" w:gutter="0"/></w:sectPr></w:body></w:document>')
types = {f'word/{n}.xml': f'officedocument.wordprocessingml.{t}+xml' for n, t in (('document', 'document.main'), ('styles', 'styles'), ('numbering', 'numbering'))}
files = ooxml('word/document.xml', 'Building a compost bin', types, {
    'word/document.xml': document, 'word/styles.xml': styles, 'word/numbering.xml': numbering, 'word/media/leaf.png': leaf,
    'word/_rels/document.xml.rels': rels(('rId1', 'styles', 'styles.xml'), ('rId2', 'numbering', 'numbering.xml')),
    'word/_rels/numbering.xml.rels': rels(('rId1', 'image', 'media/leaf.png'))})
files['[Content_Types].xml'] = files['[Content_Types].xml'].replace('<Default ', '<Default Extension="png" ContentType="image/png"/><Default ', 1)
save(target('docx'), files)
