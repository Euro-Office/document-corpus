#!/usr/bin/env python3
"""Route profile of a hike (PPTX): the hills are a freeform shape made of quadratic curves."""
from office import A, P, REL, XML, escape, ooxml, rels, save, target

NS = f'xmlns:a="{A}" xmlns:r="{REL}" xmlns:p="{P}"'
CM = 360000


def sp(i, name, x, y, w, h, look, text='', ph='', geometry='<a:prstGeom prst="rect"><a:avLst/></a:prstGeom>'):
    """look: fill and line, empty for a placeholder or text box; text: paragraphs"""
    return (f'<p:sp><p:nvSpPr><p:cNvPr id="{i}" name="{name}"/><p:cNvSpPr/><p:nvPr>{ph}</p:nvPr></p:nvSpPr><p:spPr><a:xfrm><a:off x="{int(x * CM)}" y="{int(y * CM)}"/>'
            f'<a:ext cx="{int(w * CM)}" cy="{int(h * CM)}"/></a:xfrm>{geometry}{look}</p:spPr><p:txBody><a:bodyPr lIns="0" rIns="0"/><a:lstStyle/>{text or "<a:p><a:endParaRPr/></a:p>"}</p:txBody></p:sp>')


def fill(color):
    return f'<a:solidFill><a:srgbClr val="{color}"/></a:solidFill>'


def para(text, size, color='2F3437', bold=0, props='<a:buNone/>', indent=0, align='l'):
    return (f'<a:p><a:pPr marL="{int(indent * CM)}" indent="{-int(indent * CM)}" algn="{align}"><a:spcAft><a:spcPts val="900"/></a:spcAft>{props}</a:pPr>'
            f'<a:r><a:rPr lang="en-GB" sz="{size * 100}" b="{bold}">{fill(color)}</a:rPr><a:t>{escape(text)}</a:t></a:r></a:p>')


def tree(shapes, name='', bg=''):
    return (f'<p:cSld{name}>{bg}<p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/>{"".join(shapes)}</p:spTree></p:cSld>')


def heading(i, text):
    return sp(i, 'Title', 2.5, 1.7, 28.8, 2, '', para(text, 32, '3B4A54', 1), '<p:ph type="title"/>')


def content(i, paras):
    return sp(i, 'Content', 2.5, 4.8, 28.8, 11.5, '', paras, '<p:ph type="body" idx="1"/>')


def hills(points):
    # Every curve is quadratic: control point, end point. 1000 units = 1 km across, 1 unit = 1 m up
    path = ''.join('<a:quadBezTo>' + ''.join(f'<a:pt x="{x}" y="{900 - y}"/>' for x, y in pair) + '</a:quadBezTo>' for pair in points)
    return ('<a:custGeom><a:avLst/><a:gdLst/><a:ahLst/><a:cxnLst/><a:rect l="0" t="0" r="r" b="b"/><a:pathLst><a:path w="12000" h="900"><a:moveTo><a:pt x="0" y="900"/></a:moveTo>'
            f'<a:lnTo><a:pt x="0" y="700"/></a:lnTo>{path}<a:lnTo><a:pt x="12000" y="900"/></a:lnTo><a:close/></a:path></a:pathLst></a:custGeom>')


PROFILE = [((1500, 180), (2500, 450)), ((3500, 780), (4500, 480)), ((5300, 260), (6500, 560)), ((7800, 1060), (9200, 520)), ((10200, 160), (12000, 200))]
line = '<a:ln w="28575"><a:solidFill><a:srgbClr val="355A27"/></a:solidFill></a:ln>'
label = lambda i, x, y, text: sp(i, f'Label {i}', x, y, 7, 1, '', para(text, 14, '4A5257'))
slides = [
    [heading(2, 'Round trip over the Example Ridge'), sp(3, 'Profile', 2.5, 6, 28.8, 8, fill('A9C48A') + line, geometry=hills(PROFILE)),
     label(4, 2.5, 14.3, 'Start: Sampletown, 200 m'), label(5, 16, 14.3, 'Summit at km 7.6, 790 m'), label(6, 25.5, 14.3, 'End: Exampleville, 200 m'),
     sp(7, 'Facts', 2.5, 4, 28.8, 1.2, '', para('12 km, 4 hours, 750 m up and down, good shoes needed', 18))],
]

color = lambda n, c: f'<a:{n}><a:srgbClr val="{c}"/></a:{n}>'
font = lambda n: f'<a:{n}><a:latin typeface="Liberation Sans"/><a:ea typeface=""/><a:cs typeface=""/></a:{n}>'
solid = '<a:solidFill><a:schemeClr val="phClr"/></a:solidFill>'
theme = XML + (
    f'<a:theme xmlns:a="{A}" name="Route"><a:themeElements><a:clrScheme name="Route">'
    + ''.join(color(*c) for c in (('dk1', '000000'), ('lt1', 'FFFFFF'), ('dk2', '3B4A54'), ('lt2', 'F4F1EA'), ('accent1', '6A8D3A'), ('accent2', '1F5F8B'), ('accent3', '6A8D3A'),
                                  ('accent4', 'C9A227'), ('accent5', '7D5A8C'), ('accent6', '3B8686'), ('hlink', '1F5F8B'), ('folHlink', '7D5A8C')))
    + f'</a:clrScheme><a:fontScheme name="Route">{font("majorFont")}{font("minorFont")}</a:fontScheme><a:fmtScheme name="Route"><a:fillStyleLst>{solid * 3}</a:fillStyleLst><a:lnStyleLst>'
    + ''.join(f'<a:ln w="{w}">{solid}</a:ln>' for w in (6350, 12700, 19050)) + f'</a:lnStyleLst><a:effectStyleLst>{"<a:effectStyle><a:effectLst/></a:effectStyle>" * 3}</a:effectStyleLst>'
    f'<a:bgFillStyleLst>{solid * 3}</a:bgFillStyleLst></a:fmtScheme></a:themeElements></a:theme>')
bg = f'<p:bg><p:bgPr>{fill("FFFFFF")}<a:effectLst/></p:bgPr></p:bg>'
master = XML + (f'<p:sldMaster {NS}>' + tree([heading(2, 'Title'), content(3, para('Text', 20))], bg=bg)
                + '<p:clrMap bg1="lt1" tx1="dk1" bg2="lt2" tx2="dk2" ' + ' '.join(f'accent{i}="accent{i}"' for i in range(1, 7)) + ' hlink="hlink" folHlink="folHlink"/>'
                '<p:sldLayoutIdLst><p:sldLayoutId id="2147483649" r:id="rId1"/></p:sldLayoutIdLst></p:sldMaster>')
clr = '<p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr>'
layout = XML + f'<p:sldLayout {NS} type="tx">' + tree([heading(2, 'Title'), content(3, para('Text', 20))], ' name="Title and text"') + clr + '</p:sldLayout>'
n = range(1, len(slides) + 1)
files = {
    'ppt/presentation.xml': XML + f'<p:presentation {NS}><p:sldMasterIdLst><p:sldMasterId id="2147483648" r:id="rId100"/></p:sldMasterIdLst><p:sldIdLst>'
    + ''.join(f'<p:sldId id="{255 + i}" r:id="rId{i}"/>' for i in n) + f'</p:sldIdLst><p:sldSz cx="{int(33.867 * CM)}" cy="{int(19.05 * CM)}"/><p:notesSz cx="6858000" cy="9144000"/></p:presentation>',
    'ppt/_rels/presentation.xml.rels': rels(('rId100', 'slideMaster', 'slideMasters/slideMaster1.xml'), ('rId101', 'theme', 'theme/theme1.xml'), *((f'rId{i}', 'slide', f'slides/slide{i}.xml') for i in n)),
    'ppt/theme/theme1.xml': theme, 'ppt/slideMasters/slideMaster1.xml': master, 'ppt/slideLayouts/slideLayout1.xml': layout,
    'ppt/slideMasters/_rels/slideMaster1.xml.rels': rels(('rId1', 'slideLayout', '../slideLayouts/slideLayout1.xml'), ('rId2', 'theme', '../theme/theme1.xml')),
    'ppt/slideLayouts/_rels/slideLayout1.xml.rels': rels(('rId1', 'slideMaster', '../slideMasters/slideMaster1.xml')),
} | {f'ppt/slides/slide{i}.xml': XML + f'<p:sld {NS}>{tree(s)}{clr}</p:sld>' for i, s in enumerate(slides, 1)} | {
    f'ppt/slides/_rels/slide{i}.xml.rels': rels(('rId1', 'slideLayout', '../slideLayouts/slideLayout1.xml')) for i in n}
pml = 'officedocument.presentationml.'
types = {'ppt/presentation.xml': pml + 'presentation.main+xml', 'ppt/slideMasters/slideMaster1.xml': pml + 'slideMaster+xml', 'ppt/slideLayouts/slideLayout1.xml': pml + 'slideLayout+xml',
         'ppt/theme/theme1.xml': 'officedocument.theme+xml'} | {f'ppt/slides/slide{i}.xml': pml + 'slide+xml' for i in n}
save(target('pptx'), ooxml('ppt/presentation.xml', 'Round trip over the Example Ridge', types, files))
