#!/usr/bin/env python3
"""Bicycle repair course (PPTX): bar and badge of the slide master have the same shape ids as the placeholders of the layout."""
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
    return sp(i, 'Title', 2.5, 1.7, 28.8, 2, '', para(text, 32, '1F4E5F', 1), '<p:ph type="title"/>')


def content(i, paras):
    return sp(i, 'Content', 2.5, 4.8, 28.8, 11.5, '', paras, '<p:ph type="body" idx="1"/>')


def slide(title, *lines):
    return [heading(2, title), content(3, ''.join(para(t, 22, props='<a:buChar char="\u2022"/>', indent=0.9) for t in lines))]


slides = [
    slide('Repair your own bicycle', 'Course of the Sampletown Repair Cafe', 'Four Saturdays, 10:00 to 12:30', 'Bring your bicycle, we have the tools'),
    slide('Day one: flat tyre', 'Take off the wheel and the tyre', 'Find the hole with water, dry it and mark it', 'Roughen, glue, wait five minutes, press the patch on', 'Check the tyre for glass before you put it back'),
    slide('Day two: brakes', 'Pads must touch the rim, never the tyre', 'Replace pads that are worn down to the line', 'Lever at one third of its way: the brake must hold'),
]

color = lambda n, c: f'<a:{n}><a:srgbClr val="{c}"/></a:{n}>'
font = lambda n: f'<a:{n}><a:latin typeface="Liberation Sans"/><a:ea typeface=""/><a:cs typeface=""/></a:{n}>'
solid = '<a:solidFill><a:schemeClr val="phClr"/></a:solidFill>'
theme = XML + (
    f'<a:theme xmlns:a="{A}" name="Workshop"><a:themeElements><a:clrScheme name="Workshop">'
    + ''.join(color(*c) for c in (('dk1', '000000'), ('lt1', 'FFFFFF'), ('dk2', '1F4E5F'), ('lt2', 'F4F1EA'), ('accent1', '2A7F8E'), ('accent2', '1F5F8B'), ('accent3', '6A8D3A'),
                                  ('accent4', 'C9A227'), ('accent5', '7D5A8C'), ('accent6', '3B8686'), ('hlink', '1F5F8B'), ('folHlink', '7D5A8C')))
    + f'</a:clrScheme><a:fontScheme name="Workshop">{font("majorFont")}{font("minorFont")}</a:fontScheme><a:fmtScheme name="Workshop"><a:fillStyleLst>{solid * 3}</a:fillStyleLst><a:lnStyleLst>'
    + ''.join(f'<a:ln w="{w}">{solid}</a:ln>' for w in (6350, 12700, 19050)) + f'</a:lnStyleLst><a:effectStyleLst>{"<a:effectStyle><a:effectLst/></a:effectStyle>" * 3}</a:effectStyleLst>'
    f'<a:bgFillStyleLst>{solid * 3}</a:bgFillStyleLst></a:fmtScheme></a:themeElements></a:theme>')
bg = f'<p:bg><p:bgPr>{fill("FFFFFF")}<a:effectLst/></p:bgPr></p:bg>'
master = XML + (f'<p:sldMaster {NS}>' + tree([
    sp(2, 'Bar', 0, 0, 33.867, 0.8, fill('2A7F8E')), sp(3, 'Badge', 27.3, 16.9, 4, 1.2, fill('2A7F8E'), para('Repair Cafe', 14, 'FFFFFF', 1, align='ctr'))], bg=bg)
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
save(target('pptx'), ooxml('ppt/presentation.xml', 'Bicycle repair course', types, files))
