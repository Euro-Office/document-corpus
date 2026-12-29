#!/usr/bin/env python3
"""Report on tree damage (RTF): a floating photo is cropped on its left and right side by different amounts."""
from office import png, target

W, H = 320, 200  # pixels of the whole photo


def photo(x, y):
    """Park with a grey wall on the left (cropped away), a tree in the middle and a red shed on the right (cropped a little)"""
    if x < 96:
        return (150, 150, 155) if (y // 12 + x // 24) % 2 else (166, 166, 170)
    if x >= 288:
        return (178, 58, 44)
    if (x - 190) ** 2 + (y - 75) ** 2 < 48 ** 2:
        return 46, 112, 58
    if 182 <= x < 198 and 100 < y < 165:
        return 112, 78, 48
    return (196, 222, 240) if y < 150 else (124, 172, 92)


def sp(name, value):
    return r'{\sp{\sn %s}{\sv %s}}' % (name, value)


# Shown part: 30 % cut off on the left, 5 % on the right (fractions of 65536)
LEFT, RIGHT = 19661, 3277
width, height = int(W * 0.65 * 20), H * 20
left, top = 9298 - width, 0
data = png(W, H, photo).hex()
pict = r'{\pict\pngblip\picw%d\pich%d\picwgoal%d\pichgoal%d ' % (W * 26, H * 26, W * 15, H * 15) + '\n' + '\n'.join(data[i:i + 128] for i in range(0, len(data), 128)) + '}'
shape = (r'{\shp{\*\shpinst\shpleft%d\shptop%d\shpright%d\shpbottom%d\shpfhdr0\shpbxcolumn\shpbypara\shpwr2\shpwrk0\shpfblwtxt0\shpz0\shplid1026' % (left, top, left + width, top + height)
         + sp('shapeType', 75) + sp('fFlipH', 0) + sp('fFlipV', 0) + sp('cropFromLeft', LEFT) + sp('cropFromRight', RIGHT)
         + r'{\sp{\sn pib}{\sv ' + pict + '}}' + sp('fLine', 0) + sp('wzDescription', 'Lime tree next to the play area') + '}}')

head = r'\pard\sb280\sa100\keepn\cf2\b\fs26 %s\b0\cf1\fs22\par'
body = [
    r'\pard\sa60\cf2\b\fs36 Tree inspection after the storm\b0\cf1\fs22\par',
    r'\pard\sa160 Sampletown parks office, 15 January 2026\par',
    r'\pard\sa120 ' + shape + r'Tree 17 stands next to the play area. The storm of 12 January broke two branches of the crown. The trunk shows no cracks.\par',
    r'\pard\sa120 The tree can stay. The broken branches hang over the path and must be cut before the weekend.\par',
    r'\pard\sa120 The photo shows the tree from the south. The wall on the left of the photo is cropped away, of the shed on the right only a strip is left.\par',
    head % 'Next steps',
    r'\pard\sa80 1. Close the path until the branches are cut\par',
    r'\pard\sa80 2. Cut both branches, Friday 16 January\par',
    r'\pard\sa80 3. Second inspection in April, when the leaves are out\par',
    r'\pard\sb200\sa120 Questions: trees@example.org\par',
]
rtf = '\n'.join([
    r'{\rtf1\ansi\ansicpg1252\deff0\deflang2057{\fonttbl{\f0\fswiss\fcharset0 Liberation Sans;}}',
    r'{\colortbl;\red0\green0\blue0;\red46\green94\blue58;}',
    r'{\info{\title Tree inspection}{\author Alice Example}{\creatim\yr2026\mo1\dy15\hr9\min0}}',
    r'\paperw11906\paperh16838\margl1304\margr1304\margt1134\margb1134\f0\fs22', *body, '}', ''])
target('rtf').write_bytes(rtf.encode('ascii'))
print(target('rtf'))
