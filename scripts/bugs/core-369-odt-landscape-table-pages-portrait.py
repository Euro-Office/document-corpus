#!/usr/bin/env python3
"""Report on water levels (ODT): portrait text, a wide table on a landscape page, portrait text again."""
from odt import master, p, page, style, styles, table
from office import odf, save, target

MONTHS = 'Jan Feb Mar Apr May Jun Jul Aug Sep Oct Nov Dec'.split()
GAUGES = [('Old bridge', 142), ('Weir', 118), ('Harbour', 205), ('Mill pond', 87), ('Lower meadow', 96), ('Sluice gate', 131), ('Boathouse', 164), ('Pumping station', 110)]
SEASON = [22, 25, 31, 18, 6, -4, -12, -17, -9, 3, 12, 19]
rows = [['Gauge', *MONTHS, 'Mean']]
for i, (name, base) in enumerate(GAUGES):
    levels = [base + s + (i * 7 + m * 5) % 9 - 4 for m, s in enumerate(SEASON)]
    rows.append([name, *map(str, levels), f'{sum(levels) / 12:.0f}'])
automatic, levels = table('Levels', [4] + [1.55] * 13, rows)
body = (
    p('Title', 'Water levels of the Sample River in 2025')
    + p('Body', 'Eight gauges measure the water level between the old bridge and the pumping station. The readings are taken every morning at 7:00.',
        'The year started with high water. After the dry summer the levels were at their lowest in August. From October on they rose again in all places.',
        'The next page shows the monthly mean of every gauge in centimetres.')
    + p('ToLandscape', 'Monthly mean levels in centimetres') + levels
    + p('ToPortrait', 'Assessment')
    + p('Body', 'No gauge reached the first warning level of 280 centimetres. The harbour was closest with 236 centimetres in March.',
        'The gauge at the mill pond needs a new sensor. The replacement is planned for May 2026 and costs about 1,400 euros.',
        'Questions about the readings: Bob Example, rivers@example.org'))
automatic += style('ToLandscape', 'fo:break-before="page"', parent='Head', attrs='style:master-page-name="Landscape"') + style('ToPortrait', 'fo:break-before="page"', parent='Head', attrs='style:master-page-name="Standard"')
named = (style('Title', 'fo:margin-bottom="0.4cm"', 'fo:font-size="20pt" fo:font-weight="bold" fo:color="#1f5f8b"') + style('Head', 'fo:margin-bottom="0.2cm"', 'fo:font-size="14pt" fo:font-weight="bold" fo:color="#1f5f8b"')
         + style('Body', 'fo:margin-top="0.3cm" fo:line-height="120%"') + style('Cell', '', 'fo:font-size="10pt"'))
layouts = page('Portrait') + page('Landscape', 'fo:page-width="29.7cm" fo:page-height="21cm" style:print-orientation="landscape"')
save(target('odt'), odf('text', 'Water levels in 2025', automatic, body, styles(named, layouts, master('Standard', 'Portrait') + master('Landscape', 'Landscape'))))
