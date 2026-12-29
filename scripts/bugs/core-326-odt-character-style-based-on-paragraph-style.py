#!/usr/bin/env python3
"""Plant care sheet (ODT) with a character style for plant names that has no parent style."""
from odt import master, p, page, style, styles, table
from office import odf, save, target

PLANTS = [('Monstera deliciosa', 'once a week', 'bright, no direct sun'), ('Ficus elastica', 'every ten days', 'bright'), ('Sansevieria trifasciata', 'every three weeks', 'any place'),
          ('Spathiphyllum wallisii', 'twice a week', 'half shade'), ('Chlorophytum comosum', 'once a week', 'bright')]


def plant(name):
    return f'<text:span text:style-name="Plant_20_name">{name}</text:span>'


automatic, care = table('Care', [6, 4.5, 5.5], [('Plant', 'Water', 'Light')] + [(plant(n), w, l) for n, w, l in PLANTS])
body = (
    p('Title', 'Plants in the office') + p('Body', 'This sheet hangs next to the watering cans. The person on kitchen duty also looks after the plants.') + care
    + p('Body', f'{plant("Monstera deliciosa")} and {plant("Ficus elastica")} like to have the dust wiped off their leaves once a month.',
        f'Do not water {plant("Sansevieria trifasciata")} from above. Water between the leaves makes them rot.',
        f'{plant("Spathiphyllum wallisii")} lets its leaves hang when it is thirsty. It recovers within an hour after watering.',
        'Fertiliser is in the cupboard under the sink. Use half a cap for a full can, from April to September only.'))
# The character style is the point of this file: no style:parent-style-name
named = (style('Title', 'fo:margin-bottom="0.3cm"', 'fo:font-size="22pt" fo:font-weight="bold" fo:color="#2d6a4f"') + style('Body', 'fo:margin-top="0.3cm" fo:line-height="120%"') + style('Cell')
         + '<style:style style:name="Plant_20_name" style:display-name="Plant name" style:family="text"><style:text-properties fo:font-style="italic" fo:color="#2d6a4f"/></style:style>')
save(target('odt'), odf('text', 'Plants in the office', automatic, body, styles(named, page('Page'), master('Standard', 'Page'))))
