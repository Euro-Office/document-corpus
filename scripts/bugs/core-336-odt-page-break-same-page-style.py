#!/usr/bin/env python3
"""Recipe cards of a canteen (ODT): the title style names the page style, so every recipe starts on a new page."""
from odt import master, p, page, style, styles, table
from office import odf, save, target

RECIPES = [
    ('Carrot soup', 'Serves 40, 50 minutes', [('Carrots', '6 kg'), ('Onions', '1.5 kg'), ('Vegetable stock', '8 l'), ('Cream', '1 l'), ('Ginger', '120 g')],
     'Chop the onions and fry them until they are soft. Add the carrots in slices and the stock. Cook for 30 minutes and blend. Stir in the cream and the grated ginger just before serving.'),
    ('Potato salad', 'Serves 40, 90 minutes', [('Potatoes', '8 kg'), ('Cucumbers', '2 kg'), ('Mustard', '250 g'), ('Oil', '0.6 l'), ('Vinegar', '0.4 l')],
     'Boil the potatoes in their skins, peel them while they are warm and cut them into slices. Mix mustard, oil and vinegar with half a litre of hot water. '
     'Pour it over the potatoes and leave to rest for an hour. Add the cucumbers at the end.')]
automatic = body = ''
for n, (name, serves, items, text) in enumerate(RECIPES):
    auto, ingredients = table(f'Ingredients{n}', [7, 4], [('Ingredient', 'Amount')] + items)
    automatic += auto
    body += p('Recipe', name) + p('Body', serves) + ingredients + p('Body', text)
# Nothing but the page style name asks for the new page: no fo:break-before, and it is the page style already in use
named = (style('Recipe', 'fo:margin-bottom="0.2cm"', 'fo:font-size="24pt" fo:font-weight="bold" fo:color="#b5541c"', attrs='style:master-page-name="Standard"')
         + style('Body', 'fo:margin-top="0.3cm" fo:line-height="130%"') + style('Cell'))
save(target('odt'), odf('text', 'Recipe cards', automatic, body, styles(named, page('Page'), master('Standard', 'Page'))))
