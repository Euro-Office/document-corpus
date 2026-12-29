#!/usr/bin/env python3
"""Plant price list (XLSX) of about three pages, without fit to page."""
from office import save, target
from xlsx import CELL, HEAD, NUM, PAGE, TITLE, VIEW, cols, line, put, sheet_data, style_part, workbook

GROUPS = {'Herbs': 'Basil Borage Chervil Chives Coriander Dill Fennel Hyssop Lavender Lovage Marjoram Mint Oregano Parsley Rosemary Sage Savory Sorrel Tarragon Thyme',
          'Vegetables': 'Artichoke Aubergine Beetroot Broccoli Cabbage Carrot Cauliflower Celeriac Chard Courgette Cucumber Kale Kohlrabi Leek Lettuce Onion Pepper Pumpkin Radish Spinach Tomato Turnip',
          'Flowers': 'Aster Begonia Bellflower Calendula Carnation Columbine Cornflower Cosmos Dahlia Daisy Foxglove Geranium Hollyhock Iris Larkspur Lupin Nasturtium Pansy Peony Petunia Phlox Poppy Primrose Snapdragon Sunflower Verbena Zinnia',
          'Shrubs': 'Barberry Blackcurrant Boxwood Butterfly-bush Elder Forsythia Gooseberry Hazel Hydrangea Jasmine Juniper Lilac Quince Raspberry Redcurrant Rose Spirea Viburnum Weigela Witch-hazel'}
put('A1', 'Plant price list, spring 2026', TITLE)
line(3, ['Group', 'Plant', 'Pot size', 'Price', 'Price from 10'], HEAD)
r = 3
for group, names in GROUPS.items():
    for n, name in enumerate(names.split()):
        r += 1
        price = 2.4 + 0.35 * (n % 7) + 4.5 * (group == 'Shrubs')
        line(r, [group, name.replace('-', ' '), ('9 cm', '11 cm', '2 l')[n % 3], price, round(price * 0.9, 2)], [CELL, CELL, CELL, NUM, NUM])
put(f'A{r + 2}', 'Prices in euros. Orders: plants@example.org')
sheet = VIEW + cols(16, 24, 12, 13, 15) + sheet_data() + PAGE
save(target('xlsx'), workbook('Plant price list', {'Prices': sheet}, style_part('5B7F3A')))
