#!/usr/bin/env python3
"""Meeting minutes (XLSX): rows with a row format and wrapped text, their height is automatic."""
from office import save, target
from xlsx import HEAD, PAGE, TITLE, VIEW, cols, line, put, sheet_data, style_part, workbook, xf

TOPICS = [('Roof repair', 'The offer of the roofer has arrived. Work starts in the second week of April and takes about ten days. The scaffold is put up two days before.', 'Bob Sample'),
          ('Bicycle cellar', 'Twelve bicycles have no name tag. A note goes up in the hall, tagged bicycles stay, all others are stored until the end of June.', 'Carla Placeholder'),
          ('Summer party', 'Saturday, 20 June, from 15:00 in the yard. Tables and benches are borrowed, everyone brings something to eat.', 'Deniz Example'),
          ('Heating', 'The readings are taken on 3 March between 9:00 and 12:00. Please make sure that all radiators can be reached.', 'Alice Example')]
put('A1', 'Minutes of the house meeting', TITLE)
put('A2', '12 January 2026, 19:00, community room. Present: 14 people.')
line(4, ['Topic', 'Decision', 'Who'], HEAD)
attrs = {}
for r, topic in enumerate(TOPICS, 5):
    line(r, topic, 6)
    # The row has a format of its own (customFormat) and a stored height, but the height was not set by hand (no customHeight)
    attrs[r] = ' s="6" customFormat="1" ht="38.25"'
sheet = VIEW + cols(18, 50, 20) + sheet_data(attrs) + PAGE
save(target('xlsx'), workbook('Minutes', {'Minutes': sheet}, style_part('5A2E7A', [xf(0, 0, 0, 1, '<alignment vertical="top" wrapText="1"/>')])))
