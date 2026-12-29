#!/usr/bin/env python3
"""Cleaning plan (XLSX): a wide table on an A4 landscape page."""
from office import save, target
from xlsx import CELL, HEAD, MARGINS, TITLE, VIEW, cols, line, put, sheet_data, style_part, workbook

TASKS = [('Entrance hall', 'daily', 'daily', 'daily', 'daily', 'daily'), ('Staircase', 'daily', 'no', 'daily', 'no', 'daily'), ('Offices, first floor', 'no', 'yes', 'no', 'yes', 'no'),
         ('Offices, second floor', 'yes', 'no', 'yes', 'no', 'yes'), ('Meeting rooms', 'yes', 'yes', 'yes', 'yes', 'yes'), ('Kitchen', 'daily', 'daily', 'daily', 'daily', 'daily'),
         ('Windows', 'no', 'no', 'first week', 'no', 'no'), ('Cellar', 'no', 'no', 'no', 'no', 'last week')]
put('A1', 'Cleaning plan, office building Example Road 7', TITLE)
put('A2', 'Valid from 1 February 2026. Print on A4 landscape and hang up next to the entrance.')
line(4, ['Area', 'Monday', 'Tuesday', 'Wednesday', 'Thursday', 'Friday'], HEAD)
for r, task in enumerate(TASKS, 5):
    line(r, task, CELL)
sheet = VIEW + cols(26, 17, 17, 17, 17, 17) + sheet_data() + MARGINS + '<pageSetup paperSize="9" orientation="landscape"/>'
save(target('xlsx'), workbook('Cleaning plan', {'Cleaning plan': sheet}, style_part('27506B')))
