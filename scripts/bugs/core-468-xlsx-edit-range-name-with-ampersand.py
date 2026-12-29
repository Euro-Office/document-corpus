#!/usr/bin/env python3
"""Agenda with questions and answers (XLSX): protected sheet without a password, the cell range that can be edited is named "Q&A"."""
from office import save, target
from xlsx import CELL, HEAD, PAGE, TITLE, VIEW, cols, line, put, sheet_data, style_part, workbook

ITEMS = [('17:00', 'Welcome', 'Alice Example'), ('17:10', 'Report of the treasurer', 'Bob Example'), ('17:30', 'Plans for the summer fair', 'Carol Example'), ('18:00', 'Election of the board', 'Dan Example'), ('18:30', 'Questions and answers', 'all')]
put('A1', 'Annual meeting, 21 April 2026', TITLE)
put('A2', 'Garden club, community hall Sampletown. Questions can be added below, the rest of the sheet is protected.')
line(4, ['Time', 'Item', 'Speaker'], HEAD)
for n, item in enumerate(ITEMS, 5):
    line(n, item, CELL)
line(11, ['No.', 'Question', 'Asked by'], HEAD)
for n, item in enumerate([(1, 'When does the new tool shed open?', 'Erin Example'), (2, 'Can we share the cost of the water tank?', 'Frank Example'), (3, None, None), (4, None, None), (5, None, None)], 12):
    line(n, item, CELL)
ranges = '<sheetProtection sheet="1" objects="1" scenarios="1"/><protectedRanges><protectedRange sqref="B12:C16" name="Q&amp;A"/></protectedRanges>'
save(target('xlsx'), workbook('Annual meeting', {'Agenda': VIEW + cols(10, 44, 20) + sheet_data() + ranges + PAGE}, style_part('4E6E1E')))
