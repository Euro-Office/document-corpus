#!/usr/bin/env python3
"""Club accounts (XLSX): two sheets, each with a page header and footer of its own."""
from office import save, target
from xlsx import CELL, HEAD, NUM, PAGE, SUM, TITLE, VIEW, cells, cols, line, put, sheet_data, style_part, workbook

BOOKINGS = {'Income': [('5 January', 'Membership fees, first quarter', 1840), ('17 January', 'Hall rented to the chess group', 120), ('2 February', 'Donation, spring concert', 350), ('21 February', 'Sale of old instruments', 415.5), ('9 March', 'Ticket sales, spring concert', 1268)],
            'Expenses': [('8 January', 'Sheet music', 186.4), ('20 January', 'Hall, rent January to March', 900), ('11 February', 'Repair of the piano', 275), ('26 February', 'Posters and tickets', 142.8), ('10 March', 'Fee for the soloist', 450)]}
sheets = {}
for name, rows in BOOKINGS.items():
    cells.clear()
    put('A1', f'{name}, January to March 2026', TITLE)
    line(3, ['Date', 'Booking', 'Amount'], HEAD)
    for r, row in enumerate(rows, 4):
        line(r, row, [CELL, CELL, NUM])
    line(9, ['Total', None], SUM)
    put('C9', sum(row[2] for row in rows), SUM, 'SUM(C4:C8)')
    sheets[name] = VIEW + cols(16, 40, 14) + sheet_data() + PAGE + (
        '<headerFooter><oddHeader>&amp;LSampletown Choir&amp;RAccounts 2026</oddHeader><oddFooter>&amp;L&amp;A&amp;RPage &amp;P</oddFooter></headerFooter>')
save(target('xlsx'), workbook('Accounts of a choir', sheets, style_part('6B3E5E')))
