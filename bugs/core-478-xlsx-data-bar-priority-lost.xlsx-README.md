# Data bars get priority -1 in XLSB (XLSX)

Fixed in https://github.com/Euro-Office/core/pull/478

Ticket sales of a small theatre. Two conditional formats share the last column: red numbers for sold out evenings come first, data bars second.

## Steps

1. Convert the file to XLSB
2. Convert the result to the format of the editor and then to XLSX, which is what opening and saving does
3. Look at the priorities of the rules in `xl/worksheets/sheet1.xml`

- Expected: the rule for sold out evenings has priority 1, the data bars have priority 2
- Actual: the data bars have priority -1, so they now come before the other rule. The page looks the same, because the two rules do not change the same thing. A direct conversion from XLSB to XLSX writes the -1 as well, in the `x14` part of the data bars. The editor itself was not checked

## Versions

- Reproduced with 9.3.1-beta.1 (conversion to XLSB, to the editor format and to XLSX)
- Correct with the development build of 2026-12-27. The fix is on main and not in a 9.3 release

## How the file was made

Written by `scripts/bugs/core-478-xlsx-data-bar-priority-lost.py` (AI-assisted, Python standard library only, same bytes on every run). All names, addresses and data are made up.
