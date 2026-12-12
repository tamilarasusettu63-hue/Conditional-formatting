# Conditional Formatting: Stock Monitor

## What I did
I built a stock monitor for 60 sample grocery and household items and used
conditional formatting so the problems stand out without reading every row.
Each of the 12 rules answers one question: which items to order first, what
has expired or is about to, which SKU was entered twice, which items have the
most money tied up, and so on. I used formula rules, data bars, a colour
scale, an icon set, a Top 5 rule and a text-contains rule. A Summary sheet
counts the problems with COUNTIF, COUNTIFS and SUMIFS and colours the counts
that need action. A Rules sheet lists every rule, the formula behind it, and
a live count of the rows it affects. That count is compared with a separate
calculation in Python, and all 12 match. The file is
`conditional_formatting.xlsx` and it opens in Excel and Google Sheets.

## Files
- `conditional_formatting.xlsx` - Inventory, Summary and Rules sheets
- `build_workbook.py`           - script that created the workbook and the sample data
- `screenshots/`                - pictures of the three sheets

## How to use it
1. Open the workbook. On the Inventory sheet, change a yellow cell (As-of date, Expiry warning days, or Critical level) and watch the colours change.
2. Read the Rules sheet to see the formula behind each colour.
3. Try the six tasks at the bottom of the Rules sheet.
4. Google Sheets: data bars and icon sets are Excel features and may not show after upload. Formula rules and colour scales normally carry over, so check after uploading.

## What it shows (sample data, not real stock)
- 6 items are Critical and 14 more are at the reorder level.
- 2 items have already expired and 7 more expire within 14 days.
- 2 rows share the same SKU, which is a data-entry error the orange rule caught.
- 3 items have no supplier listed.
- Pantry holds about 35% of the total stock value.

## What I learned
- A rule is a formula written for the first cell. Excel then applies it to
  the rest. The `$` matters: `$L8` locks the column and lets the row move, so
  every row checks its own Status.
- Rule order matters. For expiry dates, the red "expired" rule has Stop if true,
  so an expired item is not also coloured amber.
- Blanks need care. An empty expiry date could look like the year 1900, so the
  rules check for a blank first. Items with zero weekly sales show a blank
  weeks-of-cover cell, and the colour scale skips it.
- Less is more. I gave each rule one job and one colour meaning. Too many
  colours make a sheet harder to read, not easier.
- Colours should come from the data, not from me. When I changed the As-of
  date, the expired and expiring items changed by themselves.
- Formatting can hide problems too. A colour tells me where to look, but it
  does not replace checking the number, so the Summary sheet counts the same
  things in plain numbers.
- Checking my work was worth it. Counting each rule's rows separately and
  comparing them to Python showed the rules and the formulas agree.
