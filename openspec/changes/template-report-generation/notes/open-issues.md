# Open issues

This file records gaps that the tasks of this change found and did not fix.

## Exact row height at a page break (task 3.9)

`template-fill-pagination.test.ts` fills `template-sales-by-date.docx` with 12 dates of 9 sales each and lays the result out with the export session and a fixed measurer. The report runs over 6 pages.

These rules hold:

- The column header row (`w:tblHeader`) repeats at the top of each page.
- A date row (`w:cantSplit`, with `w:keepNext` on its paragraphs) never ends a page without its first sale row.
- A sale row with `w:trHeight w:val="284" w:hRule="exact"` is 14.2 points high, however long its text is.

One gap remains. When a sale row is the last row of a page, its laid-out height is 14.7 points, not 14.2 points. The extra 0.5 points equal the width of the bottom table border. The layout appears to add the closing border of the split table to the height of the last row.

In Word, an `exact` row keeps its height at a page break. To fix this, the layout must draw the closing border of a split table without changing the height of an `exact` row. When the fix lands, change the test to expect 14.2 points for every `exact` row.
