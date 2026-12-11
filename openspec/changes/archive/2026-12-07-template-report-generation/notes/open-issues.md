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

## Report benchmark misses the 10-second target (task 4.2)

The design sets a target: a 5,000-row product report fills and exports in under 10 seconds. `notes/performance.md` records the benchmark of tasks 4.1 and 4.2. After the fixes of task 4.2, a report of 5,000 sales with 3 products each (365 pages) takes 53.84 seconds to fill and 95.48 seconds to export as PDF, on the main thread in Node.js.

The benchmark data is larger than the target: 5,000 sales and 15,000 product rows, not 5,000 rows.

Two gaps remain:

- **Fill.** Fill sends one tree op for each value, each list, and each removed marker: about 100,000 ops for this report. Each op validates, patches the part index, and records its change, and this costs about 0.5 ms for each op. Marker cleanup is about 45% of the fill time. To meet the target, fill must change many nodes in one op: for example, one op that removes all markers of a story, and list copies that are filled before they go into the tree.
- **PDF.** Export costs about 0.26 seconds for each page, and it grows linearly. The profile shows layout (`freezePublishedValue` in `semantic-layout-publication.ts`, table cell layout) and paint. PDF export alone misses the target for a report of this size.
