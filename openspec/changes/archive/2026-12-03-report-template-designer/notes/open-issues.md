# Open issues

This file records gaps that the tasks of this change found and did not fix.

## Live validation is slow on a large template (task 3.7)

**Closed** by task 1.6 of `report-designer-priorities`: validation after an edit takes 38.9 ms (median) on the 300-page template, and 17.9 ms on the 15-page one. See `notes/performance.md` of that change.

Design D5 runs live validation on the main thread and sets a limit: if a 300-page template takes more than 50 ms to validate, revisit the worker path. `notes/performance.md` records the benchmark. On a 300-page template, `validateOpenTemplate` takes 549.7 ms (median) after each edit, and `templateMarkers` takes 126.2 ms. A 15-page template already takes 66.1 ms.

The debounce of 500 ms keeps validation out of the typing, but each run blocks the main thread for about half a second on a large template. The outline refresh also blocks the main thread after each change.

Two ways to fix it, which can be combined:

- **Make validation cheaper on the main thread.** The list prototype walk (332 ms) reads the same content again for each level of list nesting. It can walk each node once and attribute a found element to every enclosing list. `templateFonts` (233 ms) can be cached for each part revision, or skipped by the designer, which does not show fonts. The marker walk and the outline can reuse the work of parts that did not change, because the store keeps unchanged parts by identity.
- **The worker path of design D5.** Validate in the report worker. The worker needs the package on each change, so it needs either the serialized bytes or a transfer of only the changed parts.

The first way keeps the design and removes about 85% of the measured cost. Measure again after it, before the worker path is built.

The benchmark template also passes the marker cap (`MAX_TEMPLATE_MARKERS`, 10,000), because a filled report repeats every list item. A real design template holds far fewer markers, so this is not a gap of the designer.
