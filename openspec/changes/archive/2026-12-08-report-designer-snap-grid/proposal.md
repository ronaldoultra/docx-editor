# Proposal

## Why

`report-designer-field-drag` is the first of three steps toward a ReportBuilder-like workflow. This change is step 2. In tools such as ReportBuilder, the design surface shows a grid, and a moved or dropped object lines up with it. `<docx-report-designer>` can already snap a floating box to a column grid (`DrawingColumnGrid`, from `drawing-alignment-guides`), but the grid is invisible, and the designer sets none by default. So the person cannot see where a box will line up. Step 3, which puts fields in floating text boxes, needs a visible grid to be usable.

## What Changes

- The engine can paint the column grid on each page: the column edges, and the row lines when a row pitch is set, over the margin box. The grid is page furniture: not selectable, not saved, and not in a PDF export or a print.
- One pure function gives the lines of a column grid on a page. The snap targets and the painted grid both use it, so each painted line is a snap point, and each column grid snap point is a painted line.
- The template designer facade gets `setDesignGrid(grid | null)`, in the same way as `setDesignView`.
- `<docx-report-designer>` gets a **Grid** toggle in its header, next to the **Design** / **Preview** switch, and a two-way `showGrid` input. The grid shows by default, and only in design view.
- While the grid shows, the designer snaps to that grid. The grid is the `columnGrid` of the `snap` input, or the designer default: 12 columns, a 12 pt gutter, and an 18 pt row pitch. With `snap` set to `false`, the designer shows no grid, and the toggle is disabled.
- New strings for the toggle in `en.json` and `pt-BR.json`.

**Out of scope**

- Snapping of inline content. A field marker or a list table is in the text flow, so it goes to a text position, not to a grid point. The grid helps floating boxes, images, and text block drops today, and the floating text boxes of step 3.
- Fields in floating text boxes, and free (absolute) field positions (step 3).
- A painted Word drawing grid from `settings.xml`. It stays an invisible snap grid.
- A grid in `<docx-editor>` outside the designer. The engine paint is generic, but only the designer turns it on in this change.
- A grid settings dialog. The host sets other grid values through `snap.columnGrid`.

## Capabilities

### New Capabilities

None.

### Modified Capabilities

- `drawing-snap-alignment`: the column grid can be painted when a host shows it, and the painted lines are the same as its snap points.
- `report-template-designer`: the designer facade shows and hides the column grid of the current surface.
- `angular-report-designer`: the **Grid** toggle, its default, its values, and its link with snapping.

## Impact

- `packages/core/src/layout/snap-targets.ts`: the column grid lines move into a shared pure function.
- `packages/core/src/output/`: a new painter for the column grid, called from the page paint.
- `packages/core/src/editor/`: the surface paint option, and `setDesignGrid` on the template designer facade.
- `packages/angular/src/lib/report-designer/`: the toggle, the `showGrid` input, and the effective `snap` input of the inner editor.
- `packages/core/src/i18n/en.json` and `pt-BR.json`.
- `docs/guides/report-templates.mdx`.
