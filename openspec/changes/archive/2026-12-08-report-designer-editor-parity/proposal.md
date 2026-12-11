# Proposal

## Why

`<docx-report-designer>` composes its own editor from the parts of `docxEditorRoot`. So it has only the parts that someone copied by hand: the menu bar, the toolbar, the viewport, and the context menu. It does not have the header and footer chrome, the notes chrome, the rulers, the packaged popups (content control, hyperlink, equation), the navigation pane, the page number, the loading overlay, the font notice, or the open failure dialog. It also does not take most `<docx-editor>` inputs, such as `fonts`, `zoom`, `locale`, and `author`. Each new feature of `<docx-editor>` makes the gap larger.

The designer must give the same editing features as the text editor. The gap blocks the system fields of `report-designer-priorities`, because a page field goes in a header or a footer, and the designer has no header and footer chrome.

## What Changes

- `<docx-report-designer>` renders `<docx-editor>` for design view, in place of its own composition. Every feature of `<docx-editor>` is then in the designer: the context menu, table editing, header and footer chrome, notes chrome, rulers, popups, dialogs, navigation, page number, loading, font notice, and open failure.
- `<docx-editor>` gets two public workspace slots: `ng-template[docxWorkspaceStart]` and `ng-template[docxWorkspaceEnd]`. A host puts its own panes before and after the pages. The designer puts the **Fields** pane at the start, and the **Structure** pane, the marker inspector, and the **Problems** pane at the end.
- The designer forwards the `<docx-editor>` inputs and outputs that apply to a template. For example: `fonts`, `fontShaping`, `zoom`, `zoomMode`, `locale`, `author`, `modules`, `imageDecodePort`, `popups`, `contextMenu`, `navigation`, `rulers`, and `title`. A spec fails when `<docx-editor>` gets a new input that the designer does not forward and does not list as excluded.
- Preview shows the filled report in a second `<docx-editor>`, read-only. The design editor stays mounted and hidden, so its caret and undo history stay.
- The **Design** / **Preview** switch stays in the designer's own mode bar, above the editor.

No breaking change to public inputs, outputs, or methods. The internal DOM of the designer changes, so `data-testid` values inside it can change.

## Capabilities

### New Capabilities

None.

### Modified Capabilities

- `angular-report-designer`: the designer gives every editing feature of `<docx-editor>`, forwards its inputs, and keeps the parity by a test. The preview uses a second read-only editor.
- `angular-adapter-chrome`: `<docx-editor>` accepts host panes before and after the pages through two workspace slots.

## Impact

- `packages/angular/src/lib/report-designer/report-designer.component.ts`, `report-designer.styles.ts`, `report-designer-preview.ts`, and their specs.
- `packages/angular/src/lib/docx-editor.component.ts` and a new slot directive file. The component has 977 lines, so the change must extract code to stay under the 1000-line cap.
- `packages/angular/src/public-api.ts`: the two new slot directives.
- `docs/guides/` for the Angular adapter and the report designer.
- `examples/angular` report designer page: check that it still works.
- No change in `core`. No new dependencies.
