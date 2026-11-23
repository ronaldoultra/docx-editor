# Design

## Context

See `proposal.md` for the motivation. This change must not touch `packages/core`. The public engine API already gives every piece the feature needs:

- `editor.exec({ type: 'paste', text, html })` routes `html` through the same fidelity order as a paste event: an embedded fragment, then the bounded external-HTML projection, then `text`. It lands in one commit, so one undo removes it. Outside the body story, the rich lane is closed and the plain lane inserts `text`.
- `editor.positionAtPoint(clientX, clientY)` maps a screen point to an `EditorPointPosition`, or `null` outside the active story.
- `editor.exec({ type: 'setSelection', range: { anchor, head } })` places the caret. `packages/angular/src/lib/content.component.ts` already uses this pair for dropped pictures.

The Angular CDK drag-drop moves items with pointer events, not with native HTML5 drag events. The engine's `dragOver` and `drop` events and its drop marker therefore never fire for a CDK drag.

## Goals / Non-Goals

**Goals:**

- Two small, framework-light functions in `@docx-editor.dev/angular` that any host UI can call.
- A working "Blocos" panel in `examples/angular` with two fixed Portuguese snippets, click insertion, and CDK drag insertion.

**Non-Goals:**

- Creating, saving, editing, deleting, or persisting snippets.
- A packaged snippet panel component in the library.
- A live drop marker during a CDK drag.
- Formatted insertion into headers, footers, or text boxes. This needs an engine change.
- Import of Word building blocks from a `.dotx` glossary.

## Decisions

### Library: two functions and a type, no component

`packages/angular/src/lib/snippets/snippet-insert.ts` exports:

```ts
export interface DocxSnippet {
  readonly id: string;
  readonly name: string;
  readonly html: string;
  readonly text: string;
}
export function insertDocxSnippet(editor: DocxEditorInstance, snippet: DocxSnippet): boolean;
export function insertDocxSnippetAtPoint(
  editor: DocxEditorInstance,
  snippet: DocxSnippet,
  clientX: number,
  clientY: number
): boolean;
```

- `insertDocxSnippet` calls `paste` with `snippet.html` and `snippet.text`, then `editor.focus()`. It returns `true` only when the result is `ok` and `changed` is not `false`.
- `insertDocxSnippetAtPoint` calls `positionAtPoint`. A `null` position returns `false` with no change. Otherwise it calls `setSelection` with a collapsed range and then `insertDocxSnippet`.
- Both functions return `false` and change nothing when the snapshot mode is viewing.
- Both tag `@public` in TSDoc and export from `public-api.ts`.

Why no packaged component: a panel has visible labels. Library labels must come from `packages/core/src/i18n/en.json`, and this change must not touch `core`. The example owns the panel and its Portuguese labels.

Alternative considered: a `docxSnippetDrag` directive with a custom MIME type and handlers on `editor.on('dragOver' | 'drop')`. That approach gets the engine drop marker, but it uses native drag, not the CDK the user asked for. Rejected.

### Example: CDK panel

`examples/angular/src/app/snippets/` holds:

- `snippets.ts`: the two fixed snippets, "Cláusula de confidencialidade" and "Bloco de assinatura", as simple HTML (`<p><strong>…</strong></p><p>…</p>`) plus the plain text.
- `snippets-panel.component.ts`: a standalone component with a `cdkDropList` (`cdkDropListSortingDisabled`) and one `cdkDrag` item for each snippet, with a `cdkDragPreview` that shows the snippet name.
  - `(click)` calls `insertDocxSnippet`.
  - `(cdkDragEnded)` reads `event.dropPoint` and calls `insertDocxSnippetAtPoint`. The CDK returns the item to the list on its own.
  - A text field filters the list by name.

The example adds `@angular/cdk` `~20.3.0`, the same minor as `@angular/core`. The text stays in the example, never in the i18n catalogs.

### Click versus drag

The CDK does not emit `click` after a drag that moved past its threshold, so a drag does not also insert at the caret. The spec test checks this.

## Risks / Trade-offs

- [No drop marker during the drag] → The CDK preview shows the snippet name. Moving the caret on `cdkDragMoved` would show the target but change the selection even when the user cancels. Deferred.
- [The engine's paste lane changes] → The functions depend only on public, snapshotted API (`paste`, `setSelection`, `positionAtPoint`). `bun run api:check` catches a contract change.
- [The drop point is over a header, a footer, or a text box] → `positionAtPoint` answers only for the active story, so the snippet lands only where the user can edit, and outside the body it lands as plain text, as the spec states.
- [Snippet HTML is host data, possibly from a server] → It goes through the bounded paste sanitizer. The panel renders only `name` with text interpolation, never the HTML.
