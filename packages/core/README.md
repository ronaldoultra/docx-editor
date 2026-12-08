# @docx-editor.dev/core

Use this engine to read, edit, render, and save DOCX files. The engine stores document content in a canonical tree. It has no framework dependency.

Install this package alongside an adapter, such as the Angular adapter. Adapters require it as a peer dependency. You can also use its public contracts to build your own adapter.

```bash
npm install @docx-editor.dev/core
```

Node.js requires `^20.16.0 || >=22.3.0`.

## Features

- Read and save DOCX files.
- Lay out and render document pages. Charts, DrawingML diagrams saved without their drawing, shape effects, and VML text paths need a drawing module, which this package does not include.
- Build an editor with shared commands and controls.
- Configure fonts for text measurement.

## Entry points

Import editor creation, font helpers, and contract types from the package root:

```ts
import { createDocxEditor, loadFonts, DEFAULT_FONT } from '@docx-editor.dev/core';
import type { Editor, EditorSnapshot } from '@docx-editor.dev/core';
```

`DEFAULT_FONT` provides the default font configuration: Calibri at 11 points. `WORD_DEFAULT_FONT` is its deprecated alias. Document formatting and document-default rules determine the text size used for layout. Missing defaults and explicitly empty defaults can produce different results.

The root exports editor creation, contracts, font helpers, control definitions, and document types. Use subpaths to access storage, layout, and rendering.

| Subpath | Exports |
| --- | --- |
| `.` | Create an editor, the contract, fonts, the chrome registry, the document model. |
| `./editor` | Everything the root re-exports, plus the paginated surface and ruler geometry. |
| `./contracts/editor` | `Editor`, `EditorCommand`, `EditorQuery`, `EditorSnapshot`, `PageSetup`. |
| `./contracts/document` | The document-level edit and query vocabulary. |
| `./contracts/interaction` | Semantic addressing (`SemanticTarget`) and the `InteractionOutcome` an attempt answers with. |
| `./contracts/types` | Document model types. |
| `./contracts/modules` | `EditorModule` — the shape of a capability module. |
| `./store` | The canonical tree and its transactional store. |
| `./layout` | The DOM-free layout pass. |
| `./output` | Paint layouts and selection overlays into the DOM. |
| `./automation` | The transport-neutral host port for document automation. |
| `./collaboration` | Provider-neutral collaboration session contracts. |
| `./collaboration/replication` | Replication helpers for collaboration providers. |
| `./styles/editor.css` | The one editor stylesheet, shared by packaged and custom chrome. |

## Snap and place floating boxes

The `snapDrawingBox` query moves a floating box to the nearest snap target on its page. Targets are text lines, other floating boxes, the page and margin edges, the page center, and column edges. The query can also snap to the Word drawing grid from `settings.xml` and to a column grid that you set. The engine does not write the grids to the file. It paints a column grid only when the template designer shows it with `setDesignGrid`, and then the painted lines are the snap points of that grid.

All positions are in points from the top-left corner of the page. To snap a box that moves on the first page, pass the box, its drawing id, and the snap options:

```ts
const { box, guides } = editor.query({
  type: 'snapDrawingBox',
  pageIndex: 0,
  box: { leftPt: 75, topPt: 202, widthPt: 120, heightPt: 60 },
  excludeDrawingNodeId: drawingNodeId,
  options: {
    lines: true,
    objects: true,
    page: true,
    drawingGrid: true,
    columnGrid: { columns: 12, gutterPt: 12 },
    thresholdPt: 4,
    bypass: altKeyHeld,
  },
});
```

Each axis snaps on its own, and the box keeps its size. The result has one guide for each axis that snapped. Each guide gives its axis, its position, its span, and the kind of target. Draw the guides to show the user why the box moved. With `bypass`, the box does not move and the result has no guides.

The `textBoxPlacement` query gives the box that `insertTextBox` with `at` makes at a client point. It returns `null` where the insert refuses. It does not change the document or the selection. To plan a drop and then insert the box at the snapped place, use the margin origin that the query returns:

```ts
const at = { clientX: event.clientX, clientY: event.clientY };
const planned = editor.query({ type: 'textBoxPlacement', ...at });
if (planned) {
  const { box } = editor.query({
    type: 'snapDrawingBox',
    pageIndex: planned.pageIndex,
    box: planned,
    options,
  });
  editor.exec({
    type: 'insertTextBox',
    at,
    position: {
      leftPt: box.leftPt - planned.marginLeftPt,
      topPt: box.topPt - planned.marginTopPt,
    },
  });
}
```

With `position`, the new box anchors to the margin on both axes at that offset. It keeps its place on the page when the text above it changes. The box stays on the page, and the insert is one undo step. The command refuses `position` without `at`, or with a value that is not finite, with `invalidArgs`.

## Architecture

The engine reads DOCX bytes into a canonical OOXML tree. Layout reads the tree and produces painted pages. Saving serializes the tree back into a DOCX package.

The document tree holds all editing state. The engine displays editable pages and converts browser input into tree operations.

Typed nodes supply layout properties. Generic nodes preserve other element structures, including unsupported extensions.

## Fidelity

Untouched content, unsupported OOXML, and package payloads survive editing and save. The canonical tree preserves document structure while embedded fonts, macros, media, and other payloads pass through untouched. Two oracles gate this in CI: a canonical fingerprint over the tree, and a save-and-reopen semantic digest.

## Untrusted input

Treat DOCX files as untrusted input. The engine validates URLs and limits XML entities, archive expansion, nesting, and element counts. It does not automatically fetch external document relationships. Serialization escapes document text.

Anything you render from document data (a font name, a hyperlink target, a comment body) is still attacker-controlled at your boundary. Render it as text; do not build markup or URLs from it.

## Documentation

- [Architecture](../../docs/architecture/production-engine-packages.md)
- [Diagnostics](../../docs/guides/diagnostics.mdx)
- [Languages](../../docs/i18n.md)

## License

Apache-2.0. See [LICENSE](LICENSE). The tables derived from ECMA-376 are used under the Ecma copyright notice, not Apache-2.0. Other third-party material keeps its own terms. See [`licenses/`](licenses) and `THIRD_PARTY_NOTICES.md`.
