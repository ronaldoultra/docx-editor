## MODIFIED Requirements

### Requirement: Single visible renderer for header and footer content

The system SHALL render header and footer content through the semantic paint pipeline in both edit and non-edit modes. There SHALL NOT be a hidden ProseMirror `EditorView` per header/footer part, and there SHALL NOT be a second visible renderer that replaces the painted region while the user is editing.

#### Scenario: Non-edit display

- **WHEN** a document with a header is opened and the user is not editing the header
- **THEN** the visible header DOM is the painted page-furniture subtree carrying `[data-docx-hf]`
- **AND** no off-screen or hidden ProseMirror surface exists for that part

#### Scenario: Edit mode display

- **WHEN** the user opens a header or footer editing scope
- **THEN** the visible header or footer DOM remains the same painted subtree
- **AND** the engine caret and selection overlay render inside that subtree
- **AND** no CSS rule hides painted furniture children during edit

#### Scenario: Geometry parity across modes on the #468 fixture

- **WHEN** a document whose header holds a table, as in issue #468, is laid out with no scope open
- **AND** the user opens that header's editing scope and the document is laid out again
- **THEN** the header's box, column widths, row heights, cell padding, and text positions are identical in both layouts
- **AND** the only allowed visual differences are the scope chrome (region label, options menu, and the dimmed body)

## ADDED Requirements

### Requirement: Editing is scoped semantic surface authority, not a parallel PM stack

Header and footer stories SHALL be edited through the same semantic editing path as the body. Entering a scope SHALL bind `EditorScope { kind: 'headerFooter'; rId }` (or the equivalent view scope the engine publishes) and route mutations through `TreeDocOp`s on the canonical tree. The system SHALL NOT keep a parallel ProseMirror stack for page furniture.

#### Scenario: No parallel ProseMirror stack exists

- **WHEN** a document with headers and footers is open, with or without a furniture scope
- **THEN** no hidden ProseMirror `EditorView` exists for any header or footer `rId`
- **AND** no ProseMirror transaction is projected into a parallel `Document.package.headers` / `.footers` map
- **AND** toolbar routing does not depend on focus in a hidden view

#### Scenario: One part shared across sections uses one canonical story

- **WHEN** multiple sections reference the same header `rId`
- **THEN** the store holds one header part for that `rId`
- **AND** one edit in an open scope updates every page that resolves to that part in one transaction

#### Scenario: Distinct parts stay distinct

- **WHEN** two sections each declare a `default` header with different `rId`s
- **THEN** edits in one scope do not mutate the other part

#### Scenario: Undo is semantic history, not per-PM-stack

- **WHEN** the user edits a header, leaves the scope, and presses undo
- **THEN** the header edit is undone through the same semantic history as body edits
- **AND** no separate ProseMirror undo stack exists for page furniture

### Requirement: Click and keyboard input route through the scoped surface

When a header or footer scope is open, pointer and keyboard input inside the painted furniture region SHALL resolve to canonical positions in that story and commit through the store. When no furniture scope is open, furniture SHALL remain `contenteditable=false`, carry `[data-docx-hf]`, and be excluded from selection — the body drag-select guarantee is unchanged.

#### Scenario: Double-click enters scope on the resolved part

- **WHEN** the user double-clicks the painted header on page 5
- **THEN** the scope opens on the part that page resolves to, with the caret at the clicked position

#### Scenario: Body click while editing furniture leaves scope

- **WHEN** the user is editing a header and clicks a body paragraph
- **THEN** the furniture scope closes, body scope is restored, and the prior body selection is restored where possible

#### Scenario: Furniture is inert outside scope

- **WHEN** the user drags a selection through the body across a page boundary and no furniture scope is open
- **THEN** header and footer text is not selected

### Requirement: Toolbar commands route through active scope

Toolbar commands SHALL be dispatched against the active `EditorScope`. A command enabled in an open header scope SHALL apply to that story with the same semantics it would have on equivalent body content. There SHALL NOT be a separate "is editing HF" boolean that determines routing.

#### Scenario: Bold in an open header scope

- **WHEN** the user invokes bold with a header scope open and a non-empty selection
- **THEN** the mark applies to the header story
- **AND** the body is unaffected

#### Scenario: Page-number insert is scope-gated

- **WHEN** focus is not in a header or footer scope
- **THEN** `insert.pageNumber` and `insert.pageXofY` are disabled with the engine's reason

### Requirement: Public editHeaderFooter selects furniture variants

`editHeaderFooter` SHALL accept an explicit `variant` of `default` | `first` | `even`, and SHALL continue to accept `firstPage` / `evenPage` as aliases. Creating a missing `first` part SHALL enable section `w:titlePg` in the same package undo unit; creating a missing `even` part SHALL enable document `w:evenAndOddHeaders` in the same package undo unit.

#### Scenario: Even variant opens programmatically

- **WHEN** a caller executes `editHeaderFooter` with `variant: 'even'` (or `evenPage: true`) on a section without an even header
- **THEN** the even part is created, `w:evenAndOddHeaders` is enabled, and the scope opens on that part
- **AND** one undo removes the part and clears the settings flag

#### Scenario: firstPage alias preserved

- **WHEN** a caller executes `editHeaderFooter` with `firstPage: true`
- **THEN** behaviour matches `variant: 'first'`, including atomic `w:titlePg` enablement

### Requirement: Behavioral parity with read-only furniture capabilities

The scoped editing model SHALL preserve the read-only furniture capabilities that already ship: per-section resolution and inheritance, section-relative `w:titlePg`, document-relative odd/even selection, flow-height box sizing, tall-header push-down, and layout-time `PAGE` / `NUMPAGES` evaluation keyed by the attaching page.

#### Scenario: PAGE resolves per page while scope is closed

- **WHEN** a document with a `PAGE` field in the footer is rendered across three pages
- **THEN** the painted footers show "1", "2", and "3" respectively
- **AND** the saved part still contains the field instruction unchanged

#### Scenario: PAGE stays correct while scope is open

- **WHEN** the user opens the footer scope on page 7 beside a `PAGE` field
- **THEN** the field continues to show 7 for that page

#### Scenario: Save round-trip through canonical tree

- **WHEN** the user opens, edits a header, and saves
- **THEN** the saved DOCX reopens with the edited header content in the correct `word/header*.xml` part
- **AND** the header's own relationships (images, hyperlinks) stay in `word/_rels/header*.xml.rels`, not in `word/_rels/document.xml.rels`

## REMOVED Requirements

### Requirement: Persistent hidden HF ProseMirror EditorView per distinct part

**Reason**: Scoped semantic editing on the painted surface replaces the hidden ProseMirror view per `rId`. The tree store holds one story per header or footer part.

**Migration**: Use "Editing is scoped semantic surface authority, not a parallel PM stack". A shared `rId` is one canonical story, and history persists in the store, not in a view.

### Requirement: PM projection synced to Document model

**Reason**: Header and footer edits are `TreeDocOp`s on the canonical tree. No ProseMirror projection or `Document.package.headers` / `.footers` map exists to sync.

**Migration**: Use "Editing is scoped semantic surface authority, not a parallel PM stack". Relationship ownership is in "Behavioral parity with read-only furniture capabilities".

### Requirement: Painter consumes HF PM document directly

**Reason**: The semantic paint pipeline lays out and paints header and footer parts from the canonical tree. There is no ProseMirror document to consume.

**Migration**: Use "Single visible renderer for header and footer content".

### Requirement: Click in painted HF routes to HF PM

**Reason**: Pointer input in the painted furniture resolves to canonical positions in the open story, not to a ProseMirror view.

**Migration**: Use "Click and keyboard input route through the scoped surface".

### Requirement: Selection overlay draws HF carets and selections

**Reason**: The engine paints its own caret and selection inside the painted furniture while a scope is open. There is no focused ProseMirror view to draw for.

**Migration**: Use "Single visible renderer for header and footer content", scenario "Edit mode display".

### Requirement: Toolbar commands route to focused EditorView

**Reason**: Commands dispatch against the active `EditorScope`, not against the view that holds focus. Undo is one semantic history for every story.

**Migration**: Use "Toolbar commands route through active scope" and "Editing is scoped semantic surface authority, not a parallel PM stack".

### Requirement: Removal of `.hf-editor-pm` CSS patches

**Reason**: The hidden ProseMirror view and its CSS patches no longer exist, so there is nothing to remove.

**Migration**: Use "Single visible renderer for header and footer content": no CSS rule hides painted furniture during edit. The scope chrome is in `header-footer-authoring-surface`.

### Requirement: Framework adapter uses the shared HF model

**Reason**: The adapter renders the engine's painted furniture and adds only chrome. It owns no header or footer editing model.

**Migration**: Use the chrome requirements in `header-footer-authoring-surface`.

### Requirement: Behavioral parity with current HF capabilities

**Reason**: Its scenarios name retired Playwright specs and per-variant ProseMirror views.

**Migration**: Use "Behavioral parity with read-only furniture capabilities".
