# Spec Delta

## Purpose

Lets an Angular host offer predefined blocks of formatted text that the user inserts into the document by click or by drag, without retyping or copying them from another file.

## ADDED Requirements

### Requirement: Snippet shape

A snippet SHALL carry a stable identifier, a display name, formatted HTML content, and a plain-text equivalent. The host SHALL supply the snippets. The adapter SHALL NOT store, create, edit, or delete snippets.

#### Scenario: Host supplies the snippets
- **GIVEN** a host that passes two snippets to its snippet panel
- **WHEN** the panel renders
- **THEN** the panel lists exactly those two snippets by name
- **AND** the panel offers no control to create, save, edit, or delete a snippet

### Requirement: Insert a snippet at the selection

Inserting a snippet SHALL replace the current selection with the snippet's formatted content, as a paste of the same HTML does. The insertion SHALL be one undo step and SHALL respect the editing mode.

#### Scenario: Click inserts formatted text at the caret
- **GIVEN** a document body with the caret inside a paragraph
- **WHEN** the user clicks a snippet whose HTML holds a bold heading and a paragraph
- **THEN** the document holds the heading text in bold and the paragraph text at the caret position
- **AND** one undo removes the whole snippet

#### Scenario: Suggesting mode records a tracked insertion
- **GIVEN** an editor in suggesting mode with an author
- **WHEN** the user inserts a snippet
- **THEN** the snippet content lands as a tracked insertion by that author

#### Scenario: Read-only editor refuses
- **GIVEN** an editor in viewing mode
- **WHEN** the host asks to insert a snippet
- **THEN** the document does not change
- **AND** the insertion reports failure

### Requirement: Insert a snippet at a drop point

Dropping a snippet on a page SHALL insert the snippet at the document position under the drop point. A drop outside the editable pages SHALL NOT change the document.

#### Scenario: Drag a snippet onto a paragraph
- **GIVEN** a document with two body paragraphs
- **WHEN** the user drags a snippet from the panel and releases it over the second paragraph
- **THEN** the snippet content lands at the position under the release point, inside the second paragraph

#### Scenario: Drop outside the pages
- **WHEN** the user releases a dragged snippet outside every page
- **THEN** the document does not change
- **AND** the snippet returns to its place in the panel

### Requirement: Snippet content is untrusted

Snippet HTML SHALL pass the same bounded sanitization as pasted clipboard HTML before it reaches the document. Script, event-handler attributes, and unsafe URLs SHALL NOT reach the document or the painted pages.

#### Scenario: Snippet with a script and a javascript link
- **GIVEN** a snippet whose HTML holds a `<script>` element, an `onclick` attribute, and a link to `javascript:alert(1)`
- **WHEN** the user inserts the snippet
- **THEN** the document holds the snippet text
- **AND** the document holds no script, no event handler, and no `javascript:` link target

### Requirement: Story limits

In a story where the rich paste lane is not open, such as a header, footer, or text box, inserting a snippet SHALL insert the snippet's plain text.

#### Scenario: Snippet into a header
- **GIVEN** the caret is in a header
- **WHEN** the user inserts a snippet
- **THEN** the header holds the snippet's plain text without its formatting
