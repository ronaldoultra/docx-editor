# angular-review-pane Specification

## Purpose
Gives the Angular adapter a review pane beside the pages, where the user reads, writes, and decides comments and tracked changes, and keeps comment controls hidden while no pane can serve them.

## Requirements

### Requirement: Comment chrome stays hidden without a review pane

While no review pane is mounted under an editor root, the adapter SHALL NOT show the Add comment control in the toolbar or the context menu. The default toolbar SHALL NOT show the review pane toggle (`review.comments`) until the packaged editor mounts the pane.

#### Scenario: Packaged editor before the pane ships

- **GIVEN** a `<docx-editor>` with a review module and no review pane
- **WHEN** the user looks at the toolbar and opens the context menu on selected text
- **THEN** neither shows a Comments toggle or an Add comment item

#### Scenario: Host composes the toggle

- **GIVEN** a host toolbar that places the `review.comments` slot itself
- **WHEN** the toolbar renders
- **THEN** the toggle shows and keeps its engine enabled state

### Requirement: Review decisions stay hidden without a review pane

Until the packaged editor mounts the review pane, the Review menu SHALL NOT show Revision markup options, Previous change, Next change, Accept all, Reject all, Compare documents, or Markup options, and the editing mode menu SHALL NOT offer Suggesting. A host SHALL still be able to enter suggesting mode through the editor API, and the mode trigger SHALL then show it.

#### Scenario: Review menu before the pane ships

- **GIVEN** a `<docx-editor>` with a review module and no review pane
- **WHEN** the user opens the Review menu
- **THEN** it shows no Revision markup options, Previous change, Next change, Accept all, Reject all, Compare documents, or Markup options row

#### Scenario: Mode menu before the pane ships

- **GIVEN** a `<docx-editor>` with a review module and an author
- **WHEN** the user opens the editing mode menu
- **THEN** it offers Editing and Viewing only

#### Scenario: Host enters suggesting mode

- **GIVEN** a `<docx-editor>` with a review module and an author
- **WHEN** the host sets suggesting mode through the editor API
- **THEN** the mode trigger shows Suggesting

### Requirement: Review pane lists the review items

When mounted, the review pane SHALL show one card for each item that the engine returns for the open document: each comment thread and each tracked change. Each card SHALL show the author, the initials, the date when the file has one, and the item text. Replies SHALL show inside the card of their parent.

#### Scenario: Document with a comment and a tracked insertion

- **GIVEN** a document with one comment that has one reply and one tracked insertion
- **WHEN** the editor opens it with a review module and a mounted review pane
- **THEN** the pane shows two cards, and the comment card shows its reply

#### Scenario: Document without review content

- **GIVEN** a document without comments or tracked changes
- **WHEN** the pane renders
- **THEN** it shows the localized empty state

### Requirement: Cards align with their anchors

Each card SHALL sit beside the page line of its anchor. When cards would overlap, the pane SHALL push later cards down and keep document order. A card whose anchor is not on a painted page SHALL still show in document order.

#### Scenario: Two comments on the same line

- **GIVEN** two comments anchored on the same line
- **WHEN** the pane renders
- **THEN** both cards show, the second below the first, and neither overlaps the other

### Requirement: Pane follows the open state

The pane SHALL show its cards only while the engine reports the review pane as open. The review pane toggle SHALL open and close it.

#### Scenario: Close the pane

- **GIVEN** an open review pane
- **WHEN** the user activates the Comments toggle
- **THEN** the cards hide and the toggle shows as inactive

### Requirement: Add a comment from a draft

While the pane is mounted and the engine allows a comment on the selection, the Add comment controls SHALL open a draft card at the selection. Save SHALL add the comment with the configured author. Cancel SHALL discard the draft. The selection SHALL stay visible while the draft is open.

#### Scenario: Comment on selected text

- **GIVEN** an editor in editing mode with selected text
- **WHEN** the user chooses Add comment, types `Check this`, and saves
- **THEN** the document holds a new comment on that text with the configured author
- **AND** the pane shows its card

#### Scenario: Cancel the draft

- **GIVEN** an open comment draft
- **WHEN** the user cancels it
- **THEN** the document does not change and the draft card closes

#### Scenario: Viewing mode

- **GIVEN** an editor in viewing mode
- **WHEN** the user opens the context menu on selected text
- **THEN** Add comment is disabled with the localized viewing-mode reason

### Requirement: Comment card actions

A comment card SHALL let the user reply, edit the text, resolve, reopen, and delete the thread, each as one undoable step. An action that the engine refuses SHALL show the localized reason and SHALL keep the user's text.

#### Scenario: Reply to a comment

- **GIVEN** a comment card
- **WHEN** the user writes a reply and sends it
- **THEN** the reply shows inside the card and undo removes it

#### Scenario: Resolve and reopen

- **GIVEN** an open comment thread
- **WHEN** the user resolves it and then reopens it
- **THEN** the card shows as resolved and then as open again

#### Scenario: Delete a thread

- **GIVEN** a comment thread with replies
- **WHEN** the user deletes it
- **THEN** the thread and its anchor leave the document and the card leaves the pane

### Requirement: Revision card actions

A revision card SHALL name the kind of change (inserted, deleted, moved, or formatting) and SHALL let the user accept, reject, and reply. Accept and reject SHALL each be one undoable step.

#### Scenario: Accept a tracked insertion

- **GIVEN** a tracked insertion made in suggesting mode
- **WHEN** the user accepts it from its card
- **THEN** the text stays as ordinary text and the card leaves the pane

#### Scenario: Reject a tracked deletion

- **GIVEN** a tracked deletion
- **WHEN** the user rejects it from its card
- **THEN** the deleted text returns as ordinary text and the card leaves the pane

### Requirement: Active item sync

Activating a card SHALL select its range on the page and mark the card as active. Placing the caret inside a commented or revised range SHALL mark the matching card as active and scroll it into view.

#### Scenario: Click a card

- **GIVEN** a comment card
- **WHEN** the user clicks the card
- **THEN** the commented text shows as active on the page and the card shows as active

#### Scenario: Caret in a tracked change

- **GIVEN** a tracked insertion
- **WHEN** the user places the caret inside it
- **THEN** its card shows as active

### Requirement: File text renders as text

The pane SHALL render comment text, author names, initials, and revision text from the file only as text, never as markup.

#### Scenario: Markup in a comment

- **GIVEN** a comment whose text is `<img src=x onerror=alert(1)>`
- **WHEN** the pane renders its card
- **THEN** the card shows those characters as text and no element is created from them

### Requirement: Packaged editor mounts the pane

The packaged `<docx-editor>` SHALL mount the review pane when the engine has a review module and the `reviewPane` input is not `false`. With `reviewPane` set to `false`, the editor SHALL NOT mount the pane, and the comment chrome SHALL stay hidden.

#### Scenario: Host turns the pane off

- **GIVEN** a `<docx-editor>` with a review module and `[reviewPane]="false"`
- **WHEN** the editor renders
- **THEN** no review pane, Comments toggle, or Add comment control shows
