# angular-keywords-pane Specification

## Purpose

Gives every `<docx-editor>` a built-in keywords pane that the editor opens from its own Insert menu and toolbar, while the host supplies only data such as known keys and their values.

## Requirements

### Requirement: Built-in control opens the keywords pane

The editor SHALL expose a Keywords control in the Insert menu and on the default toolbar. Each activation SHALL toggle the keywords pane. The control SHALL show as active while the pane is open. The host SHALL NOT need to add a button.

#### Scenario: Open from the Insert menu with no host data

- **GIVEN** a `<docx-editor>` with an open document and no `keywords` input
- **WHEN** the user chooses Insert > Keywords
- **THEN** the keywords pane opens beside the pages
- **AND** the Keywords toolbar control shows as active

#### Scenario: Close from the toolbar

- **GIVEN** an open keywords pane
- **WHEN** the user activates the Keywords toolbar control
- **THEN** the pane closes and the control shows as inactive

#### Scenario: Close from the pane

- **GIVEN** an open keywords pane
- **WHEN** the user activates the close button of the pane
- **THEN** the pane closes and the menu and toolbar controls show as inactive

### Requirement: Control availability

The Keywords control SHALL be disabled with a reason when no document is open or when the host passes `keywords` as `false`. With `false`, the editor SHALL NOT render the pane.

#### Scenario: No document

- **GIVEN** a `<docx-editor>` that has no document
- **WHEN** the user opens the Insert menu
- **THEN** the Keywords row is disabled and carries the reason that the engine gives

#### Scenario: Host turns the pane off

- **GIVEN** a `<docx-editor>` with `keywords` set to `false`
- **WHEN** the editor renders
- **THEN** the Keywords control is disabled and no keywords pane renders

### Requirement: Pane works without host data

With no host data, the pane SHALL list each distinct key that it finds in the open document, with its occurrence count, an empty value field, and a go-to action. The list SHALL update after each committed change.

#### Scenario: Document keys only

- **GIVEN** a document that contains `{{ person }}` twice and `{{ company }}` once, and no `keywords` input
- **WHEN** the user opens the keywords pane
- **THEN** the pane lists `person` with 2 occurrences and `company` with 1 occurrence

#### Scenario: List follows edits

- **GIVEN** an open keywords pane that lists `person`
- **WHEN** the user types `{{ date }}` in the document
- **THEN** the pane lists `date` without a manual refresh

### Requirement: Host-supplied keys

The host SHALL be able to supply known keys with a label and a description. The pane SHALL show the label in place of the raw key. A host key that the document does not contain SHALL show as not found, and the pane SHALL keep its value.

#### Scenario: Labeled key

- **GIVEN** `keywords` with `keys: [{ key: 'person', label: 'Cliente' }]` and a document that contains `{{ person }}`
- **WHEN** the user opens the pane
- **THEN** the row of `person` shows the label `Cliente`

#### Scenario: Key not in the document

- **GIVEN** `keywords` with a key `protocol` and a document without `{{ protocol }}`
- **WHEN** the user opens the pane
- **THEN** the row of `protocol` shows as not found and offers no go-to action

### Requirement: Host-supplied values

The host SHALL be able to supply values, for example from a service record. The pane SHALL fill each value field from them. A new `values` input SHALL replace the fields that the user did not change since the last input. Each user edit SHALL be reported to `onValuesChange` with the full value map.

#### Scenario: Values from a service record

- **GIVEN** `keywords` with `values: { person: 'João' }` and a document that contains `{{ person }}`
- **WHEN** the user opens the pane
- **THEN** the value field of `person` reads `João`
- **AND** the replace action is enabled

#### Scenario: User edits a value

- **GIVEN** an open pane with `values: { person: 'João' }`
- **WHEN** the user changes the value of `person` to `João Silva`
- **THEN** `onValuesChange` receives a map in which `person` is `João Silva`

### Requirement: Replace from the pane

The replace action SHALL replace every placeholder whose field has a non-empty value, in one undo step. Empty fields SHALL keep their placeholders. The pane SHALL show a summary of the outcome and SHALL send the outcome to `onReplace`. After a replacement, the same button SHALL become the restore action described in "Toggle between keys and values".

#### Scenario: Replace with an external value

- **GIVEN** a document with two `{{ person }}` placeholders and `values: { person: 'João' }`
- **WHEN** the user activates the replace action
- **THEN** both placeholders read `João`
- **AND** `onReplace` receives an outcome with `replaced: 2`
- **AND** one undo restores both placeholders

### Requirement: Insert and highlight from the pane

The pane SHALL offer one insert button for each host `insertKeys` entry, or for each known key when `insertKeys` is absent. An insert button SHALL put the placeholder at the caret and SHALL NOT take focus from the pages. A highlight switch, on by default, SHALL mark every placeholder on the pages. Closing the pane SHALL remove the marks.

#### Scenario: Insert at the caret

- **GIVEN** a caret in the body and `insertKeys: ['person']`
- **WHEN** the user activates the `{{ person }}` insert button
- **THEN** `{{ person }}` appears at the caret position

#### Scenario: Marks end with the pane

- **GIVEN** an open pane with highlights on
- **WHEN** the user closes the pane
- **THEN** no keyword highlight remains on the pages

### Requirement: Editing mode rules

In viewing mode, the pane SHALL open read-only: it SHALL list keys and allow go-to, and SHALL disable insert and replace with a reason. In suggesting mode, replacement SHALL record tracked changes.

#### Scenario: Viewing mode

- **GIVEN** a `<docx-editor>` in viewing mode with `{{ person }}` in the document
- **WHEN** the user opens the keywords pane
- **THEN** the pane lists `person` and its go-to action works
- **AND** the insert and replace actions are disabled

### Requirement: Open state control

The host SHALL be able to set the initial open state, control the open state, and receive each open or close request. A controlled pane SHALL keep the menu and toolbar active state in agreement with the pane.

#### Scenario: Controlled open

- **GIVEN** `keywords` with `open: true` and an `onOpenChange` callback
- **WHEN** the user activates the Keywords toolbar control
- **THEN** `onOpenChange` receives `false`
- **AND** the pane stays open until the host passes `open: false`

### Requirement: Localized labels and untrusted text

Every pane label SHALL come from the shared catalogs, with English and Brazilian Portuguese entries. Document keys and host labels SHALL render as text, never as markup.

#### Scenario: Portuguese catalog

- **GIVEN** a `<docx-editor>` with the `pt-BR` locale
- **WHEN** the user opens the pane
- **THEN** the pane title reads `Palavras-chave`

#### Scenario: Markup in a key label

- **GIVEN** a host key with the label `<img src=x onerror=alert(1)>`
- **WHEN** the pane renders
- **THEN** the label shows as literal text and no element is created from it

### Requirement: Composed hosts

A host that composes the editor parts SHALL be able to place the keywords pane itself. The composed pane SHALL follow the same Keywords control as the packaged editor.

#### Scenario: Composed pane

- **GIVEN** a composed editor root with `<docx-editor-keywords>` and the default toolbar
- **WHEN** the user activates the Keywords toolbar control
- **THEN** the composed pane opens

### Requirement: Toggle between keys and values

While the document shows replaced values, the replace button SHALL read **Restore keywords**. Activating it SHALL put every original placeholder back over its unchanged value in one undo step, show a summary, and send the outcome to `onRestore`. The button SHALL then read **Replace keywords** again and replace from the current value fields. The toggle SHALL act on all keys at once.

#### Scenario: Replace, restore, and replace again

- **GIVEN** a document with two `{{ person }}` placeholders and `values: { person: 'João' }`
- **WHEN** the user activates **Replace keywords**
- **THEN** both placeholders read `João` and the button reads **Restore keywords**
- **WHEN** the user activates **Restore keywords**
- **THEN** both placeholders read `{{ person }}`, the summary reports 2 restored, and `onRestore` receives an outcome with `restored: 2`
- **AND** the button reads **Replace keywords** and the value field of `person` still reads `João`
- **WHEN** the user changes the value to `Maria` and activates **Replace keywords**
- **THEN** both placeholders read `Maria`

#### Scenario: One undo step for each toggle

- **GIVEN** a document where the user replaced `{{ person }}` with `João` and then restored it
- **WHEN** the user runs undo once
- **THEN** the document reads `João` and the button reads **Restore keywords**

#### Scenario: Changed value is reported

- **GIVEN** two `{{ person }}` placeholders replaced with `João`, and the user changed the first value to `José` in the document
- **WHEN** the user activates **Restore keywords**
- **THEN** the first value stays `José`, the second reads `{{ person }}`, and the summary reports 1 restored and 1 not restored

#### Scenario: Undo of the replacement resets the button

- **GIVEN** a pane whose button reads **Restore keywords** after a replacement
- **WHEN** the user runs undo and the placeholders return
- **THEN** the button reads **Replace keywords**

#### Scenario: Viewing mode disables the restore

- **GIVEN** a pane whose button reads **Restore keywords** and an editor that switches to viewing mode
- **WHEN** the pane renders
- **THEN** the button is disabled and carries the viewing-mode reason

### Requirement: Rows follow the values mode

While the document shows replaced values, each row SHALL show the number of placeholders that the last replacement wrote for its key, go-to SHALL select the next value text of that key, and the highlight switch SHALL mark the value text in place of placeholders.

#### Scenario: Row count and go-to after a replacement

- **GIVEN** a document with two `{{ person }}` placeholders replaced with `João` from the pane
- **WHEN** the pane renders
- **THEN** the row of `person` reports 2 replaced, not "not found"
- **WHEN** the user activates the go-to action of `person`
- **THEN** the first `João` is selected and its page shows

#### Scenario: Highlights mark the values

- **GIVEN** an open pane with highlights on, after a replacement of `{{ person }}` with `João`
- **WHEN** the pages render
- **THEN** the keyword highlight covers the text `João`

#### Scenario: Portuguese labels for the toggle

- **GIVEN** a `<docx-editor>` with the `pt-BR` locale, after a replacement from the pane
- **WHEN** the pane renders
- **THEN** the button reads `Voltar às palavras-chave`
