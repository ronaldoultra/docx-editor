# Spec Delta

## MODIFIED Requirements

### Requirement: Replace from the pane

The replace action SHALL replace every placeholder whose field has a non-empty value, in one undo step. Empty fields SHALL keep their placeholders. The pane SHALL show a summary of the outcome and SHALL send the outcome to `onReplace`. After a replacement, the same button SHALL become the restore action described in "Toggle between keys and values".

#### Scenario: Replace with an external value

- **GIVEN** a document with two `{{ person }}` placeholders and `values: { person: 'João' }`
- **WHEN** the user activates the replace action
- **THEN** both placeholders read `João`
- **AND** `onReplace` receives an outcome with `replaced: 2`
- **AND** one undo restores both placeholders

## ADDED Requirements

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
