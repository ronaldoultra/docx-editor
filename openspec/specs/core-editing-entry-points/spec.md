# core-editing-entry-points Specification

## Purpose
Defines how a document edit can enter the engine. The project is an interactive editor only, so edits come from a person at the editor or from a collaboration replica, never from a programmatic automation API or an AI agent.

## Requirements

### Requirement: Edits enter only through interactive and replication paths

The engine SHALL accept a canonical document edit only from the interactive editor (input, commands, undo, redo), from a collaboration replica, or from document open, migration, and repair. No other write entry point SHALL exist.

#### Scenario: A typed edit commits

- **WHEN** a person types in an editable paragraph
- **THEN** the edit commits through the canonical tree write path with a human origin

#### Scenario: A remote edit commits

- **WHEN** a collaboration replica applies an edit from another peer
- **THEN** the edit commits through the canonical tree write path with a remote origin

### Requirement: No automation subpath

The published `@docx-editor.dev/core` package SHALL NOT export an `automation` subpath or any batch automation host.

#### Scenario: A consumer imports the automation subpath

- **WHEN** a consumer imports `@docx-editor.dev/core/automation`
- **THEN** module resolution fails because the package `exports` map has no such entry

### Requirement: No browser automation API on the editor

The editor entry point SHALL NOT export a browser automation host, an automation preview fork, or automation diagnostic reporters.

#### Scenario: A consumer looks for a browser automation host

- **WHEN** a consumer reads the public exports of `@docx-editor.dev/core/editor`
- **THEN** no export creates an automation host or begins an automation preview

### Requirement: No AI integration

The published packages SHALL NOT call a language model provider, SHALL NOT define model tools, and SHALL NOT ship an MCP server or MCP contract.

#### Scenario: The packages are searched for AI integration

- **WHEN** a reviewer searches the published package sources for model provider clients, tool definitions, or MCP contracts
- **THEN** the search finds none

### Requirement: Collaboration identities are human only

A collaboration identity SHALL NOT declare an agent role. Edits from a collaboration peer SHALL carry the remote origin only.

#### Scenario: A peer joins a collaboration room

- **WHEN** a peer joins a room with an identity
- **THEN** the identity type offers no agent role and the peer's edits commit with the remote origin

### Requirement: Diagnostics name only interactive edit origins

An edit rejection diagnostic SHALL report its origin as `command` or `input`. Session metrics SHALL count only input edits and command edits.

#### Scenario: A keystroke is refused

- **WHEN** the editor refuses a keystroke inside a locked content control
- **THEN** the rejection diagnostic reports the origin `input`

#### Scenario: Session metrics are read

- **WHEN** a host reads the session metrics after edits
- **THEN** the metrics hold input and command edit counts and no automation edit count

### Requirement: Existing diagnostic codes keep their meaning

Diagnostic codes that interactive editing emits SHALL keep their identifiers and meanings after the automation lane is removed. A hint SHALL change only to remove a reference to an API that the packages no longer export.

#### Scenario: A document fails to open

- **WHEN** a host opens a corrupt package
- **THEN** the editor reports the same open diagnostic code as before the change

#### Scenario: A hint names only exported APIs

- **WHEN** a host reads `explainDiagnostic(code).hint` for any code
- **THEN** the hint names no removed API, such as `createServer`, `insertOoxml`, or an editing API batch
