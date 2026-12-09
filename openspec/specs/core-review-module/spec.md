# core-review-module Specification

## Purpose
Gives hosts a ready review module from the core engine, so that comments and tracked changes form a review queue without a host-written derivation.

## Requirements

### Requirement: Public review module factory

The core engine SHALL export a factory that returns a review module for `createDocxEditor({ modules })`. The module SHALL derive the review queue from the open document: comments with their replies, and tracked changes in the body, headers, footers, and styles.

#### Scenario: Queue from a document

- **GIVEN** an editor created with the factory's module
- **WHEN** it opens a document with two comments and three tracked changes
- **THEN** `getReviewItems()` returns five items in document order

#### Scenario: Edit in suggesting mode

- **GIVEN** an editor created with the factory's module and an author, in suggesting mode
- **WHEN** the user types a word
- **THEN** `getReviewItems()` contains a revision item for that insertion

### Requirement: Display modes of the review module

The module SHALL unlock the `all-markup`, `simple-markup`, `proposed`, and `original` display modes, unless the host passes a narrower list to the factory.

#### Scenario: Default display modes

- **GIVEN** an editor created with the factory's module and no options
- **WHEN** the user opens Review > Display for review
- **THEN** all four display modes are enabled

### Requirement: Bulk review commands use the queue

With the factory's module, the Next change, Previous change, Accept all, and Reject all commands SHALL act on the derived queue.

#### Scenario: Accept all

- **GIVEN** a document with three tracked changes and the factory's module
- **WHEN** the user runs Accept all
- **THEN** the document holds no tracked changes and `getReviewItems()` returns no revision items
