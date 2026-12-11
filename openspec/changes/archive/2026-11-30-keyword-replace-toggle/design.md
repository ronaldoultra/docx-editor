# Design

## Context

See `proposal.md` for the motivation. The requirements are in `specs/angular-document-keywords/spec.md` and `specs/angular-keywords-pane/spec.md`.

- `replaceDocxKeywords` in `packages/angular/src/lib/keywords/keyword-replace.ts` scans once, then writes from the end of the document to the start inside one `beginHistoryGroup`. It returns counts only.
- `injectDocxKeywords` in `keywords.ts` scans after each `change` event and exposes the matches as signals.
- `<docx-editor-keywords>` (`keywords-pane.component.ts`) holds the value draft and the highlight switch, so they survive a close. The inner `docx-keywords-panel` exists only while the pane is open, and it owns the `injectDocxKeywords` call.
- The engine already has `replaceAcceptedText` with an `expectedText` guard. It refuses a write when the text at the offsets differs.
- `core` maps highlight ranges through edits with a prefix and suffix edit window (`editWindow` and `mapThrough` in `packages/core/src/editor/text-highlights.ts`). Those functions are private to `core`.
- The Angular package must not import private `core` lanes, and this change must not edit `core` code.

## Goals / Non-Goals

**Goals:**

- A restore that never writes over text that the user changed.
- A record that stays correct after edits in other paragraphs and before the value in the same paragraph.
- A button state that agrees with the document after undo and redo.

**Non-Goals:**

- Restore for one row or one placeholder.
- A record that survives a save and a reopen. The record lives in memory only.
- Restore of placeholders that the host replaced outside the pane or `injectDocxKeywords`.

## Decisions

### 1. The replace outcome carries an applied record

`DocxKeywordReplaceOutcome` gets `applied: readonly DocxKeywordApplied[]`. Each entry has `key`, `raw`, `value`, `blockId`, `start`, and `paragraphText`.

- `start` is the offset of the value in the paragraph `acceptedText` after all writes. The writes run from the end, so a write moves only the later placeholders of its own paragraph. For each paragraph, add `value.length - raw.length` of each earlier successful write in that paragraph to the original `start`.
- `paragraphText` is the paragraph `acceptedText` read once after the history group ends. It is the base for later edit mapping.
- Entries are in document order. Refused writes give no entry.

Alternative: rescan the document for the value text at restore time. Rejected: a value such as `X` matches many places, and the scan cannot tell them apart.

Alternative: rely on undo. Rejected: undo also removes later user work, and it fails when other edits come between.

### 2. Each entry holds either its value or its placeholder

An entry is in one of three states, decided from the current paragraph text at its mapped `start`:

- `value`: the text equals `value`.
- `raw`: the text equals `raw`.
- `changed`: neither.

The mode of `injectDocxKeywords` is `values` when at least one entry is in the `value` state, and `keys` otherwise. This one rule covers every case:

- After a restore, every restored entry is `raw`, so the mode is `keys`. The record stays.
- Undo of the restore brings the values back. The entries are `value` again, so the mode is `values` and the button reads **Restore keywords**.
- Undo of the replacement brings the placeholders back. The entries are `raw`, so the mode is `keys`.
- A value that the user changed is `changed`. It stays in the record and the restore refuses it.

A new replace from the `keys` mode replaces the record with the new outcome.

Alternative: clear the record at restore. Rejected: undo of a restore then shows **Replace keywords** over values that are in the document.

### 3. Offsets follow edits incrementally

On each `change` event, `injectDocxKeywords` already reads `getParagraphs()` for its scan. With the same list, map the entries of each paragraph whose text differs from `paragraphText`. All entries of one paragraph map together, because one replace, restore, or undo changes several of them in one step.

1. **Toggle match.** Walk the current text in order. The stored text between the entries must stay the same. At each `value` or `raw` entry, accept either its `value` or its `raw` text, and look one step ahead: the choice must be followed by the next unchanged text. A `changed` entry must keep its stored text. When the whole text matches, each entry gets its exact new `start` and state. This covers a replace, a restore, and their undo and redo, for any number of entries in the paragraph.
2. **Edit window.** When the toggle match fails, the user changed the text. Compute the edit window between the stored text and the current text: common prefix, common suffix, and length change. An entry wholly before the window keeps `start`. An entry wholly after the window shifts by the length change. An entry that the window overlaps keeps `start`, and the state check decides.
3. Store the current text as the new `paragraphText` of each entry.

The entry length for the overlap test is the length of the text it holds: `value.length` in the `value` state, `raw.length` in the `raw` state, and `value.length` in the `changed` state.

Both steps use `startsWith` on known spans, so they run in linear time with no regex on document text.

Alternative: the edit window only. Rejected: a restore of two values in one paragraph is one change, so the window covers both values. The later value keeps a wrong `start` and reads as `changed`. An undo of the restore has the same problem.

The window logic is about 20 lines. Copy it into `keyword-restore.ts` as a private helper, with a comment that names its source in `core`. Do not export it from `core`, because that adds a public `core` API for one adapter. The mapping function `mapDocxKeywordsApplied(applied, textOf)` is `@internal`, and `restoreDocxKeywords` and `injectDocxKeywords` both use it.

A paragraph that no longer exists makes its entries `changed`. When no entry has a paragraph that exists, clear the record. This also covers a new document.

### 4. `restoreDocxKeywords` writes through the expected-text guard

`restoreDocxKeywords(editor, applied)` is a public, UI-free function in `keyword-restore.ts`. It takes no options, because the applied entries already hold the placeholder text.

- It maps each entry to the current text first, with the helper of decision 3, and reads its state.
- A `raw` entry is already restored. It counts in neither `restored` nor `refused`.
- A `changed` entry is refused with the code `changed`.
- A read-only editor refuses every `value` entry with the code `readOnly` and writes nothing.
- The `value` entries are written from the end of the document to the start inside one `beginHistoryGroup`, with `replaceAcceptedText` and `expectedText: value`. An engine refusal goes to `refused` with the engine code.
- The outcome is `DocxKeywordRestoreOutcome`: `restored`, `skipped`, and `refused`. Each refusal is a `DocxKeywordRestoreRefusal`: the fields of `DocxKeywordRefusal`, with a `DocxKeywordApplied` named `entry` in place of the match. It is its own interface so that `DocxKeywordRefusal` does not change.

`replaceAcceptedText` is used in place of `replaceMatch` because the restore target is a known text span, not a highlight range, and the guard does the safety check in the engine.

### 5. The pane owns the record; the panel reads and writes it

The inner panel is destroyed on close, so a record held only inside its `injectDocxKeywords` call would be lost on close and reopen.

- `DocxKeywordsInjectOptions` gets `applied?: WritableSignal<readonly DocxKeywordApplied[]>`. When it is present, `injectDocxKeywords` reads and writes the record through it. Otherwise it creates its own signal.
- `<docx-editor-keywords>` creates the signal and passes it to the panel through a new input. The panel passes it to `injectDocxKeywords`.
- The full record lives in that signal, with entries in every state. The `applied` signal of `DocxKeywordsState` is a view of it: only the `value` entries, mapped to the current text. So `applied()` is empty after a restore or an undo of the replacement, while the record keeps the `raw` entries for an undo of the restore. `mode()` is `values` when `applied()` is not empty. The mode type is the public `DocxKeywordsMode`.
- A `change` event with `source: 'load'` clears the record. So does a scan where no entry has a paragraph.
- A replace that applies nothing keeps the record, so an undo of a restore still finds its values.
- Each scan also computes the model ranges of each `value` entry with `acceptedTextRanges`. The highlights and `selectApplied(entry)` use these ranges, because highlight and selection offsets count in the model text, not in `acceptedText`.
- While the pane is closed, no `change` listener maps the record. On reopen, the first scan maps each entry once from its stored `paragraphText` to the current text. Several edits merge into one window, which can only make an entry `changed`. It never makes the restore write over changed text, because the engine guard still checks.

### 6. Panel and pane behavior

- The button `data-docx-keywords-replace` reads `mode()`. It sets `data-mode="keys"` or `data-mode="values"`, the label `keywords.replace` or `keywords.restore`, and calls `replace()` or `restore()`.
- `canReplace` in the `values` mode is `editable() && mode() === 'values'`. In the `keys` mode it keeps its current rule.
- Row count in the `values` mode: the number of `value` entries for the row key, shown with `keywords.countReplaced`. A row with no placeholder and no `value` entry still shows `keywords.notFound`.
- Go-to in the `values` mode selects the next `value` entry through `selectApplied(entry)` of `injectDocxKeywords`. A range built from `blockId`, `start`, and `value.length` is wrong in suggesting mode, because `start` counts in `acceptedText` and the model text also holds the tracked deletion.
- Highlights in the `values` mode cover the `value` entry spans. The `keys` mode keeps the placeholder ranges.
- The restore summary uses `keywords.summary.restored`, plus `keywords.summary.notRestored` when `skipped > 0`.
- `<docx-editor-keywords>` gets the output `restore`, and `DocxEditorKeywordsOptions` gets `onRestore`, wired in the same way as `replace` and `onReplace`.

### 7. Catalog keys

| Key                            | `en`                 | `pt-BR`                  |
| ------------------------------ | -------------------- | ------------------------ |
| `keywords.restore`             | Restore keywords     | Voltar às palavras-chave |
| `keywords.countReplaced`       | {count}× replaced    | {count}× substituída     |
| `keywords.summary.restored`    | {count} restored     | {count} restauradas      |
| `keywords.summary.notRestored` | {count} not restored | {count} não restauradas  |

## Risks / Trade-offs

- [Suggesting mode: `acceptedText` may not include the tracked insertion, so the applied `start` would be wrong] → Task 1.1 checks this first with a spec. If `acceptedText` excludes insertions, compute the record from the text that `replaceAcceptedText` matches against, and update the design before more work.
- [Two user edits between two `change` events merge into one window and can overlap an entry that only moved] → The entry becomes `changed` and is refused. The user sees "not restored" and can undo or fix it by hand. No text is lost. Toggles do not have this risk, because the toggle match maps them exactly.
- [A paragraph inserted before an entry could change its `blockId`] → Checked in task 2.1: the new paragraph gets a new id (`#new:N`), and the other paragraphs keep their ids. A spec covers it.
- [Large documents: mapping runs on each change] → The mapping reads only paragraphs that hold an entry, and the text compare is linear. Skip a paragraph whose text string is the same as the stored one.
- [A value equal to its placeholder text, such as `{ a: '{{ a }}' }`] → The entry is both `value` and `raw`. Check `value` first, so the mode is `values` and a restore is a no-op write that the engine reports as unchanged.
- [File size caps] → The restore and the mapping live in `keyword-restore.ts`, so `keyword-replace.ts` stays near 400 lines. `keywords-panel.component.ts` is 304 lines. All stay under the 1000-line cap.

## Migration Plan

All API changes are additions. Hosts that read `DocxKeywordReplaceOutcome` keep working. No rollback step is needed beyond a revert.
