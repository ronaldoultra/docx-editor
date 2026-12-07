// Live validation reuses the walks of earlier revisions (`report-designer-priorities` design
// D1), and must still give the problems of a validation from the start
// (`report-template-designer`, requirement "Validation cost", scenario "Same result as a full
// validation"). After each edit of a series, this test compares the live result with
// `validateTemplatePackage` over a copy of the same revision: the copy shares no object with
// the open document, so no cache can answer for it.

import { describe, expect, test } from 'bun:test';
import { readFileSync } from 'node:fs';
import { openTreeSession, type TreeDocxSession } from '../../binding/tree-session.ts';
import type { EditorCommand, ExecResult } from '../../contracts/editor.ts';
import type { SemanticSelection } from '../../layout/semantic-interaction.ts';
import { paragraphTextOf } from '../../store/store/paragraph-model-text.ts';
import type { TreeDocOp } from '../../store/store/tree-op-types.ts';
import { validateTemplatePackage } from '../../template/template-validate.ts';
import { isContentControlEditorCommand, runContentControlCommand } from '../content-controls.ts';
import type { PaginatedSurface } from '../paginated-surface-contract.ts';
import { createTemplateDesigner, type TemplateDesigner } from '../template-designer.ts';

const FIXTURES = new URL('../../template/__tests__/fixtures/', import.meta.url);
const SCHEMA = JSON.parse(
  readFileSync(new URL('sales-by-date.schema.json', FIXTURES), 'utf8')
) as unknown;

interface Harness {
  readonly session: TreeDocxSession;
  readonly designer: TemplateDesigner;
  select(selection: SemanticSelection): void;
}

async function salesHarness(): Promise<Harness> {
  const bytes = new Uint8Array(readFileSync(new URL('template-sales-by-date.docx', FIXTURES)));
  const opened = openTreeSession(bytes);
  if (!opened.ok) throw new Error(`open failed: ${opened.reason}`);
  const session = opened.session;
  const caret = { paragraphId: session.paragraphIds()[0]!, offset: 0 };
  let selection: SemanticSelection = { anchor: caret, head: caret };
  const surface = {
    session,
    state: () => ({ selection }),
    setSelection: (next: SemanticSelection) => {
      selection = next;
    },
    flushPendingInput: () => {},
    layout: () => ({}),
  } as unknown as PaginatedSurface;
  const exec = (command: EditorCommand): ExecResult => {
    if (!isContentControlEditorCommand(command)) throw new Error(`unexpected ${command.type}`);
    return runContentControlCommand(command, surface, 'edit');
  };
  const designer = await createTemplateDesigner({ surface, exec }, { validationDelayMs: 0 });
  return {
    session,
    designer,
    select: (next) => {
      selection = next;
    },
  };
}

function apply(session: TreeDocxSession, op: TreeDocOp): void {
  const result = session.applyTreeOps([op], null, null);
  if (result.rejected) throw new Error(`edit refused: ${result.reason}`);
}

/** The live problems equal those of a validation from the start of the same revision. */
async function expectSameAsFullValidation(h: Harness): Promise<number> {
  const pkg = h.session.currentPackage();
  const live = await h.designer.validateOpenTemplate(SCHEMA);
  expect(h.session.currentPackage()).toBe(pkg);
  const full = validateTemplatePackage(structuredClone(pkg), SCHEMA);
  const problems = live!.problems.map(({ selection: _selection, ...problem }) => problem);
  expect(problems).toEqual(full.problems.map((problem) => ({ ...problem })));
  expect(h.designer.templateMarkers().filter((entry) => entry.kind !== 'invalid')).toHaveLength(
    full.markers.length
  );
  return problems.length;
}

describe('live validation after a series of edits', () => {
  test('type, delete, wrap, and retag give the problems of a full validation', async () => {
    const h = await salesHarness();
    const first = h.session.paragraphIds()[0]!;
    await expectSameAsFullValidation(h);

    // Type a keyword that the schema does not know, so a problem appears.
    apply(h.session, { op: 'insertText', paragraphId: first, offset: 0, text: '{{ numero }} ' });
    expect(await expectSameAsFullValidation(h)).toBeGreaterThan(0);

    // Delete part of it: the rest is no keyword, but an invalid one.
    apply(h.session, { op: 'deleteText', paragraphId: first, start: 0, end: 3 });
    await expectSameAsFullValidation(h);

    // Wrap the first paragraph as a condition.
    const length = paragraphTextOf(h.session.part(), first)!.length;
    h.select({
      anchor: { paragraphId: first, offset: 0 },
      head: { paragraphId: first, offset: length },
    });
    const wrapped = h.designer.wrapTemplateMarker({ kind: 'if', path: 'hasDiscount' });
    expect(wrapped.ok).toBe(true);
    await expectSameAsFullValidation(h);

    // Retag a field in a list to a path that does not parse.
    const field = h.designer
      .templateMarkers()
      .find((entry) => entry.kind === 'field' && entry.parentList !== null);
    expect(field).toBeDefined();
    expect(h.designer.retagTemplateMarker(field!, { path: 'total+tax' }).ok).toBe(true);
    await expectSameAsFullValidation(h);

    // Retag a list, which changes the scope of every marker inside it.
    const list = h.designer.templateMarkers().find((entry) => entry.kind === 'list');
    expect(h.designer.retagTemplateMarker(list!, { path: 'days' }).ok).toBe(true);
    await expectSameAsFullValidation(h);
  });
});
