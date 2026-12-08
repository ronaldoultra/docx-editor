// `insertTemplateMarker` with a position (`report-template-designer` "Insert a field marker at
// a position").

import { describe, expect, test } from 'bun:test';
import { readFileSync } from 'node:fs';
import { openTreeSession, type TreeDocxSession } from '../../binding/tree-session.ts';
import type { EditorCommand, EditorPointPosition, ExecResult } from '../../contracts/editor.ts';
import type { SemanticSelection } from '../../layout/semantic-interaction.ts';
import { canonicalOoxmlFingerprint } from '../../store/package/ooxml-serialize.ts';
import type { StoryScope } from '../../store/store/tree-package-store.ts';
import { isContentControlEditorCommand, runContentControlCommand } from '../content-controls.ts';
import type { PaginatedSurface } from '../paginated-surface-contract.ts';
import { createTemplateDesigner, type TemplateDesigner } from '../template-designer.ts';

const FIXTURE = new URL(
  '../../template/__tests__/fixtures/template-sales-by-date.docx',
  import.meta.url
);

const BODY_PART = '/word/document.xml';
const SALE_ROW = '/word/document.xml#0.0.0.3.1.1.1.0.1.1'; // "[NUMERO]", in `vendas`
const HEADING = '/word/document.xml#0.0.1'; // "Formas de pagamento", at the root

interface Harness {
  readonly session: TreeDocxSession;
  readonly designer: TemplateDesigner;
  selection(): SemanticSelection;
  select(paragraphId: string, offset: number): void;
  fingerprint(): string;
}

/** A real tree session behind a surface with only what the designer and its commands read. */
async function harness(): Promise<Harness> {
  const opened = openTreeSession(new Uint8Array(readFileSync(FIXTURE)));
  if (!opened.ok) throw new Error(`open failed: ${opened.reason}`);
  const session = opened.session;
  const story: StoryScope = { kind: 'body' };
  let selection: SemanticSelection = {
    anchor: { paragraphId: HEADING, offset: 0 },
    head: { paragraphId: HEADING, offset: 0 },
  };
  const surface = {
    session,
    state: () => ({ selection }),
    storyScope: () => story,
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
  const designer = await createTemplateDesigner({ surface, exec });
  return {
    session,
    designer,
    selection: () => selection,
    select(paragraphId, offset) {
      selection = { anchor: { paragraphId, offset }, head: { paragraphId, offset } };
    },
    fingerprint: () => canonicalOoxmlFingerprint(session.part()),
  };
}

const at = (paragraphId: string, offset: number): EditorPointPosition => ({
  part: BODY_PART,
  paragraphId,
  offset,
});

const NOTA = { kind: 'field', path: 'dias[].vendas[].NOTA' } as const;

describe('insertTemplateMarker at a position', () => {
  test('a field in a cell of the vendas band is the same control as a click insert', async () => {
    const clicked = await harness();
    clicked.select(SALE_ROW, 8);
    expect(clicked.designer.insertTemplateMarker(NOTA)).toEqual({
      ok: true,
      changed: true,
      path: 'NOTA',
    });

    const dropped = await harness();
    const before = dropped.fingerprint();
    expect(dropped.designer.insertTemplateMarker(NOTA, at(SALE_ROW, 8))).toEqual({
      ok: true,
      changed: true,
      path: 'NOTA',
    });
    expect(dropped.fingerprint()).toBe(clicked.fingerprint());
    // The caret is after the new field, as after a click insert.
    expect(dropped.selection()).toEqual(clicked.selection());
    expect(dropped.selection().head.paragraphId).toBe(SALE_ROW);

    // One undo removes the control.
    expect(dropped.session.undo()).not.toBeUndefined();
    expect(dropped.fingerprint()).toBe(before);
  });

  test('a refused drop check keeps the document and the selection', async () => {
    const h = await harness();
    const before = h.fingerprint();
    const selection = h.selection();
    const result = h.designer.insertTemplateMarker(
      { kind: 'field', path: 'dias[].DTACOMP' },
      at(SALE_ROW, 0)
    );
    expect(result).toMatchObject({ ok: false, code: 'out-of-scope' });
    expect(h.fingerprint()).toBe(before);
    expect(h.selection()).toBe(selection);
  });

  test('a refused insert after the selection moved puts the selection back', async () => {
    const h = await harness();
    const before = h.fingerprint();
    const selection = h.selection();
    // A keyword passes the site check, then the insert refuses it at the position.
    const result = h.designer.insertTemplateMarker(
      { kind: 'keyword', path: 'dias[].DTACOMP' },
      at(SALE_ROW, 0)
    );
    expect(result).toMatchObject({ ok: false, code: 'out-of-scope' });
    expect(h.fingerprint()).toBe(before);
    expect(h.selection()).toBe(selection);
  });

  test('a position inside another field: locked, and nothing changes', async () => {
    const h = await harness();
    const before = h.fingerprint();
    const selection = h.selection();
    expect(h.designer.insertTemplateMarker(NOTA, at(SALE_ROW, 3))).toMatchObject({
      ok: false,
      code: 'locked',
    });
    expect(h.fingerprint()).toBe(before);
    expect(h.selection()).toBe(selection);
  });
});
