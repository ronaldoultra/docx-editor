// `templateDropCheck` of the template designer (`report-template-designer` "Check a drop
// position for a catalog entry" and "Drop check refusals").

import { describe, expect, test } from 'bun:test';
import { readFileSync } from 'node:fs';
import { openTreeSession } from '../../binding/tree-session.ts';
import type { EditorCommand, EditorPointPosition, ExecResult } from '../../contracts/editor.ts';
import type { SemanticSelection } from '../../layout/semantic-interaction.ts';
import type { StoryScope } from '../../store/store/tree-package-store.ts';
import { fieldCatalog } from '../../template/template-catalog.ts';
import { readTemplateSchema } from '../../template/template-schema.ts';
import type { PaginatedSurface } from '../paginated-surface-contract.ts';
import type { TemplateDropResult } from '../template-designer-drop.ts';
import { createTemplateDesigner, type TemplateDesigner } from '../template-designer.ts';

const FIXTURE = new URL(
  '../../template/__tests__/fixtures/template-sales-by-date.docx',
  import.meta.url
);

const BODY_PART = '/word/document.xml';
const DATE_ROW = '/word/document.xml#0.0.0.3.1.0.1.1'; // "Data: [DTACOMP]", in `dias`
const SALE_ROW = '/word/document.xml#0.0.0.3.1.1.1.0.1.1'; // "[NUMERO]", in `vendas`
const HEADING = '/word/document.xml#0.0.1'; // "Formas de pagamento", at the root

const CATALOG = fieldCatalog(
  readTemplateSchema({
    version: 1,
    fields: {
      empresa: { type: 'text' },
      'dias[].DTACOMP': { type: 'date', pattern: 'dd/MM/yyyy' },
      'dias[].vendas[].NUMERO': { type: 'text' },
      'dias[].vendas[].TOTAL': { type: 'currency', currency: 'BRL' },
    },
  }).schema!
);

interface Harness {
  readonly designer: TemplateDesigner;
  selection(): SemanticSelection;
  revision(): number;
  setStory(scope: StoryScope): void;
}

/** A real tree session behind a surface with only what the drop check reads. */
async function harness(): Promise<Harness> {
  const opened = openTreeSession(new Uint8Array(readFileSync(FIXTURE)));
  if (!opened.ok) throw new Error(`open failed: ${opened.reason}`);
  const session = opened.session;
  let story: StoryScope = { kind: 'body' };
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
  } as unknown as PaginatedSurface;
  const exec = (command: EditorCommand): ExecResult => {
    throw new Error(`unexpected ${command.type}`);
  };
  const designer = await createTemplateDesigner({ surface, exec }, { catalog: () => CATALOG });
  return {
    designer,
    selection: () => selection,
    revision: () => session.packageRevision(),
    setStory(scope) {
      story = scope;
    },
  };
}

const at = (paragraphId: string, offset: number): EditorPointPosition => ({
  part: BODY_PART,
  paragraphId,
  offset,
});

/** Run a check and confirm that it changed neither the selection nor the package. */
function check(
  h: Harness,
  entry: { key: string; kind: 'field' | 'list' },
  position: EditorPointPosition
): TemplateDropResult {
  const selection = h.selection();
  const revision = h.revision();
  const result = h.designer.templateDropCheck(entry, position);
  expect(h.selection()).toBe(selection);
  expect(h.revision()).toBe(revision);
  return result;
}

function expectRefused(result: TemplateDropResult, code: string): void {
  expect(result.ok).toBe(false);
  if (!result.ok) expect(result.code).toBe(code);
}

describe('templateDropCheck', () => {
  test('a field in the scope of its list is valid, with its written path', async () => {
    const h = await harness();
    const result = check(h, { key: 'dias[].vendas[].TOTAL', kind: 'field' }, at(SALE_ROW, 0));
    expect(result).toEqual({ ok: true, path: 'TOTAL' });
  });

  test('a root field inside a list writes the path with $.', async () => {
    const h = await harness();
    const result = check(h, { key: 'empresa', kind: 'field' }, at(SALE_ROW, 8));
    expect(result).toEqual({ ok: true, path: '$.empresa' });
  });

  test('a field of an outer list in the vendas band: out-of-scope', async () => {
    const h = await harness();
    expectRefused(
      check(h, { key: 'dias[].DTACOMP', kind: 'field' }, at(SALE_ROW, 0)),
      'out-of-scope'
    );
  });

  test('a position inside another field: locked', async () => {
    const h = await harness();
    expectRefused(check(h, { key: 'empresa', kind: 'field' }, at(SALE_ROW, 3)), 'locked');
  });

  test('a paragraph that is not in the document: notFound', async () => {
    const h = await harness();
    const missing = at('/word/document.xml#9.9.9', 0);
    expectRefused(check(h, { key: 'empresa', kind: 'field' }, missing), 'notFound');
  });

  test('an offset past the end of the paragraph: notFound', async () => {
    const h = await harness();
    expectRefused(check(h, { key: 'empresa', kind: 'field' }, at(HEADING, 999)), 'notFound');
  });

  test('a body position while a header is the active story: notFound', async () => {
    const h = await harness();
    h.setStory({ kind: 'headerFooter', rId: 'rId9' });
    expectRefused(check(h, { key: 'empresa', kind: 'field' }, at(HEADING, 0)), 'notFound');
  });

  test('a list in the scope of its parent list is valid', async () => {
    const h = await harness();
    const result = check(h, { key: 'dias[].vendas', kind: 'list' }, at(DATE_ROW, 0));
    expect(result).toEqual({ ok: true, path: 'vendas' });
  });

  test('a field entry dropped as a list: not-a-list', async () => {
    const h = await harness();
    expectRefused(check(h, { key: 'empresa', kind: 'list' }, at(HEADING, 0)), 'not-a-list');
  });

  test('a list inside an inline control: no-table-here', async () => {
    const h = await harness();
    expectRefused(
      check(h, { key: 'dias[].vendas', kind: 'list' }, at(DATE_ROW, 9)),
      'no-table-here'
    );
  });
});
