// `insertTemplateMarker` of the template designer (`report-template-designer` §3.3): the
// scenarios of "Insert a field marker" and "Insert a keyword marker".

import { describe, expect, test } from 'bun:test';
import { readFileSync } from 'node:fs';
import { openTreeSession, type TreeDocxSession } from '../../binding/tree-session.ts';
import type { EditorCommand, ExecResult } from '../../contracts/editor.ts';
import type { SemanticSelection } from '../../layout/semantic-interaction.ts';
import {
  contentControlPropertiesOf,
  contentControlsIn,
} from '../../store/package/content-control-nodes.ts';
import { paragraphTextOf } from '../../store/store/paragraph-model-text.ts';
import { isContentControlEditorCommand, runContentControlCommand } from '../content-controls.ts';
import type { PaginatedSurface } from '../paginated-surface-contract.ts';
import { keepPromptsWhole, promptRemoval, promptsIn } from '../surface-prompt-deletion.ts';
import { storyScopeOfNodeId } from '../surface-scope.ts';
import { writtenPathAt } from '../template-designer-paths.ts';
import { createTemplateDesigner, type TemplateDesignerHost } from '../template-designer.ts';

const FIXTURE = new URL(
  '../../template/__tests__/fixtures/template-sales-by-date.docx',
  import.meta.url
);

/** The paragraph ids of the fixture body, as `openTreeSession` numbers them. */
const DATE_ROW = '/word/document.xml#0.0.0.3.1.0.1.1'; // "Data: [DTACOMP]", in `dias`
const SALE_ROW = '/word/document.xml#0.0.0.3.1.1.1.0.1.1'; // "[NUMERO]", in `vendas`
const HEADING = '/word/document.xml#0.0.1'; // "Formas de pagamento", at the root

interface Harness {
  readonly session: TreeDocxSession;
  readonly host: TemplateDesignerHost;
  select(paragraphId: string, start: number, end?: number): void;
  text(paragraphId: string): string | null;
  /** The tag and alias of each control in the body, in document order. */
  controls(): { tag: string | undefined; alias: string | undefined; type: string }[];
}

/**
 * A real tree session behind a surface with only what the designer and the content control
 * commands read. `replaceText` at a caret inserts the text, as the surface's paste lane does.
 */
function harness(): Harness {
  const opened = openTreeSession(new Uint8Array(readFileSync(FIXTURE)));
  if (!opened.ok) throw new Error(`open failed: ${opened.reason}`);
  const session = opened.session;
  let selection: SemanticSelection = {
    anchor: { paragraphId: HEADING, offset: 0 },
    head: { paragraphId: HEADING, offset: 0 },
  };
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
    if (isContentControlEditorCommand(command)) {
      return runContentControlCommand(command, surface, 'edit');
    }
    if (command.type !== 'replaceText') throw new Error(`unexpected ${command.type}`);
    const { anchor, head } = selection;
    if (anchor.paragraphId !== head.paragraphId || anchor.offset !== head.offset) {
      throw new Error('the harness replaces text at a caret only');
    }
    const scope = storyScopeOfNodeId(session, head.paragraphId, { kind: 'body' });
    const result = session.applyTreeOps(
      [
        {
          op: 'insertText',
          paragraphId: head.paragraphId,
          offset: head.offset,
          text: command.text,
        },
      ],
      null,
      null,
      scope
    );
    return result.rejected
      ? { ok: false, code: 'unsupported', reason: result.reason ?? 'rejected' }
      : { ok: true, changed: result.committed };
  };

  return {
    session,
    host: { surface, exec },
    select(paragraphId, start, end = start) {
      selection = {
        anchor: { paragraphId, offset: start },
        head: { paragraphId, offset: end },
      };
    },
    text: (paragraphId) => paragraphTextOf(session.part(), paragraphId),
    controls: () =>
      contentControlsIn(session.part().root).map((entry) => {
        const properties = contentControlPropertiesOf(entry.node);
        return {
          tag: properties.tag,
          alias: properties.alias,
          type: properties.type,
          lock: properties.lock,
        };
      }),
  };
}

describe('writtenPathAt', () => {
  const valid = () => true;
  test('a key of the scope is written relative, a root key with $. inside a list', () => {
    expect(writtenPathAt('dias[].vendas[].TOTAL', 'dias[].vendas[]', valid)).toMatchObject({
      ok: true,
      path: 'TOTAL',
      list: false,
    });
    expect(writtenPathAt('company', 'dias[]', valid)).toMatchObject({ path: '$.company' });
    expect(writtenPathAt('$.company', 'dias[]', valid)).toMatchObject({ path: '$.company' });
    expect(writtenPathAt('$.company', '', valid)).toMatchObject({ path: 'company' });
    expect(writtenPathAt('dias[].vendas[]', 'dias[]', valid)).toMatchObject({
      path: 'vendas',
      list: true,
    });
  });

  test('a key of an outer or a deeper list is out of scope', () => {
    expect(writtenPathAt('dias[].DTACOMP', 'dias[].vendas[]', valid)).toMatchObject({
      ok: false,
      code: 'out-of-scope',
    });
    expect(writtenPathAt('dias[].vendas[].TOTAL', 'dias[]', valid)).toMatchObject({
      code: 'out-of-scope',
    });
  });

  test('a malformed key is an invalid path', () => {
    expect(writtenPathAt('$.dias[].x', 'dias[]', valid)).toMatchObject({ code: 'invalid-path' });
    expect(writtenPathAt('dias[]x', '', valid)).toMatchObject({ code: 'invalid-path' });
    expect(writtenPathAt('total+tax', '', () => false)).toMatchObject({ code: 'invalid-path' });
  });
});

describe('insertTemplateMarker: field', () => {
  test('text goes before and after a locked field, and not inside it', async () => {
    const h = harness();
    h.select(DATE_ROW, 0);
    const designer = await createTemplateDesigner(h.host);
    expect(designer.insertTemplateMarker({ kind: 'field', path: '$.company' }).ok).toBe(true);
    const type = (offset: number, text: string) =>
      h.session.applyTreeOps(
        [{ op: 'insertText', paragraphId: DATE_ROW, offset, text }],
        null,
        null
      );
    expect(type('company'.length, '!').rejected).toBe(false);
    expect(type(0, '>').rejected).toBe(false);
    expect(h.text(DATE_ROW)).toBe('>company!Data: [DTACOMP]');
    // Inside the field the content lock refuses the text, and the prompt stays.
    expect(type(3, 'x')).toMatchObject({ rejected: true, reason: 'locked' });
    expect(h.text(DATE_ROW)).toBe('>company!Data: [DTACOMP]');
  });

  test('a press selects a locked field whole, and the next press deletes it', async () => {
    const h = harness();
    h.select(DATE_ROW, 0);
    const designer = await createTemplateDesigner(h.host);
    expect(designer.insertTemplateMarker({ kind: 'field', path: '$.company' }).ok).toBe(true);
    const end = 'company'.length;
    // Backspace after the field reaches only its prompt: the press selects it, not one letter.
    const press = keepPromptsWhole(
      h.session.part(),
      {
        ops: [{ op: 'deleteText', paragraphId: DATE_ROW, start: end - 1, end }],
        collapseTo: { paragraphId: DATE_ROW, offset: end - 1 },
      },
      false
    );
    expect(press).toMatchObject({ kind: 'reached', prompt: { start: 0, end } });
    // With the prompt selected, the press removes the whole field.
    const prompt = promptsIn(h.session.part(), DATE_ROW)[0]!;
    const removal = promptRemoval(prompt, false, 'backward')!;
    expect(removal).not.toBeNull();
    expect(h.session.applyTreeOps(removal.ops, null, null).rejected).toBe(false);
    expect(h.text(DATE_ROW)).toBe('Data: [DTACOMP]');
    // A lock that forbids removal keeps the field.
    expect(promptRemoval({ ...prompt, removalLocked: true }, false, 'backward')).toBeNull();
  });

  test('a field at the caret inside a list is an empty plain text control', async () => {
    const h = harness();
    h.select(DATE_ROW, 0);
    const designer = await createTemplateDesigner(h.host);
    const before = h.controls().length;
    const result = designer.insertTemplateMarker({ kind: 'field', path: '$.company' });
    expect(result).toEqual({ ok: true, changed: true, path: '$.company' });
    const controls = h.controls();
    expect(controls.length).toBe(before + 1);
    const inserted = controls.find((control) => control.tag === 'dx:field:$.company');
    // The content is locked, so typing cannot change the prompt.
    expect(inserted).toMatchObject({
      type: 'plainText',
      alias: '$.company',
      lock: 'contentLocked',
    });
    // The control is empty: it holds only its prompt, the field name, before the row text,
    // which is unchanged.
    const text = h.text(DATE_ROW)!;
    expect(text).toBe('companyData: [DTACOMP]');
    const entry0 = designer.templateMarkers().find((marker) => marker.path === '$.company')!;
    expect(entry0.selection).toMatchObject({ anchor: { offset: 0 } });
    expect(entry0.selection!.head.offset).toBe(text.length - 'Data: [DTACOMP]'.length);
    // The caret is after the field, where typing continues.
    const after = { paragraphId: DATE_ROW, offset: 'company'.length };
    expect(h.host.surface!.state().selection).toEqual({ anchor: after, head: after });
    // The new marker is in the outline, in the `dias[]` scope.
    const entry = designer.templateMarkers().find((marker) => marker.path === '$.company');
    expect(entry).toMatchObject({ kind: 'field', level: 'inline', scope: 'dias[]' });
  });

  test('a selection inside one paragraph is wrapped, with the title from the host', async () => {
    const h = harness();
    h.select(HEADING, 0, 'Formas'.length);
    const designer = await createTemplateDesigner(h.host, {
      title: (kind, path) => `Campo: ${path} (${kind})`,
    });
    expect(designer.insertTemplateMarker({ kind: 'field', path: 'title' })).toMatchObject({
      ok: true,
      path: 'title',
    });
    expect(h.text(HEADING)).toBe('Formas de pagamento');
    expect(h.controls().find((control) => control.tag === 'dx:field:title')).toMatchObject({
      alias: 'Campo: title (field)',
    });
    const entry = designer.templateMarkers().find((marker) => marker.path === 'title');
    const range = entry?.selection;
    expect(range?.head.offset).toBe('Formas'.length);
  });

  test('a path outside the scope is refused and the document does not change', async () => {
    const h = harness();
    h.select(SALE_ROW, 0);
    const designer = await createTemplateDesigner(h.host);
    const before = h.session.currentPackage();
    const result = designer.insertTemplateMarker({ kind: 'field', path: 'dias[].DTACOMP' });
    expect(result).toMatchObject({ ok: false, code: 'out-of-scope' });
    expect(h.session.currentPackage()).toBe(before);
  });

  test('a list key is not inserted as a field', async () => {
    const h = harness();
    const designer = await createTemplateDesigner(h.host);
    expect(designer.insertTemplateMarker({ kind: 'field', path: 'formas[]' })).toMatchObject({
      ok: false,
      code: 'invalid-level',
    });
  });

  test('no surface is refused with no-document', async () => {
    const designer = await createTemplateDesigner({
      surface: null,
      exec: () => ({ ok: true, changed: false }),
    });
    expect(designer.insertTemplateMarker({ kind: 'field', path: 'title' })).toMatchObject({
      ok: false,
      code: 'no-document',
    });
  });
});

describe('insertTemplateMarker: keyword', () => {
  test('a keyword in the root scope is the text {{ path }} at the caret', async () => {
    const h = harness();
    h.select(HEADING, 0);
    const designer = await createTemplateDesigner(h.host);
    expect(designer.insertTemplateMarker({ kind: 'keyword', path: 'title' })).toMatchObject({
      ok: true,
      path: 'title',
    });
    expect(h.text(HEADING)).toBe('{{ title }}Formas de pagamento');
    const entry = designer
      .templateMarkers()
      .find((marker) => marker.kind === 'keyword' && marker.path === 'title');
    expect(entry).toBeDefined();
  });

  test('a keyword follows the same scope rule', async () => {
    const h = harness();
    h.select(SALE_ROW, 0);
    const designer = await createTemplateDesigner(h.host);
    expect(designer.insertTemplateMarker({ kind: 'keyword', path: 'company' })).toMatchObject({
      ok: true,
      path: '$.company',
    });
    expect(h.text(SALE_ROW)).toBe('{{ $.company }}[NUMERO]');
    expect(
      designer.insertTemplateMarker({ kind: 'keyword', path: 'dias[].DTACOMP' })
    ).toMatchObject({ ok: false, code: 'out-of-scope' });
  });
});
