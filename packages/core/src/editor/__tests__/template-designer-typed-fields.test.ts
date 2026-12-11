// `setTypedFields` of the template designer (`report-template-designer`): a `{{ path }}`
// keyword that the person closes by typing becomes an empty `dx:field` control.

import { describe, expect, test } from 'bun:test';
import { readFileSync } from 'node:fs';
import { openTreeSession } from '../../binding/tree-session.ts';
import type { EditorCommand, ExecResult } from '../../contracts/editor.ts';
import type { SemanticSelection } from '../../layout/semantic-interaction.ts';
import {
  contentControlPropertiesOf,
  contentControlsIn,
} from '../../store/package/content-control-nodes.ts';
import { paragraphTextOf } from '../../store/store/paragraph-model-text.ts';
import { isContentControlEditorCommand, runContentControlCommand } from '../content-controls.ts';
import type { PaginatedSurface, SurfaceTypedTextListener } from '../paginated-surface-contract.ts';
import { storyScopeOfNodeId } from '../surface-scope.ts';
import { createTemplateDesigner } from '../template-designer.ts';

const FIXTURE = new URL(
  '../../template/__tests__/fixtures/template-sales-by-date.docx',
  import.meta.url
);

const DATE_ROW = '/word/document.xml#0.0.0.3.1.0.1.1'; // "Data: [DTACOMP]", in `dias`
const HEADING = '/word/document.xml#0.0.1'; // "Formas de pagamento", at the root

/** A tree session behind a surface that types at the caret and reports it, as `type` does. */
function harness() {
  const opened = openTreeSession(new Uint8Array(readFileSync(FIXTURE)));
  if (!opened.ok) throw new Error(`open failed: ${opened.reason}`);
  const session = opened.session;
  let selection: SemanticSelection = {
    anchor: { paragraphId: HEADING, offset: 0 },
    head: { paragraphId: HEADING, offset: 0 },
  };
  let listener: SurfaceTypedTextListener | null = null;
  const surface = {
    session,
    state: () => ({ selection }),
    setSelection: (next: SemanticSelection) => {
      selection = next;
    },
    setTypedTextListener: (next: SurfaceTypedTextListener | null) => {
      listener = next;
    },
    flushPendingInput: () => {},
    layout: () => ({}),
  } as unknown as PaginatedSurface;
  const exec = (command: EditorCommand): ExecResult => {
    if (!isContentControlEditorCommand(command)) throw new Error(`unexpected ${command.type}`);
    return runContentControlCommand(command, surface, 'edit');
  };
  const caret = (paragraphId: string, offset: number) => {
    selection = { anchor: { paragraphId, offset }, head: { paragraphId, offset } };
  };
  return {
    host: { surface, exec },
    caret,
    selection: () => selection,
    /** Type text at the caret, one commit, then report it. */
    type(text: string) {
      const { paragraphId, offset } = selection.head;
      const scope = storyScopeOfNodeId(session, paragraphId, { kind: 'body' });
      const result = session.applyTreeOps(
        [{ op: 'insertText', paragraphId, offset, text }],
        null,
        null,
        scope
      );
      if (result.rejected) throw new Error(`typing refused: ${result.reason}`);
      caret(paragraphId, offset + text.length);
      listener?.({ paragraphId, offset: offset + text.length, text });
    },
    text: (paragraphId: string) => paragraphTextOf(session.part(), paragraphId),
    fields: () =>
      contentControlsIn(session.part().root)
        .map((entry) => contentControlPropertiesOf(entry.node))
        .filter((properties) => properties.tag?.startsWith('dx:field:')),
  };
}

/** Let the queued conversion run. */
const settle = () => new Promise<void>((resolve) => queueMicrotask(resolve));

describe('setTypedFields', () => {
  test('a typed keyword becomes an empty field with its path', async () => {
    const h = harness();
    const designer = await createTemplateDesigner(h.host);
    expect(designer.setTypedFields(true)).toBe(true);
    const before = h.fields().length;
    h.type('{{ title }');
    await settle();
    expect(h.fields().length).toBe(before);
    h.type('}');
    await settle();
    const fields = h.fields();
    expect(fields.length).toBe(before + 1);
    expect(fields.find((field) => field.tag === 'dx:field:title')).toMatchObject({
      type: 'plainText',
      alias: 'title',
    });
    // The keyword text is gone: the empty field shows its name, then the heading text.
    expect(h.text(HEADING)).toBe('titleFormas de pagamento');
  });

  test('a keyword in a list keeps its relative path', async () => {
    const h = harness();
    const designer = await createTemplateDesigner(h.host);
    designer.setTypedFields(true);
    h.caret(DATE_ROW, 0);
    h.type('{{DTACOMP}}');
    await settle();
    expect(h.fields().some((field) => field.tag === 'dx:field:DTACOMP')).toBe(true);
    expect(h.text(DATE_ROW)).toBe('DTACOMPData: [DTACOMP]');
    // The caret is after the field, so the next character lands beside it.
    expect(h.selection().head).toEqual({ paragraphId: DATE_ROW, offset: 'DTACOMP'.length });
  });

  test('with typed fields off, or after the caret moves, the keyword stays text', async () => {
    const h = harness();
    const designer = await createTemplateDesigner(h.host);
    const before = h.fields().length;
    h.type('{{ title }}');
    await settle();
    expect(h.text(HEADING)).toBe('{{ title }}Formas de pagamento');

    designer.setTypedFields(true);
    h.caret(HEADING, 0);
    h.type('{{ other }}');
    h.caret(HEADING, 0);
    await settle();
    expect(h.fields().length).toBe(before);
    expect(h.text(HEADING)).toBe('{{ other }}{{ title }}Formas de pagamento');

    designer.setTypedFields(false);
    h.caret(HEADING, 0);
    h.type('{{ x }}');
    await settle();
    expect(h.fields().length).toBe(before);
  });

  test('braces that are not a path stay text', async () => {
    const h = harness();
    const designer = await createTemplateDesigner(h.host);
    designer.setTypedFields(true);
    const before = h.fields().length;
    h.type('{{ a b }}');
    await settle();
    expect(h.fields().length).toBe(before);
    expect(h.text(HEADING)).toBe('{{ a b }}Formas de pagamento');
  });
});
