// Markers in text boxes in the template designer (`report-designer-textbox-fields` task 2.1,
// design D3): a caret or a position in a text box takes the list scope, the locks, and the
// drop check of the paragraph that anchors the box, and the outline lists a box marker at
// the place of that anchor.

import { describe, expect, test } from 'bun:test';
import { openTreeSession, type TreeDocxSession } from '../../binding/tree-session.ts';
import type { EditorCommand, EditorPointPosition, ExecResult } from '../../contracts/editor.ts';
import type { SemanticSelection } from '../../layout/semantic-interaction.ts';
import {
  contentControlPropertiesOf,
  contentControlsIn,
} from '../../store/package/content-control-nodes.ts';
import type { OoxmlNode } from '../../store/package/ooxml-tree.ts';
import { canonicalOoxmlFingerprint } from '../../store/package/ooxml-tree.ts';
import { paragraphTextOf } from '../../store/store/paragraph-model-text.ts';
import {
  fieldParagraph,
  p,
  run,
  sdt,
  templateDocxBytes,
  textboxRun,
  type TemplateDocxParts,
} from '../../template/__tests__/template-docx.ts';
import { isContentControlEditorCommand, runContentControlCommand } from '../content-controls.ts';
import type { PaginatedSurface } from '../paginated-surface-contract.ts';
import { createTemplateDesigner, type TemplateDesigner } from '../template-designer.ts';

const BODY_PART = '/word/document.xml';

interface Harness {
  readonly session: TreeDocxSession;
  readonly designer: TemplateDesigner;
  selection(): SemanticSelection;
  /** The id of the first paragraph whose text is `text`, in document order. */
  id(text: string): string;
  caret(paragraphId: string, offset: number): void;
  at(paragraphId: string, offset: number): EditorPointPosition;
  /** The tag and lock of each control of the body, in document order. */
  controls(): [string | undefined, string | undefined][];
  fingerprint(): string;
}

function paragraphsIn(node: OoxmlNode, into: OoxmlNode[] = []): OoxmlNode[] {
  if (node.kind === 'paragraph') into.push(node);
  if (node.kind !== 'textValue') for (const child of node.children) paragraphsIn(child, into);
  return into;
}

/**
 * A real tree session behind a surface with only what the designer and the content control
 * commands read. The live copy of each text box comes before its fallback copy in the tree,
 * so `id` finds the paragraph that the person sees and edits.
 */
async function harness(parts: TemplateDocxParts): Promise<Harness> {
  const opened = openTreeSession(templateDocxBytes(parts));
  if (!opened.ok) throw new Error(`open failed: ${opened.reason}`);
  const session = opened.session;
  const first = paragraphsIn(session.part().root)[0]!.id;
  let selection: SemanticSelection = {
    anchor: { paragraphId: first, offset: 0 },
    head: { paragraphId: first, offset: 0 },
  };
  const surface = {
    session,
    state: () => ({ selection }),
    storyScope: () => ({ kind: 'body' }),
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
    id(text) {
      const found = paragraphsIn(session.part().root).find(
        (paragraph) => paragraphTextOf(session.part(), paragraph.id) === text
      );
      if (!found) throw new Error(`no paragraph "${text}"`);
      return found.id;
    },
    caret(paragraphId, offset) {
      selection = { anchor: { paragraphId, offset }, head: { paragraphId, offset } };
    },
    at: (paragraphId, offset) => ({ part: BODY_PART, paragraphId, offset }),
    controls: () =>
      contentControlsIn(session.part().root).map((entry) => {
        const properties = contentControlPropertiesOf(entry.node);
        return [properties.tag, properties.lock];
      }),
    fingerprint: () => canonicalOoxmlFingerprint(session.part()),
  };
}

/** A body paragraph with the text `anchor` that anchors a text box with `story`. */
const boxParagraph = (anchor: string, story: string, docPrId = 7) =>
  p(run(anchor) + textboxRun(story, { docPrId }));

describe('a caret in a text box', () => {
  test('a field typed into a body text box is a locked control, and one undo removes it', async () => {
    const h = await harness({ body: boxParagraph('Anchor', p(run('Name: '))) + p(run('End')) });
    const box = h.id('Name: ');
    expect(
      h.designer.scopeAt({
        anchor: { paragraphId: box, offset: 6 },
        head: { paragraphId: box, offset: 6 },
      })
    ).toBe('');
    h.caret(box, 6);
    const before = h.fingerprint();

    const result = h.designer.insertTemplateMarker({ kind: 'field', path: 'company' });

    expect(result).toEqual({ ok: true, changed: true, path: 'company' });
    expect(h.controls()).toEqual([['dx:field:company', 'contentLocked']]);
    // The control is in the box paragraph, not in the anchor paragraph.
    expect(h.designer.templateMarkers()[0]?.selection?.anchor).toEqual({
      paragraphId: box,
      offset: 6,
    });
    expect(h.selection().head).toEqual({ paragraphId: box, offset: 6 + 'company'.length });

    expect(h.session.undo()).not.toBeUndefined();
    expect(h.fingerprint()).toBe(before);
    expect(h.session.canUndo()).toBe(false);
  });

  test('a box in a list prototype takes the scope of its anchor', async () => {
    const h = await harness({
      body: sdt('dx:list:items', boxParagraph('Item', p(run('SKU ')))) + p(run('Total')),
    });
    const box = h.id('SKU ');
    h.caret(box, 4);
    expect(h.designer.scopeAt()).toBe('items[]');

    expect(h.designer.insertTemplateMarker({ kind: 'field', path: 'items[].sku' })).toEqual({
      ok: true,
      changed: true,
      path: 'sku',
    });
    expect(h.designer.insertTemplateMarker({ kind: 'field', path: 'company' })).toMatchObject({
      ok: true,
      path: '$.company',
    });
    expect(h.controls().map(([tag]) => tag)).toEqual([
      'dx:list:items',
      'dx:field:sku',
      'dx:field:$.company',
    ]);
  });

  test('a box outside every list refuses a list item field with out-of-scope', async () => {
    const h = await harness({ body: boxParagraph('Anchor', p(run('SKU '))) });
    h.caret(h.id('SKU '), 4);
    const before = h.fingerprint();
    expect(h.designer.insertTemplateMarker({ kind: 'field', path: 'items[].sku' })).toMatchObject({
      ok: false,
      code: 'out-of-scope',
    });
    expect(h.fingerprint()).toBe(before);
  });
});

describe('the drop check in a text box', () => {
  test('a position in a box uses the scope of its anchor', async () => {
    const h = await harness({
      body:
        boxParagraph('Top', p(run('Head box'))) +
        sdt('dx:list:items', boxParagraph('Item', p(run('Band box')), 8)),
    });
    const head = h.at(h.id('Head box'), 4);
    const band = h.at(h.id('Band box'), 4);
    const field = (key: string) => ({ key, kind: 'field' as const });

    expect(h.designer.templateDropCheck(field('company'), head)).toEqual({
      ok: true,
      path: 'company',
    });
    expect(h.designer.templateDropCheck(field('items[].sku'), head)).toMatchObject({
      ok: false,
      code: 'out-of-scope',
    });
    expect(h.designer.templateDropCheck(field('items[].sku'), band)).toEqual({
      ok: true,
      path: 'sku',
    });
    expect(h.designer.templateDropCheck(field('company'), band)).toEqual({
      ok: true,
      path: '$.company',
    });
  });

  test('a box anchored in a locked control refuses the drop with locked', async () => {
    const locked = '<w:lock w:val="sdtContentLocked"/>';
    const h = await harness({
      body: sdt('dx:if:show', boxParagraph('Anchor', p(run('Locked box'))), locked),
    });
    const at = h.at(h.id('Locked box'), 2);
    const before = h.fingerprint();
    expect(h.designer.templateDropCheck({ key: 'company', kind: 'field' }, at)).toMatchObject({
      ok: false,
      code: 'locked',
    });
    expect(h.designer.insertTemplateMarker({ kind: 'field', path: 'company' }, at)).toMatchObject({
      ok: false,
      code: 'locked',
    });
    expect(h.fingerprint()).toBe(before);
  });

  test('a drop in a box inserts the field there', async () => {
    const h = await harness({ body: boxParagraph('Anchor', p(run('Name: '))) });
    const box = h.id('Name: ');
    const result = h.designer.insertTemplateMarker(
      { kind: 'field', path: 'company' },
      h.at(box, 6)
    );
    expect(result).toEqual({ ok: true, changed: true, path: 'company' });
    expect(h.designer.templateMarkers()[0]?.selection?.anchor.paragraphId).toBe(box);
  });
});

describe('the outline of text box markers', () => {
  test('a box marker sits at the place of its anchor, and its entry selects the box control', async () => {
    const h = await harness({
      body:
        fieldParagraph('title') +
        boxParagraph('Anchor', fieldParagraph('company')) +
        fieldParagraph('total'),
    });
    const entries = h.designer.templateMarkers();
    expect(entries.map((entry) => [entry.path, entry.story, entry.partName])).toEqual([
      ['title', 'body', BODY_PART],
      ['company', 'body', BODY_PART],
      ['total', 'body', BODY_PART],
    ]);
    const company = entries[1]!;
    const box = h.id('company');
    expect(company.selection).toEqual({
      anchor: { paragraphId: box, offset: 0 },
      head: { paragraphId: box, offset: 'company'.length },
    });
    expect(h.designer.markerAt(company.selection!)?.nodeId).toBe(company.nodeId);
  });

  test('a header box marker carries the header part', async () => {
    const h = await harness({
      body: p(run('Body')),
      headers: [boxParagraph('Header', fieldParagraph('company'))],
    });
    expect(
      h.designer.templateMarkers().map((entry) => [entry.path, entry.story, entry.partName])
    ).toEqual([['company', 'header', '/word/header1.xml']]);
  });
});
