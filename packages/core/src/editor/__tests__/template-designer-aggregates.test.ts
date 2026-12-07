// Aggregates and comparisons in the template designer (`report-designer-priorities` task 3.6):
// "Insert an aggregate marker", "Change a condition", and "Design view labels of new markers".

import { describe, expect, test } from 'bun:test';
import { strToU8, zipSync } from 'fflate';
import { openTreeSession, type TreeDocxSession } from '../../binding/tree-session.ts';
import type { EditorCommand, ExecResult } from '../../contracts/editor.ts';
import type { SemanticSelection } from '../../layout/semantic-interaction.ts';
import {
  contentControlLevelOf,
  contentControlPropertiesOf,
  contentControlsIn,
} from '../../store/package/content-control-nodes.ts';
import { canonicalOoxmlFingerprint } from '../../store/package/ooxml-serialize.ts';
import type { OoxmlNode } from '../../store/package/ooxml-tree.ts';
import { paragraphTextOf } from '../../store/store/paragraph-model-text.ts';
import * as template from '../../template/index.ts';
import { isContentControlEditorCommand, runContentControlCommand } from '../content-controls.ts';
import type { PaginatedSurface } from '../paginated-surface-contract.ts';
import { templateDesignView } from '../template-designer-design-view.ts';
import {
  createTemplateDesigner,
  type TemplateDesigner,
  type TemplateDesignerResult,
  type TemplateOutlineEntry,
} from '../template-designer.ts';

const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';

const p = (text: string) => `<w:p><w:r><w:t xml:space="preserve">${text}</w:t></w:r></w:p>`;
const sdt = (tag: string, content: string) =>
  `<w:sdt><w:sdtPr><w:tag w:val="${tag.replaceAll('"', '&quot;')}"/><w:richText/></w:sdtPr>` +
  `<w:sdtContent>${content}</w:sdtContent></w:sdt>`;
const inline = (tag: string, text: string) =>
  `<w:p>${sdt(tag, `<w:r><w:t>${text}</w:t></w:r>`)}</w:p>`;

/** An intro, a `dias` band, a field, a condition, and a condition that does not parse. */
const BODY =
  p('Intro') +
  sdt('dx:list:dias', p('Day line')) +
  inline('dx:field:empresa', 'company') +
  inline('dx:if:valor', 'negative') +
  inline('dx:unless:status="ABERTA', 'open');

function docxBytes(): Uint8Array {
  const WML = 'application/vnd.openxmlformats-officedocument.wordprocessingml';
  const files: Record<string, string> = {
    '[Content_Types].xml':
      '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">' +
      '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>' +
      '<Default Extension="xml" ContentType="application/xml"/>' +
      `<Override PartName="/word/document.xml" ContentType="${WML}.document.main+xml"/></Types>`,
    '_rels/.rels':
      '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
      `<Relationship Id="rId1" Type="${R}/officeDocument" Target="word/document.xml"/>` +
      '</Relationships>',
    'word/document.xml': `<w:document xmlns:w="${W}" xmlns:r="${R}"><w:body>${BODY}<w:sectPr/></w:body></w:document>`,
  };
  const entries: Record<string, Uint8Array> = {};
  for (const [name, xml] of Object.entries(files)) entries[name] = strToU8(xml);
  return zipSync(entries);
}

const CATALOG = template.fieldCatalog(
  template.readTemplateSchema({
    version: 1,
    fields: {
      empresa: { type: 'text' },
      valor: { type: 'number' },
      'vendas[].TOTAL': { type: 'currency', currency: 'BRL' },
      'dias[].DTACOMP': { type: 'date' },
      'dias[].vendas[].TOTAL': { type: 'currency', currency: 'BRL' },
    },
  }).schema!
);

function paragraphsIn(node: OoxmlNode, into: OoxmlNode[] = []): OoxmlNode[] {
  if (node.kind === 'paragraph') into.push(node);
  if (node.kind !== 'textValue') for (const child of node.children) paragraphsIn(child, into);
  return into;
}

interface Harness {
  readonly session: TreeDocxSession;
  readonly designer: TemplateDesigner;
  select(text: string, offset: number): void;
  marker(tag: string): TemplateOutlineEntry;
  /** The tag, title, and level of each control of the body, in document order. */
  controls(): [string | undefined, string | undefined, string][];
  fingerprint(): string;
}

/** A real tree session behind a surface with only what the designer and the commands read. */
async function harness(): Promise<Harness> {
  const opened = openTreeSession(docxBytes());
  if (!opened.ok) throw new Error(`open failed: ${opened.reason}`);
  const session = opened.session;
  const id = (text: string): string => {
    const part = session.part();
    const found = paragraphsIn(part.root).find((n) => paragraphTextOf(part, n.id) === text);
    if (!found) throw new Error(`no paragraph "${text}"`);
    return found.id;
  };
  let selection: SemanticSelection = {
    anchor: { paragraphId: id('Intro'), offset: 0 },
    head: { paragraphId: id('Intro'), offset: 0 },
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
    if (!isContentControlEditorCommand(command)) throw new Error(`unexpected ${command.type}`);
    return runContentControlCommand(command, surface, 'edit');
  };
  const designer = await createTemplateDesigner(
    { surface, exec },
    { title: (kind, path) => `${kind}: ${path}`, catalog: () => CATALOG }
  );
  return {
    session,
    designer,
    select(text, offset) {
      selection = {
        anchor: { paragraphId: id(text), offset },
        head: { paragraphId: id(text), offset },
      };
    },
    marker(tag) {
      const found = designer.templateMarkers().find((entry) => entry.tag === tag);
      if (!found) throw new Error(`no marker "${tag}"`);
      return found;
    },
    controls: () =>
      contentControlsIn(session.part().root).map((entry) => {
        const properties = contentControlPropertiesOf(entry.node);
        return [properties.tag, properties.alias, contentControlLevelOf(entry.node)];
      }),
    fingerprint: () => canonicalOoxmlFingerprint(session.part()),
  };
}

function expectRefused(result: TemplateDesignerResult, code: string): void {
  expect(result.ok).toBe(false);
  if (!result.ok) expect(result.code).toBe(code);
}

const tags = (h: Harness) => h.controls().map(([tag]) => tag);

describe('insertTemplateMarker: aggregates', () => {
  test('day total (spec scenario "Day total")', async () => {
    const h = await harness();
    h.select('Day line', 8);
    const result = h.designer.insertTemplateMarker({ kind: 'sum', path: 'dias[].vendas[].TOTAL' });
    expect(result).toEqual({ ok: true, changed: true, path: 'vendas.TOTAL' });
    expect(h.controls()).toContainEqual(['dx:sum:vendas.TOTAL', 'sum: vendas.TOTAL', 'inline']);
    expect(h.designer.templateMarkers().find((entry) => entry.kind === 'sum')).toMatchObject({
      path: 'vendas.TOTAL',
      scope: 'dias[]',
    });
  });

  test('count of sales at the root, and a grand total through two lists', async () => {
    const h = await harness();
    h.select('Intro', 5);
    expect(h.designer.insertTemplateMarker({ kind: 'count', path: 'vendas' }).ok).toBe(true);
    expect(h.designer.insertTemplateMarker({ kind: 'max', path: 'dias[].vendas[].TOTAL' }).ok).toBe(
      true
    );
    expect(tags(h).slice(0, 2)).toEqual(['dx:count:vendas', 'dx:max:dias.vendas.TOTAL']);
  });

  test('a key outside the scope at the caret starts again at the root', async () => {
    const h = await harness();
    h.select('Day line', 0);
    expect(h.designer.insertTemplateMarker({ kind: 'avg', path: 'vendas[].TOTAL' })).toEqual({
      ok: true,
      changed: true,
      path: '$.vendas.TOTAL',
    });
  });

  test('a path that reaches no list is refused with aggregate-without-list', async () => {
    const h = await harness();
    const before = h.fingerprint();
    h.select('Intro', 0);
    expectRefused(
      h.designer.insertTemplateMarker({ kind: 'sum', path: 'empresa' }),
      'aggregate-without-list'
    );
    h.select('Day line', 0);
    expectRefused(
      h.designer.insertTemplateMarker({ kind: 'count', path: 'dias[].DTACOMP' }),
      'aggregate-without-list'
    );
    expect(h.fingerprint()).toBe(before);
  });

  test('a numeric aggregate of a field that is no number is refused with aggregate-type', async () => {
    const h = await harness();
    const before = h.fingerprint();
    expectRefused(
      h.designer.insertTemplateMarker({ kind: 'min', path: 'dias[].DTACOMP' }),
      'aggregate-type'
    );
    expect(h.fingerprint()).toBe(before);
    // A count reads no value, so any type counts.
    expect(h.designer.insertTemplateMarker({ kind: 'count', path: 'dias[].DTACOMP' }).ok).toBe(
      true
    );
  });

  test('the inserted aggregate validates with the schema', async () => {
    const h = await harness();
    h.select('Day line', 0);
    h.designer.insertTemplateMarker({ kind: 'sum', path: 'dias[].vendas[].TOTAL' });
    const validation = template.validateTemplatePackage(h.session.currentPackage(), {
      version: 1,
      fields: { 'dias[].vendas[].TOTAL': { type: 'currency', currency: 'BRL' } },
    });
    expect(validation.problems.filter((problem) => problem.code.startsWith('aggregate'))).toEqual(
      []
    );
  });
});

describe('retagTemplateMarker: comparisons', () => {
  test('add a threshold (spec scenario "Add a threshold")', async () => {
    const h = await harness();
    const result = h.designer.retagTemplateMarker(h.marker('dx:if:valor'), { comparison: '<0' });
    expect(result).toEqual({ ok: true, changed: true, path: 'valor' });
    expect(h.controls()).toContainEqual(['dx:if:valor<0', 'if: valor < 0', 'inline']);
    expect(h.marker('dx:if:valor<0')).toMatchObject({ path: 'valor', comparison: '<0' });
  });

  test('a new path or kind keeps the comparison, and null removes it', async () => {
    const h = await harness();
    h.designer.retagTemplateMarker(h.marker('dx:if:valor'), { comparison: '="X"' });
    h.designer.retagTemplateMarker(h.marker('dx:if:valor="X"'), { path: 'status' });
    h.designer.retagTemplateMarker(h.marker('dx:if:status="X"'), { kind: 'unless' });
    expect(tags(h)).toContain('dx:unless:status="X"');
    h.designer.retagTemplateMarker(h.marker('dx:unless:status="X"'), { comparison: null });
    expect(tags(h)).toContain('dx:unless:status');
  });

  test('a comparison that does not parse is refused, and the marker does not change', async () => {
    const h = await harness();
    const before = h.fingerprint();
    for (const comparison of ['="ABERTA', '>"A"', '<', '0']) {
      expectRefused(
        h.designer.retagTemplateMarker(h.marker('dx:if:valor'), { comparison }),
        'invalid-comparison'
      );
    }
    expect(h.fingerprint()).toBe(before);
  });

  test('a comparison on another kind is refused, and a field drops nothing', async () => {
    const h = await harness();
    expectRefused(
      h.designer.retagTemplateMarker(h.marker('dx:field:empresa'), { comparison: '<0' }),
      'invalid-comparison'
    );
    h.designer.retagTemplateMarker(h.marker('dx:if:valor'), { comparison: '<0' });
    // A condition that becomes a field leaves its comparison: a field takes none.
    h.designer.retagTemplateMarker(h.marker('dx:if:valor<0'), { kind: 'field' });
    expect(tags(h)).toContain('dx:field:valor');
  });

  test('an invalid comparison is an outline entry that a retag fixes', async () => {
    const h = await harness();
    const broken = h.marker('dx:unless:status="ABERTA');
    expect(broken).toMatchObject({
      kind: 'invalid',
      problem: 'invalid-comparison',
      taggedKind: 'unless',
      path: 'status',
      comparison: '="ABERTA',
    });
    expect(h.designer.retagTemplateMarker(broken, { comparison: '="ABERTA"' }).ok).toBe(true);
    expect(h.marker('dx:unless:status="ABERTA"')).toMatchObject({
      kind: 'unless',
      comparison: '="ABERTA"',
    });
  });
});

describe('design view labels of new markers', () => {
  const view = templateDesignView(template);

  test('comparison label (spec scenario "Comparison label")', () => {
    expect(view.markerOf('dx:if:valor<0')).toEqual({
      kind: 'if',
      text: 'if valor < 0',
      band: true,
    });
    expect(view.markerOf('dx:unless:status="CANCELADA"')?.text).toBe('unless status = "CANCELADA"');
  });

  test('a sum shows the sign, and other aggregates their kind', () => {
    expect(view.markerOf('dx:sum:vendas.TOTAL')).toEqual({
      kind: 'sum',
      text: 'Σ vendas.TOTAL',
      band: false,
    });
    expect(view.markerOf('dx:count:vendas')?.text).toBe('count vendas');
    expect(view.markerOf('dx:avg:vendas.TOTAL')?.band).toBe(false);
  });

  test('a comparison that does not parse is an invalid label', () => {
    expect(view.markerOf('dx:if:status="ABERTA')?.kind).toBe('invalid');
  });
});
