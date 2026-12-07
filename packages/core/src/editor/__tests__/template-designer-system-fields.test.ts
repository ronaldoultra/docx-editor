// System fields in the template designer (`report-designer-priorities` task 4.4): the
// requirement "Insert a system field", in the body and in the footer.

import { describe, expect, test } from 'bun:test';
import { strToU8, zipSync } from 'fflate';
import { openTreeSession, type TreeDocxSession } from '../../binding/tree-session.ts';
import type { EditorCommand, ExecResult } from '../../contracts/editor.ts';
import type { SemanticSelection } from '../../layout/semantic-interaction.ts';
import {
  contentControlPropertiesOf,
  contentControlsIn,
} from '../../store/package/content-control-nodes.ts';
import type { OoxmlNode, OoxmlPart } from '../../store/package/ooxml-tree.ts';
import { paragraphTextOf } from '../../store/store/paragraph-model-text.ts';
import { isContentControlEditorCommand, runContentControlCommand } from '../content-controls.ts';
import type { PaginatedSurface } from '../paginated-surface-contract.ts';
import { templateDesignView } from '../template-designer-design-view.ts';
import * as template from '../../template/index.ts';
import {
  createTemplateDesigner,
  TEMPLATE_SYSTEM_FIELDS,
  type TemplateDesigner,
  type TemplateDesignerResult,
} from '../template-designer.ts';

const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const WML = 'application/vnd.openxmlformats-officedocument.wordprocessingml';

const p = (text: string) => `<w:p><w:r><w:t xml:space="preserve">${text}</w:t></w:r></w:p>`;

/** A body paragraph and a default footer with one paragraph. */
function docxBytes(): Uint8Array {
  const files: Record<string, string> = {
    '[Content_Types].xml':
      '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">' +
      '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>' +
      '<Default Extension="xml" ContentType="application/xml"/>' +
      `<Override PartName="/word/document.xml" ContentType="${WML}.document.main+xml"/>` +
      `<Override PartName="/word/footer1.xml" ContentType="${WML}.footer+xml"/></Types>`,
    '_rels/.rels':
      '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
      `<Relationship Id="rId1" Type="${R}/officeDocument" Target="word/document.xml"/>` +
      '</Relationships>',
    'word/_rels/document.xml.rels':
      '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
      `<Relationship Id="rIdF" Type="${R}/footer" Target="footer1.xml"/></Relationships>`,
    'word/document.xml':
      `<w:document xmlns:w="${W}" xmlns:r="${R}"><w:body>${p('Body line')}` +
      '<w:sectPr><w:footerReference w:type="default" r:id="rIdF"/></w:sectPr></w:body></w:document>',
    'word/footer1.xml': `<w:ftr xmlns:w="${W}" xmlns:r="${R}">${p('Footer line')}</w:ftr>`,
  };
  const entries: Record<string, Uint8Array> = {};
  for (const [name, xml] of Object.entries(files)) entries[name] = strToU8(xml);
  return zipSync(entries);
}

function paragraphsIn(node: OoxmlNode, into: OoxmlNode[] = []): OoxmlNode[] {
  if (node.kind === 'paragraph') into.push(node);
  if (node.kind !== 'textValue') for (const child of node.children) paragraphsIn(child, into);
  return into;
}

interface Harness {
  readonly session: TreeDocxSession;
  readonly designer: TemplateDesigner;
  /** The commands that reached the editor, in order. */
  readonly commands: EditorCommand[];
  select(text: string, from: number, to?: number): void;
  /** The tags and titles of the controls of a story part. */
  controls(part: 'body' | 'footer'): [string | undefined, string | undefined][];
}

/**
 * A real tree session behind a surface with only what the designer and the commands read. The
 * active scope is the footer when the caret is in the footer. A page field command is
 * recorded and succeeds; the editor's own command tests cover its insertion.
 */
async function harness(): Promise<Harness> {
  const opened = openTreeSession(docxBytes());
  if (!opened.ok) throw new Error(`open failed: ${opened.reason}`);
  const session = opened.session;
  const footerPart = (): OoxmlPart => {
    const part = session.storyParts().find((candidate) => candidate.name === '/word/footer1.xml');
    if (!part) throw new Error('no footer part');
    return part;
  };
  const locate = (text: string): { part: OoxmlPart; id: string } => {
    for (const part of session.storyParts()) {
      const found = paragraphsIn(part.root).find((n) => paragraphTextOf(part, n.id) === text);
      if (found) return { part, id: found.id };
    }
    throw new Error(`no paragraph "${text}"`);
  };
  let selection: SemanticSelection = {
    anchor: { paragraphId: locate('Body line').id, offset: 0 },
    head: { paragraphId: locate('Body line').id, offset: 0 },
  };
  const inFooter = () =>
    paragraphsIn(footerPart().root).some((node) => node.id === selection.head.paragraphId);
  const surface = {
    session,
    state: () => ({ selection }),
    setSelection: (next: SemanticSelection) => {
      selection = next;
    },
    activeScope: () => (inFooter() ? { kind: 'headerFooter', rId: 'rIdF' } : { kind: 'body' }),
    flushPendingInput: () => {},
    layout: () => ({}),
  } as unknown as PaginatedSurface;
  const commands: EditorCommand[] = [];
  const exec = (command: EditorCommand): ExecResult => {
    commands.push(command);
    if (command.type === 'insertPageField') return { ok: true, changed: true };
    if (!isContentControlEditorCommand(command)) throw new Error(`unexpected ${command.type}`);
    return runContentControlCommand(command, surface, 'edit');
  };
  const designer = await createTemplateDesigner(
    { surface, exec },
    { title: (kind, path) => (kind === 'sys' ? 'Issue time' : `${kind}: ${path}`) }
  );
  return {
    session,
    designer,
    commands,
    select(text, from, to = from) {
      const { id } = locate(text);
      selection = {
        anchor: { paragraphId: id, offset: from },
        head: { paragraphId: id, offset: to },
      };
    },
    controls(part) {
      const root = part === 'body' ? session.part().root : footerPart().root;
      return contentControlsIn(root).map((entry) => {
        const properties = contentControlPropertiesOf(entry.node);
        return [properties.tag, properties.alias];
      });
    },
  };
}

function expectRefused(result: TemplateDesignerResult, code: string): void {
  expect(result.ok).toBe(false);
  if (!result.ok) expect(result.code).toBe(code);
}

describe('insertSystemField: the issue time', () => {
  test('in the body, a dx:sys:now control at the caret', async () => {
    const h = await harness();
    h.select('Body line', 4);
    expect(h.designer.systemFieldRefusal('now')).toBeNull();
    expect(h.designer.insertSystemField('now')).toEqual({ ok: true, changed: true, path: 'now' });
    expect(h.controls('body')).toEqual([['dx:sys:now', 'Issue time']]);
    expect(h.commands[0]).toMatchObject({
      type: 'insertContentControl',
      subtype: 'plainText',
      tag: 'dx:sys:now',
      placeholder: 'Issue time',
      lock: 'contentLocked',
    });
    expect(h.designer.templateMarkers()).toMatchObject([
      { kind: 'sys', path: 'now', story: 'body', level: 'inline' },
    ]);
  });

  test('in the footer (spec scenario "Issue time in the header")', async () => {
    const h = await harness();
    h.select('Footer line', 0);
    expect(h.designer.insertSystemField('now')).toMatchObject({ ok: true, path: 'now' });
    expect(h.controls('footer')).toEqual([['dx:sys:now', 'Issue time']]);
    expect(h.controls('body')).toEqual([]);
    expect(h.designer.templateMarkers()).toMatchObject([{ kind: 'sys', story: 'footer' }]);
  });

  test('a range selection is refused with not-collapsed', async () => {
    const h = await harness();
    h.select('Body line', 0, 4);
    expectRefused(h.designer.insertSystemField('now'), 'not-collapsed');
    expect(h.commands).toEqual([]);
  });
});

describe('insertSystemField: page fields', () => {
  test('in the footer, PAGE and NUMPAGES go through insertPageField', async () => {
    const h = await harness();
    h.select('Footer line', 0);
    expect(h.designer.systemFieldRefusal('page')).toBeNull();
    expect(h.designer.insertSystemField('page')).toEqual({ ok: true, changed: true, path: 'PAGE' });
    expect(h.designer.insertSystemField('numPages')).toMatchObject({ ok: true, path: 'NUMPAGES' });
    expect(h.commands).toEqual([
      { type: 'insertPageField', field: 'PAGE' },
      { type: 'insertPageField', field: 'NUMPAGES' },
    ]);
  });

  test('in the body, refused with not-in-header-footer (spec scenario "Page number in the body")', async () => {
    const h = await harness();
    h.select('Body line', 2);
    for (const field of ['page', 'numPages'] as const) {
      expect(h.designer.systemFieldRefusal(field)).toMatchObject({ code: 'not-in-header-footer' });
      expectRefused(h.designer.insertSystemField(field), 'not-in-header-footer');
    }
    expect(h.commands).toEqual([]);
  });

  test('the refusal reads a given selection', async () => {
    const h = await harness();
    h.select('Footer line', 0);
    const body = h.session.part();
    const id = paragraphsIn(body.root)[0]!.id;
    const range = { anchor: { paragraphId: id, offset: 0 }, head: { paragraphId: id, offset: 2 } };
    // The scope is the active scope of the editor, the footer; the range is not collapsed.
    expect(h.designer.systemFieldRefusal('page', range)).toMatchObject({ code: 'not-collapsed' });
  });

  test('the fields pane order', () => {
    expect(TEMPLATE_SYSTEM_FIELDS).toEqual(['page', 'numPages', 'now']);
  });
});

describe('design view: the issue time label', () => {
  test('the label names the kind sys and the name now', () => {
    const view = templateDesignView(template, (kind, path) => `${kind}|${path}`);
    expect(view.markerOf('dx:sys:now')).toEqual({ kind: 'sys', text: 'sys|now', band: false });
    expect(view.markerOf('dx:sys:user')).toMatchObject({ kind: 'invalid' });
  });
});
