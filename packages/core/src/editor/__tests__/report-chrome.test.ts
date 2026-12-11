// The `report` chrome group (`report-template-designer` §5.1): the six slots, their enabled
// state from `toolbarCommandState` with a reason, and the press that asks the designer to act.

import { describe, expect, test } from 'bun:test';
import { strToU8, zipSync } from 'fflate';
import { openTreeSession } from '../../binding/tree-session.ts';
import type { Editor, EditorCommand } from '../../contracts/editor.ts';
import type { SemanticSelection } from '../../layout/semantic-interaction.ts';
import type { OoxmlNode } from '../../store/package/ooxml-tree.ts';
import { paragraphTextOf } from '../../store/store/paragraph-model-text.ts';
import en from '../../i18n/en.json';
import ptBR from '../../i18n/pt-BR.json';
import { CHROME_GROUPS, defaultChromeGroups, type ChromeSlotId } from '../chrome-controls.ts';
import { canContentControlCommand, isContentControlEditorCommand } from '../content-controls.ts';
import type { PaginatedSurface } from '../paginated-surface-contract.ts';
import {
  LIST_NEEDS_BLOCKS,
  LIST_TABLE_AT_CARET,
  NO_REPORT_DESIGNER,
  bindReportRequests,
  createReportChrome,
  type ReportChromeSlotId,
} from '../report-chrome.ts';
import { runToolbarCommand, toolbarCommandState } from '../toolbar-commands.ts';

const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const WP = 'http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing';
const A = 'http://schemas.openxmlformats.org/drawingml/2006/main';
const PIC = 'http://schemas.openxmlformats.org/drawingml/2006/picture';

const p = (text: string) => `<w:p><w:r><w:t xml:space="preserve">${text}</w:t></w:r></w:p>`;
const tr = (text: string) =>
  `<w:tr><w:tc><w:tcPr><w:tcW w:w="2000" w:type="dxa"/></w:tcPr>${p(text)}</w:tc></w:tr>`;
const tbl = (rows: string) =>
  '<w:tbl><w:tblPr><w:tblW w:w="0" w:type="auto"/></w:tblPr><w:tblGrid>' +
  `<w:gridCol w:w="2000"/></w:tblGrid>${rows}</w:tbl>`;
const picture =
  '<w:r><w:drawing><wp:inline distT="0" distB="0" distL="0" distR="0">' +
  '<wp:extent cx="914400" cy="457200"/><wp:docPr id="1" name="logo"/>' +
  `<a:graphic><a:graphicData uri="${PIC}"><pic:pic><pic:nvPicPr>` +
  '<pic:cNvPr id="0" name="logo.png"/><pic:cNvPicPr/></pic:nvPicPr>' +
  '<pic:blipFill><a:blip r:embed="rId2"/></pic:blipFill><pic:spPr/></pic:pic>' +
  '</a:graphicData></a:graphic></wp:inline></w:drawing></w:r>';

const BODY =
  p('Sales of the day') +
  p('Intro') +
  tbl(tr('Day') + tr('Sale') + tr('Total')) +
  p('After') +
  `<w:p>${picture}</w:p>`;

function docxBytes(body: string): Uint8Array {
  const WML = 'application/vnd.openxmlformats-officedocument.wordprocessingml';
  const files: Record<string, string> = {
    '[Content_Types].xml':
      '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">' +
      '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>' +
      '<Default Extension="xml" ContentType="application/xml"/>' +
      '<Default Extension="png" ContentType="image/png"/>' +
      `<Override PartName="/word/document.xml" ContentType="${WML}.document.main+xml"/></Types>`,
    '_rels/.rels':
      '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
      `<Relationship Id="rId1" Type="${R}/officeDocument" Target="word/document.xml"/>` +
      '</Relationships>',
    'word/_rels/document.xml.rels':
      '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
      `<Relationship Id="rId2" Type="${R}/image" Target="media/image1.png"/></Relationships>`,
    'word/document.xml':
      `<w:document xmlns:w="${W}" xmlns:r="${R}" xmlns:wp="${WP}" xmlns:a="${A}" ` +
      `xmlns:pic="${PIC}"><w:body>${body}<w:sectPr/></w:body></w:document>`,
  };
  const entries: Record<string, Uint8Array> = {
    'word/media/image1.png': new Uint8Array([0x89, 0x50, 0x4e, 0x47]),
  };
  for (const [name, xml] of Object.entries(files)) entries[name] = strToU8(xml);
  return zipSync(entries);
}

function paragraphsIn(node: OoxmlNode, into: OoxmlNode[] = []): OoxmlNode[] {
  if (node.kind === 'paragraph') into.push(node);
  if (node.kind !== 'textValue') for (const child of node.children) paragraphsIn(child, into);
  return into;
}

const REPORT_SLOTS: readonly ReportChromeSlotId[] = [
  'report.insertField',
  'report.insertListTable',
  'report.wrapList',
  'report.wrapCondition',
  'report.wrapImage',
  'report.preview',
];

interface Harness {
  readonly editor: Editor;
  /** Register a designer; the returned list collects the slots it was asked to act on. */
  designer(): { readonly requests: ReportChromeSlotId[]; readonly dispose: () => void };
  select(from: [string | null, number], to?: [string | null, number]): void;
  state(id: ChromeSlotId): { enabled: boolean; disabledReason: string | null };
  /** The answer of the engine stub to `insertTable`: null accepts, a string refuses. */
  refuseTables(reason: string | null): void;
}

/** A real tree session behind a surface stub, and an editor with the content control gate. */
function harness(): Harness {
  const opened = openTreeSession(docxBytes(BODY));
  if (!opened.ok) throw new Error(`open failed: ${opened.reason}`);
  const session = opened.session;
  const id = (text: string | null): string => {
    const part = session.part();
    const all = paragraphsIn(part.root);
    const found =
      text === null ? all.at(-1) : all.find((n) => paragraphTextOf(part, n.id) === text);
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
    flushPendingInput: () => {},
    layout: () => ({}),
  } as unknown as PaginatedSurface;
  let tableRefusal: string | null = null;
  const can = (command: EditorCommand) => {
    if (command.type === 'insertTable') {
      return tableRefusal === null
        ? { ok: true as const }
        : { ok: false as const, code: 'locked' as const, reason: tableRefusal };
    }
    if (!isContentControlEditorCommand(command)) throw new Error(`unexpected ${command.type}`);
    return canContentControlCommand(command, surface, 'edit');
  };
  const editor = { surface, can } as unknown as Editor;
  const chrome = createReportChrome(undefined);
  bindReportRequests(editor, chrome.requests);
  return {
    editor,
    designer() {
      const requests: ReportChromeSlotId[] = [];
      const dispose = chrome.register({ onRequest: (slot) => requests.push(slot) });
      return { requests, dispose };
    },
    select(from, to = from) {
      selection = {
        anchor: { paragraphId: id(from[0]), offset: from[1] },
        head: { paragraphId: id(to[0]), offset: to[1] },
      };
    },
    state(slot) {
      const { enabled, disabledReason } = toolbarCommandState(editor, slot);
      return { enabled, disabledReason };
    },
    refuseTables(reason) {
      tableRefusal = reason;
    },
  };
}

describe('report chrome group', () => {
  test('the registry holds a contextual report group with the six slots', () => {
    const group = CHROME_GROUPS.find((entry) => entry.id === 'report');
    expect(group?.controls.map((control) => `report.${control.id}`)).toEqual([...REPORT_SLOTS]);
    expect(defaultChromeGroups().some((entry) => entry.id === 'report')).toBe(false);
  });

  test('each label key of the group is in both catalogs', () => {
    const group = CHROME_GROUPS.find((entry) => entry.id === 'report')!;
    const keys = [group.labelKey, ...group.controls.map((control) => control.labelKey)];
    const read = (catalog: unknown, key: string): unknown =>
      key
        .split('.')
        .reduce<unknown>((node, part) => (node as Record<string, unknown>)?.[part], catalog);
    for (const key of keys) {
      expect(typeof read(en, key)).toBe('string');
      expect(typeof read(ptBR, key)).toBe('string');
    }
  });
});

describe('report slots outside a designer', () => {
  test('every slot is disabled with the reason when no designer is registered', () => {
    const h = harness();
    for (const slot of REPORT_SLOTS) {
      expect(h.state(slot)).toEqual({ enabled: false, disabledReason: NO_REPORT_DESIGNER });
    }
  });

  test('every slot is disabled when no editor is ready', () => {
    for (const slot of REPORT_SLOTS) expect(toolbarCommandState(null, slot).enabled).toBe(false);
  });

  test('a press without a designer is refused and asks nothing', () => {
    const h = harness();
    expect(runToolbarCommand(h.editor, 'report.insertField')).toEqual({
      ok: false,
      code: 'unsupported',
      reason: NO_REPORT_DESIGNER,
    });
  });

  test('the slots are disabled again after the designer goes', () => {
    const h = harness();
    const designer = h.designer();
    expect(h.state('report.preview').enabled).toBe(true);
    designer.dispose();
    expect(h.state('report.preview')).toEqual({
      enabled: false,
      disabledReason: NO_REPORT_DESIGNER,
    });
  });
});

describe('report slots inside a designer', () => {
  test('a text selection in one paragraph disables report.wrapList with the reason', () => {
    const h = harness();
    h.designer();
    h.select(['Sales of the day', 0], ['Sales of the day', 5]);
    expect(h.state('report.wrapList')).toEqual({
      enabled: false,
      disabledReason: LIST_NEEDS_BLOCKS,
    });
    expect(h.state('report.wrapCondition').enabled).toBe(true);
    expect(h.state('report.insertField').enabled).toBe(true);
    expect(h.state('report.preview').enabled).toBe(true);
  });

  test('rows of one table enable report.wrapList and report.wrapCondition', () => {
    const h = harness();
    h.designer();
    h.select(['Day', 0], ['Total', 5]);
    expect(h.state('report.wrapList')).toEqual({ enabled: true, disabledReason: null });
    expect(h.state('report.wrapCondition')).toEqual({ enabled: true, disabledReason: null });
  });

  test('blocks outside a table enable report.wrapList', () => {
    const h = harness();
    h.designer();
    h.select(['Sales of the day', 0], ['Intro', 5]);
    expect(h.state('report.wrapList').enabled).toBe(true);
  });

  test('rows and blocks after the table disable both wraps with the level reason', () => {
    const h = harness();
    h.designer();
    h.select(['Sale', 0], ['After', 2]);
    const reason = 'the selection holds table rows and blocks outside the table';
    expect(h.state('report.wrapList')).toEqual({ enabled: false, disabledReason: reason });
    expect(h.state('report.wrapCondition')).toEqual({ enabled: false, disabledReason: reason });
  });

  test('report.wrapImage is enabled only over one inline picture', () => {
    const h = harness();
    h.designer();
    h.select(['Intro', 0], ['Intro', 5]);
    const text = h.state('report.wrapImage');
    expect(text.enabled).toBe(false);
    expect(text.disabledReason).toBeTruthy();
    h.select([null, 0], [null, 1]);
    expect(h.state('report.wrapImage')).toEqual({ enabled: true, disabledReason: null });
  });

  test('report.insertListTable is enabled at a caret and disabled for a range', () => {
    const h = harness();
    h.designer();
    h.select(['Intro', 2]);
    expect(h.state('report.insertListTable')).toEqual({ enabled: true, disabledReason: null });
    h.select(['Intro', 0], ['Intro', 3]);
    expect(h.state('report.insertListTable')).toEqual({
      enabled: false,
      disabledReason: LIST_TABLE_AT_CARET,
    });
  });

  test('report.insertListTable takes the engine refusal of a table at the caret', () => {
    const h = harness();
    h.designer();
    h.select(['Intro', 2]);
    h.refuseTables('the content is locked');
    expect(h.state('report.insertListTable')).toEqual({
      enabled: false,
      disabledReason: 'the content is locked',
    });
  });

  test('a press of report.insertListTable asks the designer to open its dialog', () => {
    const h = harness();
    const designer = h.designer();
    h.select(['Intro', 2]);
    expect(runToolbarCommand(h.editor, 'report.insertListTable')).toEqual({
      ok: true,
      changed: false,
    });
    expect(designer.requests).toEqual(['report.insertListTable']);
  });

  test('a press asks the designer to act on the slot and changes nothing', () => {
    const h = harness();
    const designer = h.designer();
    h.select(['Day', 0], ['Total', 5]);
    expect(runToolbarCommand(h.editor, 'report.wrapList')).toEqual({ ok: true, changed: false });
    expect(runToolbarCommand(h.editor, 'report.preview')).toEqual({ ok: true, changed: false });
    expect(designer.requests).toEqual(['report.wrapList', 'report.preview']);
  });

  test('a press of a disabled slot is refused with its reason and asks nothing', () => {
    const h = harness();
    const designer = h.designer();
    h.select(['Intro', 0], ['Intro', 3]);
    expect(runToolbarCommand(h.editor, 'report.wrapList')).toEqual({
      ok: false,
      code: 'unsupported',
      reason: LIST_NEEDS_BLOCKS,
    });
    expect(designer.requests).toEqual([]);
  });
});
