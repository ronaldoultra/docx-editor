// Task 2.6: text blocks on `<docx-editor>`. The `[textBlocks]` pane, text box and flow insertion,
// drop-target checks with the invalid overlay, drop at a point, selection capture, and the
// `(textBlockInsert)` output. The composed pane (open state, filter, custom card) is in
// `text-blocks-pane.spec.ts`. Every spec runs zoneless.
import { ChangeDetectionStrategy, Component, signal, viewChild } from '@angular/core';
import type { ComponentFixture } from '@angular/core/testing';
import { TestBed } from '@angular/core/testing';
import { By } from '@angular/platform-browser';
import type { Editor } from '@docx-editor.dev/core/contracts/editor';
import type { DocxEditorInstance, EditorModule } from '@docx-editor.dev/core/editor';
import { strFromU8, unzipSync } from 'fflate';
import { afterEach, beforeEach, describe, expect, test } from 'vitest';
import { docx, headerDocx, paragraph } from '../../testing/docx';
import { configureZoneless, engineOf, settle } from '../../testing/harness';
import { DocxEditorComponent, type DocxEditorMode } from '../docx-editor.component';
import {
  evaluateTextBlockDropTarget,
  insertDocxTextBlockAtPoint,
  type DocxTextBlock,
  type DocxTextBlockInsertEvent,
} from './text-block-insert';
import {
  DocxEditorTextBlocksComponent,
  type DocxEditorTextBlocksOptions,
} from './text-blocks.component';

const TABLE =
  '<w:tbl><w:tblGrid><w:gridCol w:w="3600"/></w:tblGrid>' +
  `<w:tr><w:tc>${paragraph('inside table')}</w:tc></w:tr></w:tbl>`;
const BYTES = docx(paragraph('Cláusula padrão') + paragraph('Second paragraph') + TABLE);

const FORM: DocxTextBlock = { id: 'b1', name: 'Dados do cliente', text: 'Nome:\nCPF:' };
/** A review module: suggesting mode needs one, and an author. */
const REVIEW: EditorModule = {
  id: 'review',
  review: {
    displayModes: ['all-markup', 'proposed', 'original'],
    collectReviewItems: () => [],
    revisionItemsOfParagraph: () => [],
  },
};
const SIGNATURE: DocxTextBlock = { id: 'b2', name: 'Assinatura', text: 'Assinatura e data' };

type TextBlocksValue = readonly DocxTextBlock[] | DocxEditorTextBlocksOptions | false | undefined;

@Component({
  selector: 'spec-text-blocks-packaged-host',
  imports: [DocxEditorComponent],
  changeDetection: ChangeDetectionStrategy.OnPush,
  template: `<docx-editor
    [document]="bytes()"
    [mode]="mode()"
    [modules]="modules()"
    [author]="author()"
    [textBlocks]="textBlocks()"
    (textBlockInsert)="events.push($event)"
  />`,
})
class PackagedHost {
  readonly bytes = signal<Uint8Array>(BYTES);
  readonly mode = signal<DocxEditorMode>('edit');
  readonly modules = signal<readonly EditorModule[] | undefined>(undefined);
  readonly author = signal<string | undefined>(undefined);
  readonly textBlocks = signal<TextBlocksValue>([FORM]);
  readonly events: DocxTextBlockInsertEvent[] = [];
  readonly packaged = viewChild.required(DocxEditorComponent);
  editor(): DocxEditorInstance {
    return engineOf(this.packaged().getEditor());
  }
}

/** The protected drag handlers of the pane, which the CDK calls in a browser. */
interface PaneDragHandlers {
  onDragMoved(event: { pointerPosition: { x: number; y: number } }, block: DocxTextBlock): void;
  onDragEnded(event: { dropPoint: { x: number; y: number } }, block: DocxTextBlock): void;
}

const PAGE_LEFT = 100;
const PAGE_TOP = 50;
/** A point 77pt into the first page: inside the first paragraph, past the 72pt margins. */
const FIRST_PARAGRAPH = { x: PAGE_LEFT + (77 * 4) / 3, y: PAGE_TOP + (77 * 4) / 3 };
const OUTSIDE = { x: PAGE_LEFT - 80, y: PAGE_TOP - 40 };

async function mount(setup: (host: PackagedHost) => void = () => {}) {
  const fixture = TestBed.createComponent(PackagedHost);
  setup(fixture.componentInstance);
  const container = fixture.nativeElement as HTMLElement;
  document.body.append(container);
  await settle(fixture);
  const host = fixture.componentInstance;
  const editor = host.editor();
  editor.setZoom(1);
  const pages = container.querySelector<HTMLElement>('.docx-pages');
  if (pages) pages.getBoundingClientRect = () => new DOMRect(PAGE_LEFT, PAGE_TOP, 1000, 2000);
  await settle(fixture, 2);
  return {
    fixture,
    host,
    container,
    editor,
    pane: () => container.querySelector<HTMLElement>('docx-editor-text-blocks'),
    toggle: () => container.querySelector<HTMLButtonElement>('[data-docx-text-blocks-toggle]'),
    cards: () =>
      Array.from(container.querySelectorAll<HTMLButtonElement>('[data-docx-text-block-card]')),
  };
}

function paragraphIds(editor: DocxEditorInstance): readonly string[] {
  return editor.surface!.session.paragraphIds();
}

function caretAt(editor: DocxEditorInstance, index: number, offset: number): void {
  const paragraphId = paragraphIds(editor)[index]!;
  editor.surface!.setSelection({
    anchor: { paragraphId, offset },
    head: { paragraphId, offset },
  });
}

async function documentXml(editor: DocxEditorInstance): Promise<string> {
  const files = unzipSync(new Uint8Array(await editor.save()));
  return strFromU8(files['word/document.xml']!);
}

/** The text of each paragraph inside the text boxes of the saved document. */
function textBoxParagraphs(xml: string): string[] {
  const boxes = xml.match(/<w:txbxContent[\s\S]*?<\/w:txbxContent>/g) ?? [];
  return boxes.flatMap((box) =>
    (box.match(/<w:p[ >][\s\S]*?<\/w:p>/g) ?? []).map((p) =>
      (p.match(/<w:t(?: [^>]*)?>([^<]*)<\/w:t>/g) ?? [])
        .map((t) => t.replace(/<[^>]+>/g, ''))
        .join('')
    )
  );
}

/** Find a point on the page whose engine position is in paragraph `index`. */
function pointInParagraph(editor: DocxEditorInstance, index: number): { x: number; y: number } {
  const target = paragraphIds(editor)[index];
  for (let y = FIRST_PARAGRAPH.y; y < PAGE_TOP + 600; y += 2) {
    if (editor.positionAtPoint(FIRST_PARAGRAPH.x, y)?.paragraphId === target) {
      return { x: FIRST_PARAGRAPH.x, y };
    }
  }
  throw new Error(`no point maps to paragraph ${index}`);
}

/** Make `document.elementFromPoint` return `element`, as a browser does over a painted cell. */
function hitElement(element: Element | null): void {
  Object.defineProperty(document, 'elementFromPoint', {
    configurable: true,
    value: () => element,
  });
}

function paneHandlers(fixture: ComponentFixture<PackagedHost>): PaneDragHandlers {
  const debug = fixture.debugElement.query(By.directive(DocxEditorTextBlocksComponent));
  return debug.componentInstance as PaneDragHandlers;
}

describe('<docx-editor [textBlocks]>', () => {
  beforeEach(() => configureZoneless());
  afterEach(() => {
    delete (document as { elementFromPoint?: unknown }).elementFromPoint;
    document.body.replaceChildren();
  });

  test('runs without zone.js', async () => {
    const view = await mount();
    expect((globalThis as { Zone?: unknown }).Zone).toBeUndefined();
    expect(view.pane()).not.toBeNull();
  });

  test('renders the host cards and follows a new array without a new engine', async () => {
    const view = await mount();
    expect(view.toggle()!.getAttribute('aria-label')).toBe('Open text blocks');
    view.toggle()!.click();
    await settle(view.fixture);
    expect(view.cards().map((card) => card.textContent)).toEqual([
      expect.stringContaining('Dados do cliente'),
    ]);

    const engine = view.editor;
    view.host.textBlocks.set([FORM, SIGNATURE]);
    await settle(view.fixture);
    expect(view.cards().map((card) => card.getAttribute('data-block-id'))).toEqual(['b1', 'b2']);
    expect(view.host.editor()).toBe(engine);
  });

  test('omits the pane without [textBlocks] and for false', async () => {
    const view = await mount((host) => host.textBlocks.set(undefined));
    expect(view.pane()).toBeNull();
    expect(view.toggle()).toBeNull();

    view.host.textBlocks.set([FORM]);
    await settle(view.fixture);
    expect(view.pane()).not.toBeNull();

    view.host.textBlocks.set(false);
    await settle(view.fixture);
    expect(view.pane()).toBeNull();
    expect(view.toggle()).toBeNull();
  });

  test('an options object opens the pane and a card click reaches onInsert and the output', async () => {
    const received: DocxTextBlockInsertEvent[] = [];
    const view = await mount((host) =>
      host.textBlocks.set({
        blocks: [SIGNATURE],
        defaultOpen: true,
        title: 'Blocos',
        onInsert: (event) => received.push(event),
      })
    );
    expect(view.pane()!.getAttribute('data-open')).toBe('true');
    expect(view.pane()!.querySelector('.docx-text-blocks__title')!.textContent).toBe('Blocos');
    caretAt(view.editor, 0, 2);
    await settle(view.fixture, 2);

    view.cards()[0]!.click();
    await settle(view.fixture);
    expect(received).toEqual([{ block: SIGNATURE, result: { ok: true } }]);
    expect(view.host.events).toEqual(received);
    expect(textBoxParagraphs(await documentXml(view.editor))).toEqual(['Assinatura e data']);
  });

  test('insertTextBlock puts single-line text in a floating text box', async () => {
    const view = await mount();
    caretAt(view.editor, 0, 3);
    const result = view.host.packaged().insertTextBlock(SIGNATURE);
    await settle(view.fixture);
    expect(result).toEqual({ ok: true });
    expect(view.host.events).toEqual([{ block: SIGNATURE, result: { ok: true } }]);
    const xml = await documentXml(view.editor);
    expect(xml).toContain('<wp:anchor');
    expect(textBoxParagraphs(xml)).toEqual(['Assinatura e data']);
  });

  test('insertTextBlock splits multiline text into text box paragraphs', async () => {
    const view = await mount();
    caretAt(view.editor, 0, 3);
    const block: DocxTextBlock = { id: 'f', name: 'Formulário', text: 'Nome:\nData:' };
    expect(view.host.packaged().insertTextBlock(block)).toEqual({ ok: true });
    await settle(view.fixture);
    expect(textBoxParagraphs(await documentXml(view.editor))).toEqual(['Nome:', 'Data:']);
  });

  test('a flow block pastes sanitized HTML into the body text', async () => {
    const view = await mount();
    caretAt(view.editor, 1, 0);
    const block: DocxTextBlock = {
      id: 'flow',
      name: 'Rich',
      kind: 'flow',
      text: 'Negrito clique link',
      html:
        '<p><b>Negrito</b><script>alert("x")</script> ' +
        '<span onclick="alert(1)">clique</span> <a href="javascript:alert(2)">link</a></p>',
    };
    expect(view.host.packaged().insertTextBlock(block)).toEqual({ ok: true });
    await settle(view.fixture);
    expect(view.editor.surface!.session.bodyText()).toContain('Negrito');
    const xml = await documentXml(view.editor);
    expect(xml).toMatch(/<w:r>(?:(?!<\/w:r>).)*<w:b\/>(?:(?!<\/w:r>).)*Negrito/s);
    expect(xml).not.toContain('alert');
    expect(xml).not.toContain('onclick');
    expect(xml).not.toContain('javascript:');
    expect(xml).not.toContain('<wp:anchor');
  });
});

describe('evaluateTextBlockDropTarget', () => {
  beforeEach(() => configureZoneless());
  afterEach(() => {
    delete (document as { elementFromPoint?: unknown }).elementFromPoint;
    document.body.replaceChildren();
  });

  test('accepts a body paragraph and refuses a point outside the pages', async () => {
    const view = await mount();
    const valid = evaluateTextBlockDropTarget(
      view.editor,
      FORM,
      FIRST_PARAGRAPH.x,
      FIRST_PARAGRAPH.y,
      document
    );
    expect(valid).toMatchObject({
      valid: true,
      position: { paragraphId: paragraphIds(view.editor)[0] },
    });
    expect(evaluateTextBlockDropTarget(view.editor, FORM, OUTSIDE.x, OUTSIDE.y, document)).toEqual({
      valid: false,
      reason: 'outsidePage',
    });
  });

  test('refuses a viewing editor', async () => {
    const view = await mount((host) => host.mode.set('view'));
    const target = evaluateTextBlockDropTarget(
      view.editor,
      FORM,
      FIRST_PARAGRAPH.x,
      FIRST_PARAGRAPH.y
    );
    expect(target).toEqual({ valid: false, reason: 'readOnly' });
  });

  test('refuses a text box in suggesting mode, and accepts flow text there', async () => {
    const view = await mount((host) => {
      host.modules.set([REVIEW]);
      host.author.set('Ada');
      host.mode.set('suggesting');
    });
    expect(view.editor.getEditingMode()).toBe('suggesting');
    const { x, y } = FIRST_PARAGRAPH;
    expect(evaluateTextBlockDropTarget(view.editor, FORM, x, y)).toEqual({
      valid: false,
      reason: 'suggestingMode',
    });
    const flow: DocxTextBlock = { ...FORM, kind: 'flow' };
    expect(evaluateTextBlockDropTarget(view.editor, flow, x, y).valid).toBe(true);
  });

  test('refuses a text box while a header is the editing story', async () => {
    const view = await mount((host) => host.bytes.set(headerDocx()));
    expect(view.editor.exec({ type: 'editHeaderFooter', position: 'header' }).ok).toBe(true);
    await settle(view.fixture, 2);
    const target = evaluateTextBlockDropTarget(
      view.editor,
      FORM,
      FIRST_PARAGRAPH.x,
      FIRST_PARAGRAPH.y
    );
    expect(target).toEqual({ valid: false, reason: 'nonBodyStory' });
  });

  test('outlines the table under a dragged text box, keeps the caret, and clears on drop', async () => {
    const view = await mount((host) => host.textBlocks.set({ blocks: [FORM], defaultOpen: true }));
    caretAt(view.editor, 0, 1);
    await settle(view.fixture, 2);
    const before = view.editor.getSelectionRange();
    const xmlBefore = await documentXml(view.editor);

    const cell = view.container.querySelector<HTMLElement>('.docx-table-cell')!;
    const fragment = cell.closest<HTMLElement>('.docx-table-fragment') ?? cell;
    fragment.getBoundingClientRect = () => new DOMRect(110, 300, 240, 30);
    hitElement(cell);
    const point = FIRST_PARAGRAPH;
    const target = evaluateTextBlockDropTarget(view.editor, FORM, point.x, point.y, document);
    expect(target).toEqual({
      valid: false,
      reason: 'insideTable',
      invalidRect: { left: 110, top: 300, width: 240, height: 30 },
    });
    expect(view.editor.getSelectionRange()).toEqual(before);

    const pane = paneHandlers(view.fixture);
    pane.onDragMoved({ pointerPosition: point }, FORM);
    await settle(view.fixture, 2);
    const rect = view.container.querySelector<HTMLElement>('[data-docx-text-block-invalid-rect]')!;
    expect([rect.style.left, rect.style.top, rect.style.width, rect.style.height]).toEqual([
      '110px',
      '300px',
      '240px',
      '30px',
    ]);
    const status = view.container.querySelector<HTMLElement>('[data-docx-text-block-drop-status]')!;
    expect(status.textContent).toBe('You cannot insert blocks inside a table');
    expect(view.editor.getSelectionRange()).toEqual(before);

    pane.onDragEnded({ dropPoint: point }, FORM);
    await settle(view.fixture, 2);
    expect(view.container.querySelector('[data-docx-text-block-invalid-rect]')).toBeNull();
    expect(status.textContent).toBe('');
    expect(view.host.events).toEqual([
      { block: FORM, result: { ok: false, reason: 'insideTable' }, point },
    ]);
    expect(view.editor.getSelectionRange()).toEqual(before);
    expect(await documentXml(view.editor)).toBe(xmlBefore);
  });
});

describe('insertDocxTextBlockAtPoint', () => {
  beforeEach(() => configureZoneless());
  afterEach(() => document.body.replaceChildren());

  test('a drop on the second paragraph anchors the text box there and emits the point', async () => {
    const view = await mount((host) => host.textBlocks.set({ blocks: [FORM], defaultOpen: true }));
    caretAt(view.editor, 0, 0);
    const point = pointInParagraph(view.editor, 1);

    paneHandlers(view.fixture).onDragEnded({ dropPoint: point }, FORM);
    await settle(view.fixture);
    expect(view.host.events).toEqual([{ block: FORM, result: { ok: true }, point }]);
    const xml = await documentXml(view.editor);
    expect(textBoxParagraphs(xml)).toEqual(['Nome:', 'CPF:']);
    const anchor = xml.indexOf('<wp:anchor');
    expect(anchor).toBeGreaterThan(xml.indexOf('Cláusula padrão'));
    expect(anchor).toBeLessThan(xml.indexOf('<w:tbl>'));
  });

  test('an invalid point changes neither the document nor the selection', async () => {
    const view = await mount();
    caretAt(view.editor, 0, 4);
    const before = view.editor.getSelectionRange();
    const xmlBefore = await documentXml(view.editor);
    const result = view.host.packaged().insertTextBlockAtPoint(FORM, OUTSIDE.x, OUTSIDE.y);
    await settle(view.fixture, 2);
    expect(result).toEqual({ ok: false, reason: 'outsidePage' });
    expect(view.host.events).toEqual([{ block: FORM, result, point: OUTSIDE }]);
    expect(view.editor.getSelectionRange()).toEqual(before);
    expect(await documentXml(view.editor)).toBe(xmlBefore);
  });

  test('an engine refusal after the move restores the previous selection', async () => {
    const view = await mount();
    caretAt(view.editor, 0, 4);
    const before = view.editor.getSelectionRange();
    const point = pointInParagraph(view.editor, 1);
    const moves: string[] = [];
    const engine = view.editor;
    // Refuse the text box after the selection moved, as the engine does for a locked target.
    const refusing = new Proxy(engine, {
      get(target, key) {
        if (key === 'can') return () => ({ ok: false, reason: 'locked' });
        if (key === 'exec') {
          return (command: Parameters<Editor['exec']>[0]) => {
            moves.push(command.type);
            return target.exec(command);
          };
        }
        const value: unknown = Reflect.get(target, key, target);
        return typeof value === 'function' ? value.bind(target) : value;
      },
    });

    const result = insertDocxTextBlockAtPoint(refusing, FORM, point.x, point.y);
    expect(result).toEqual({ ok: false, reason: 'locked' });
    expect(moves).toEqual(['setSelection', 'setSelection']);
    expect(engine.getSelectionRange()).toEqual(before);
    expect(textBoxParagraphs(await documentXml(engine))).toEqual([]);
  });
});

describe('captureTextBlockFromSelection', () => {
  beforeEach(() => configureZoneless());
  afterEach(() => document.body.replaceChildren());

  test('reads the selected text as a new block, and null for a collapsed selection', async () => {
    const view = await mount();
    const packaged = view.host.packaged();
    const paragraphId = paragraphIds(view.editor)[0]!;
    view.editor.surface!.setSelection({
      anchor: { paragraphId, offset: 0 },
      head: { paragraphId, offset: 'Cláusula padrão'.length },
    });
    const block = packaged.captureTextBlockFromSelection('Cláusula', { category: 'Contrato' });
    expect(block).toMatchObject({
      name: 'Cláusula',
      text: 'Cláusula padrão',
      category: 'Contrato',
    });
    expect(block!.id).toMatch(/^text-block-/);
    expect(packaged.captureTextBlockFromSelection('Cláusula')!.id).not.toBe(block!.id);

    caretAt(view.editor, 0, 3);
    expect(packaged.captureTextBlockFromSelection('Vazio')).toBeNull();
  });
});
