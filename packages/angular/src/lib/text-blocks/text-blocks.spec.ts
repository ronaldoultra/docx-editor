// Task 2.6: text blocks on `<docx-editor>`. The `[textBlocks]` pane, plain-text and text box insertion,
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
import { afterEach, beforeEach, describe, expect, test, vi } from 'vitest';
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
const RICH: DocxTextBlock = {
  id: 'rich',
  name: 'Formatado',
  text: 'Nome: obrigatório\nObservação',
  html:
    '<p><b>Nome:</b> <span style="color:#C00000">obrigatório</span></p>' +
    '<p><i>Observação</i></p>',
};
/** Every active part that block html may carry: script, handlers, unsafe and remote URLs. */
const HOSTILE: DocxTextBlock = {
  id: 'hostile',
  name: 'Hostil',
  text: 'Safe link styled',
  html:
    '<p onclick="alert(1)">Safe <a href="javascript:alert(1)">link</a> ' +
    '<img src="data:image/png;base64,iVBORw0KGgo=" onerror="alert(2)">' +
    '<img src="https://evil.example/x.png">' +
    '<span style="background:url(https://evil.example/y.png)">styled</span></p>' +
    '<script>alert(3)</script>',
};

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
  onDragMoved(event: { pointerPosition: { x: number; y: number } }): void;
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

/** The text of each paragraph of the saved document, cell paragraphs included. */
function paragraphTexts(xml: string): string[] {
  return (xml.match(/<w:p[ >][\s\S]*?<\/w:p>/g) ?? []).map((p) =>
    (p.match(/<w:t(?: [^>]*)?>([^<]*)<\/w:t>/g) ?? [])
      .map((t) => t.replace(/<[^>]+>/g, ''))
      .join('')
  );
}

/** The text of each paragraph inside the text boxes of the saved document. */
function textBoxParagraphs(xml: string): string[] {
  const boxes = xml.match(/<w:txbxContent[\s\S]*?<\/w:txbxContent>/g) ?? [];
  return boxes.flatMap((box) => paragraphTexts(box));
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
    expect(received).toEqual([{ block: SIGNATURE, mode: 'text', result: { ok: true } }]);
    expect(view.host.events).toEqual(received);
    expect(paragraphTexts(await documentXml(view.editor))[0]).toBe(
      'ClAssinatura e dataáusula padrão'
    );
  });

  test('insertTextBlock puts single-line text at the caret, with no text box', async () => {
    const view = await mount();
    caretAt(view.editor, 0, 3);
    const result = view.host.packaged().insertTextBlock(SIGNATURE);
    await settle(view.fixture);
    expect(result).toEqual({ ok: true });
    expect(view.host.events).toEqual([{ block: SIGNATURE, mode: 'text', result: { ok: true } }]);
    const xml = await documentXml(view.editor);
    expect(xml).not.toContain('<w:drawing');
    expect(paragraphTexts(xml).slice(0, 2)).toEqual([
      'CláAssinatura e datausula padrão',
      'Second paragraph',
    ]);
    expect(view.editor.snapshot().scope.kind).toBe('body');
  });

  test('insertTextBlock splits multiline text into paragraphs at the caret', async () => {
    const view = await mount();
    caretAt(view.editor, 0, 3);
    const block: DocxTextBlock = { id: 'f', name: 'Formulário', text: 'Nome:\nData:' };
    expect(view.host.packaged().insertTextBlock(block)).toEqual({ ok: true });
    await settle(view.fixture);
    expect(paragraphTexts(await documentXml(view.editor)).slice(0, 3)).toEqual([
      'CláNome:',
      'Data:usula padrão',
      'Second paragraph',
    ]);
  });

  test('markup in the block text stays literal text', async () => {
    const view = await mount();
    caretAt(view.editor, 1, 0);
    const block: DocxTextBlock = {
      id: 'markup',
      name: 'Markup',
      text: '<b>x</b><script>alert(1)</script>',
    };
    expect(view.host.packaged().insertTextBlock(block)).toEqual({ ok: true });
    await settle(view.fixture);
    const xml = await documentXml(view.editor);
    expect(paragraphTexts(xml)[1]).toBe(
      '&lt;b&gt;x&lt;/b&gt;&lt;script&gt;alert(1)&lt;/script&gt;Second paragraph'
    );
    expect(xml).not.toContain('<script');
    expect(xml).not.toContain('<w:b/>');
  });

  test("'textbox' mode puts multiline text in a floating text box", async () => {
    const view = await mount();
    caretAt(view.editor, 0, 3);
    expect(view.host.packaged().insertTextBlock(FORM, 'textbox')).toEqual({ ok: true });
    await settle(view.fixture);
    expect(view.host.events).toEqual([{ block: FORM, mode: 'textbox', result: { ok: true } }]);
    const xml = await documentXml(view.editor);
    expect(xml).toContain('<wp:anchor');
    expect(textBoxParagraphs(xml)).toEqual(['Nome:', 'CPF:']);
    // The body text stays as it was: the text goes only into the text box.
    const body = xml.replace(/<w:txbxContent[\s\S]*?<\/w:txbxContent>/g, '');
    expect(paragraphTexts(body)[0]).toBe('Cláusula padrão');
  });

  test('an html block keeps bold, italic, color, and paragraphs at the caret', async () => {
    const view = await mount();
    caretAt(view.editor, 1, 0);
    expect(view.host.packaged().insertTextBlock(RICH)).toEqual({ ok: true });
    await settle(view.fixture);
    const xml = await documentXml(view.editor);
    expect(xml).not.toContain('<w:drawing');
    expect(paragraphTexts(xml).slice(0, 3)).toEqual([
      'Cláusula padrão',
      'Nome: obrigatório',
      'ObservaçãoSecond paragraph',
    ]);
    expect(xml).toMatch(/<w:b\/>[\s\S]*?<w:t[^>]*>Nome:<\/w:t>/);
    expect(xml).toMatch(/<w:color w:val="C00000"\/>[\s\S]*?<w:t[^>]*>obrigatório<\/w:t>/);
    expect(xml).toMatch(/<w:i\/>[\s\S]*?<w:t[^>]*>Observação<\/w:t>/);
  });

  test("'textbox' mode puts an html block in the text box as plain text", async () => {
    // The engine opens its rich paste lane only in the body story. In a text box the paste
    // degrades to the plain flavor, so the paragraphs arrive without the run formatting.
    const view = await mount();
    caretAt(view.editor, 0, 3);
    expect(view.host.packaged().insertTextBlock(RICH, 'textbox')).toEqual({ ok: true });
    await settle(view.fixture);
    const xml = await documentXml(view.editor);
    const box = xml.match(/<w:txbxContent[\s\S]*?<\/w:txbxContent>/)?.[0] ?? '';
    expect(textBoxParagraphs(xml)).toEqual(['Nome: obrigatório', 'Observação']);
    expect(box).not.toMatch(/<w:b\/>|<w:i\/>|<w:color /);
    const body = xml.replace(/<w:txbxContent[\s\S]*?<\/w:txbxContent>/g, '');
    expect(paragraphTexts(body)[0]).toBe('Cláusula padrão');
  });

  test('one undo removes a whole html block in text mode', async () => {
    const view = await mount();
    caretAt(view.editor, 1, 0);
    const xmlBefore = await documentXml(view.editor);
    expect(view.host.packaged().insertTextBlock(RICH)).toEqual({ ok: true });
    await settle(view.fixture);
    expect(await documentXml(view.editor)).not.toBe(xmlBefore);
    expect(view.editor.exec({ type: 'undo' }).ok).toBe(true);
    await settle(view.fixture);
    expect(paragraphTexts(await documentXml(view.editor)).slice(0, 2)).toEqual([
      'Cláusula padrão',
      'Second paragraph',
    ]);
  });

  test('an html list block keeps its list paragraphs', async () => {
    const view = await mount();
    caretAt(view.editor, 1, 0);
    const list: DocxTextBlock = {
      id: 'list',
      name: 'Lista',
      text: 'Item 1\nItem 2',
      html: '<ul><li>Item 1</li><li>Item 2</li></ul>',
    };
    expect(view.host.packaged().insertTextBlock(list)).toEqual({ ok: true });
    await settle(view.fixture);
    const xml = await documentXml(view.editor);
    const items = (xml.match(/<w:p[ >][\s\S]*?<\/w:p>/g) ?? []).filter((p) => /Item [12]/.test(p));
    expect(items.map((p) => paragraphTexts(p)[0])).toEqual(['Item 1', 'Item 2']);
    for (const item of items) expect(item).toContain('<w:numPr>');
  });

  test('an empty html falls back to the plain text', async () => {
    const view = await mount();
    caretAt(view.editor, 1, 0);
    const block: DocxTextBlock = { ...SIGNATURE, html: '' };
    expect(view.host.packaged().insertTextBlock(block)).toEqual({ ok: true });
    await settle(view.fixture);
    expect(paragraphTexts(await documentXml(view.editor))[1]).toBe(
      'Assinatura e dataSecond paragraph'
    );
  });

  test('the engine paste boundary drops the active content of hostile html', async () => {
    const view = await mount();
    caretAt(view.editor, 1, 0);
    const exec = vi.spyOn(view.editor, 'exec');
    expect(view.host.packaged().insertTextBlock(HOSTILE)).toEqual({ ok: true });
    await settle(view.fixture, 2);
    // The rich lane took the html: no plain fallback ran after it.
    expect(exec.mock.calls.map(([command]) => command.type)).toEqual(['paste']);
    expect(exec.mock.results[0]!.value).toMatchObject({ ok: true, changed: true });
    const parts = unzipSync(new Uint8Array(await view.editor.save()));
    const saved = Object.values(parts)
      .map((bytes) => strFromU8(bytes))
      .join('\n');
    expect(paragraphTexts(strFromU8(parts['word/document.xml']!))[1]).toContain('Safe');
    for (const needle of ['<script', 'alert(', 'onclick', 'javascript:', 'data:image', 'evil.']) {
      expect(saved).not.toContain(needle);
    }
    // The painted pages hold no script, handler, or remote reference either.
    const painted = view.container.querySelector('.docx-pages')!;
    expect(painted.querySelector('script, [onclick], [onerror]')).toBeNull();
    expect(painted.outerHTML).not.toContain('evil.');
    expect(painted.outerHTML).not.toContain('javascript:');
  });

  test('the pane shows the block text and never renders its html', async () => {
    const view = await mount((host) =>
      host.textBlocks.set({ blocks: [HOSTILE], defaultOpen: true })
    );
    const card = view.cards()[0]!;
    expect(card.querySelector('img, b, a, p, script, span[style]')).toBeNull();
    expect(card.textContent).toContain(HOSTILE.text);
    expect(view.pane()!.outerHTML).not.toContain('evil.');
  });

  test('a viewing editor refuses the insertion', async () => {
    const view = await mount((host) => host.mode.set('view'));
    const xmlBefore = await documentXml(view.editor);
    expect(view.host.packaged().insertTextBlock(SIGNATURE)).toEqual({
      ok: false,
      reason: 'readOnly',
    });
    expect(await documentXml(view.editor)).toBe(xmlBefore);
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
      FIRST_PARAGRAPH.x,
      FIRST_PARAGRAPH.y,
      document
    );
    expect(valid).toMatchObject({
      valid: true,
      position: { paragraphId: paragraphIds(view.editor)[0] },
    });
    expect(evaluateTextBlockDropTarget(view.editor, OUTSIDE.x, OUTSIDE.y, document)).toEqual({
      valid: false,
      reason: 'outsidePage',
    });
  });

  test('accepts a table cell paragraph', async () => {
    const view = await mount();
    const point = pointInParagraph(view.editor, 2);
    expect(evaluateTextBlockDropTarget(view.editor, point.x, point.y, document)).toMatchObject({
      valid: true,
      position: { paragraphId: paragraphIds(view.editor)[2] },
    });
  });

  test('refuses a viewing editor', async () => {
    const view = await mount((host) => host.mode.set('view'));
    const target = evaluateTextBlockDropTarget(view.editor, FIRST_PARAGRAPH.x, FIRST_PARAGRAPH.y);
    expect(target).toEqual({ valid: false, reason: 'readOnly' });
  });

  test('accepts suggesting mode', async () => {
    const view = await mount((host) => {
      host.modules.set([REVIEW]);
      host.author.set('Ada');
      host.mode.set('suggesting');
    });
    expect(view.editor.getEditingMode()).toBe('suggesting');
    const { x, y } = FIRST_PARAGRAPH;
    expect(evaluateTextBlockDropTarget(view.editor, x, y).valid).toBe(true);
  });

  test("'textbox' mode refuses suggesting mode, a header story, and a table", async () => {
    const suggesting = await mount((host) => {
      host.modules.set([REVIEW]);
      host.author.set('Ada');
      host.mode.set('suggesting');
    });
    const { x, y } = FIRST_PARAGRAPH;
    expect(evaluateTextBlockDropTarget(suggesting.editor, x, y, null, 'textbox')).toEqual({
      valid: false,
      reason: 'suggestingMode',
    });
    document.body.replaceChildren();

    const header = await mount((host) => host.bytes.set(headerDocx()));
    expect(header.editor.exec({ type: 'editHeaderFooter', position: 'header' }).ok).toBe(true);
    await settle(header.fixture, 2);
    expect(evaluateTextBlockDropTarget(header.editor, x, y, null, 'textbox')).toEqual({
      valid: false,
      reason: 'nonBodyStory',
    });
    document.body.replaceChildren();

    const table = await mount();
    const cell = table.container.querySelector<HTMLElement>('.docx-table-cell')!;
    const fragment = cell.closest<HTMLElement>('.docx-table-fragment') ?? cell;
    fragment.getBoundingClientRect = () => new DOMRect(110, 300, 240, 30);
    hitElement(cell);
    const point = pointInParagraph(table.editor, 2);
    expect(
      evaluateTextBlockDropTarget(table.editor, point.x, point.y, document, 'textbox')
    ).toEqual({
      valid: false,
      reason: 'insideTable',
      invalidRect: { left: 110, top: 300, width: 240, height: 30 },
    });
    expect(evaluateTextBlockDropTarget(table.editor, point.x, point.y, document).valid).toBe(true);
  });

  test('a card drag scrolls the pages at their edge, and the drag end stops it', async () => {
    const view = await mount((host) => {
      host.textBlocks.set({ blocks: [FORM], defaultOpen: true });
    });
    const calls: string[] = [];
    view.editor.dragAutoScroll = (x, y) => calls.push(`follow ${x},${y}`);
    view.editor.stopDragAutoScroll = () => calls.push('stop');
    const pane = paneHandlers(view.fixture);
    pane.onDragMoved({ pointerPosition: OUTSIDE });
    pane.onDragEnded({ dropPoint: OUTSIDE }, FORM);
    await settle(view.fixture, 2);
    expect(calls).toEqual([`follow ${OUTSIDE.x},${OUTSIDE.y}`, 'stop']);
  });

  test('outlines a closed header band under the pointer, keeps the caret, and clears on drop', async () => {
    const view = await mount((host) => {
      host.bytes.set(headerDocx());
      host.textBlocks.set({ blocks: [FORM], defaultOpen: true });
    });
    caretAt(view.editor, 0, 1);
    await settle(view.fixture, 2);
    const before = view.editor.getSelectionRange();
    const xmlBefore = await documentXml(view.editor);

    const band = view.container.querySelector<HTMLElement>('[data-docx-hf]')!;
    band.getBoundingClientRect = () => new DOMRect(110, 60, 600, 40);
    hitElement(band);
    const point = OUTSIDE;
    const target = evaluateTextBlockDropTarget(view.editor, point.x, point.y, document);
    expect(target).toEqual({
      valid: false,
      reason: 'outsidePage',
      invalidRect: { left: 110, top: 60, width: 600, height: 40 },
    });
    expect(view.editor.getSelectionRange()).toEqual(before);

    const pane = paneHandlers(view.fixture);
    pane.onDragMoved({ pointerPosition: point });
    await settle(view.fixture, 2);
    const rect = view.container.querySelector<HTMLElement>('[data-docx-text-block-invalid-rect]')!;
    expect([rect.style.left, rect.style.top, rect.style.width, rect.style.height]).toEqual([
      '110px',
      '60px',
      '600px',
      '40px',
    ]);
    const status = view.container.querySelector<HTMLElement>('[data-docx-text-block-drop-status]')!;
    expect(status.textContent).toBe('Drop the block on a page');
    expect(view.editor.getSelectionRange()).toEqual(before);

    pane.onDragEnded({ dropPoint: point }, FORM);
    await settle(view.fixture, 2);
    expect(view.container.querySelector('[data-docx-text-block-invalid-rect]')).toBeNull();
    expect(status.textContent).toBe('');
    expect(view.host.events).toEqual([
      { block: FORM, mode: 'text', result: { ok: false, reason: 'outsidePage' }, point },
    ]);
    expect(view.editor.getSelectionRange()).toEqual(before);
    expect(await documentXml(view.editor)).toBe(xmlBefore);
  });
});

describe('insertDocxTextBlockAtPoint', () => {
  beforeEach(() => configureZoneless());
  afterEach(() => document.body.replaceChildren());

  test('a drop on the second paragraph inserts the text at the drop offset and emits the point', async () => {
    const view = await mount((host) =>
      host.textBlocks.set({ blocks: [SIGNATURE], defaultOpen: true })
    );
    caretAt(view.editor, 0, 0);
    const point = pointInParagraph(view.editor, 1);
    const offset = view.editor.positionAtPoint(point.x, point.y)!.offset;

    paneHandlers(view.fixture).onDragEnded({ dropPoint: point }, SIGNATURE);
    await settle(view.fixture);
    expect(view.host.events).toEqual([
      { block: SIGNATURE, mode: 'text', result: { ok: true }, point },
    ]);
    const texts = paragraphTexts(await documentXml(view.editor));
    const second = 'Second paragraph';
    expect(texts.slice(0, 2)).toEqual([
      'Cláusula padrão',
      second.slice(0, offset) + 'Assinatura e data' + second.slice(offset),
    ]);
  });

  test('the pane switch picks text box mode, and a drop anchors a text box at the target', async () => {
    const modes: string[] = [];
    const view = await mount((host) =>
      host.textBlocks.set({
        blocks: [FORM],
        defaultOpen: true,
        onInsertModeChange: (mode) => modes.push(mode),
      })
    );
    const option = (mode: string) =>
      view.container.querySelector<HTMLButtonElement>(`[data-docx-text-blocks-mode="${mode}"]`)!;
    expect(option('text').getAttribute('aria-checked')).toBe('true');
    expect(option('text').textContent).toBe('Text only');
    option('textbox').click();
    await settle(view.fixture);
    expect(modes).toEqual(['textbox']);
    expect(option('textbox').getAttribute('aria-checked')).toBe('true');
    expect(option('text').getAttribute('aria-checked')).toBe('false');

    caretAt(view.editor, 0, 0);
    const point = pointInParagraph(view.editor, 1);
    paneHandlers(view.fixture).onDragEnded({ dropPoint: point }, FORM);
    await settle(view.fixture);
    expect(view.host.events).toEqual([
      { block: FORM, mode: 'textbox', result: { ok: true }, point },
    ]);
    const xml = await documentXml(view.editor);
    expect(textBoxParagraphs(xml)).toEqual(['Nome:', 'CPF:']);
    const anchor = xml.indexOf('<wp:anchor');
    expect(anchor).toBeGreaterThan(xml.indexOf('Cláusula padrão'));
    expect(anchor).toBeLessThan(xml.indexOf('<w:tbl>'));
  });

  test('a text box drop puts the box at the pointer, aligned to the top of its line', async () => {
    const offsets = async (point: { x: number; y: number }) => {
      // Snapping off: the box is the planned box, anchored to the margin.
      const view = await mount((host) =>
        host.textBlocks.set({
          blocks: [FORM],
          defaultOpen: true,
          defaultInsertMode: 'textbox',
          snap: false,
        })
      );
      paneHandlers(view.fixture).onDragEnded({ dropPoint: point }, FORM);
      await settle(view.fixture);
      expect(view.host.events[0]?.result).toEqual({ ok: true });
      const xml = await documentXml(view.editor);
      // The fixture has 72 pt margins, so a margin offset plus 72 is a page offset.
      const read = (axis: 'H' | 'V') => {
        const match = xml.match(
          new RegExp(`<wp:position${axis} relativeFrom="margin"><wp:posOffset>(-?\\d+)<`)
        );
        expect(match).not.toBeNull();
        return Number(match![1]) / 12_700 + 72;
      };
      document.body.replaceChildren();
      return { x: read('H'), y: read('V') };
    };
    const line = pointInParagraph((await mount()).editor, 1);
    document.body.replaceChildren();
    // Past the end of the short line: the box follows the pointer, not the last character.
    const pointerX = PAGE_LEFT + (250 * 4) / 3;
    const first = await offsets({ x: pointerX, y: line.y });
    expect(first.x).toBeCloseTo(250, 0);
    // A lower point on the same line gives the same top: the box aligns to the line.
    const lower = await offsets({ x: pointerX + 40, y: line.y + 4 });
    expect(lower.y).toBeCloseTo(first.y, 3);
    expect(lower.x).toBeCloseTo(250 + 30, 0);
    // The box stays on the page: a drop near the right edge moves it left.
    const edge = await offsets({ x: PAGE_LEFT + (500 * 4) / 3, y: line.y });
    expect(edge.x).toBeLessThanOrEqual(612 - 300 + 0.01);
  });

  test('options can hide the switch and start in text box mode', async () => {
    const view = await mount((host) =>
      host.textBlocks.set({
        blocks: [FORM],
        defaultOpen: true,
        insertModeToggle: false,
        defaultInsertMode: 'textbox',
      })
    );
    expect(view.pane()!.querySelector('[data-docx-text-blocks-mode]')).toBeNull();
    caretAt(view.editor, 0, 3);
    await settle(view.fixture, 2);
    view.cards()[0]!.click();
    await settle(view.fixture);
    expect(view.host.events).toEqual([{ block: FORM, mode: 'textbox', result: { ok: true } }]);
    expect(textBoxParagraphs(await documentXml(view.editor))).toEqual(['Nome:', 'CPF:']);
  });

  test('a drop on a table cell inserts the text in the cell', async () => {
    const view = await mount();
    const point = pointInParagraph(view.editor, 2);
    expect(view.host.packaged().insertTextBlockAtPoint(SIGNATURE, point.x, point.y)).toEqual({
      ok: true,
    });
    await settle(view.fixture);
    const xml = await documentXml(view.editor);
    const table = xml.slice(xml.indexOf('<w:tbl>'), xml.indexOf('</w:tbl>'));
    expect(paragraphTexts(table).join('')).toContain('Assinatura e data');
  });

  test('an invalid point changes neither the document nor the selection', async () => {
    const view = await mount();
    caretAt(view.editor, 0, 4);
    const before = view.editor.getSelectionRange();
    const xmlBefore = await documentXml(view.editor);
    const result = view.host.packaged().insertTextBlockAtPoint(FORM, OUTSIDE.x, OUTSIDE.y);
    await settle(view.fixture, 2);
    expect(result).toEqual({ ok: false, reason: 'outsidePage' });
    expect(view.host.events).toEqual([{ block: FORM, mode: 'text', result, point: OUTSIDE }]);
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
    const xmlBefore = await documentXml(engine);
    // Refuse the paste after the selection moved, as the engine does for a locked target.
    const refusing = new Proxy(engine, {
      get(target, key) {
        if (key === 'exec') {
          return (command: Parameters<Editor['exec']>[0]) => {
            moves.push(command.type);
            if (command.type === 'pasteWithoutFormatting')
              return { ok: false, code: 'locked', reason: 'locked' };
            return target.exec(command);
          };
        }
        const value: unknown = Reflect.get(target, key, target);
        return typeof value === 'function' ? value.bind(target) : value;
      },
    });

    const result = insertDocxTextBlockAtPoint(refusing, FORM, point.x, point.y);
    expect(result).toEqual({ ok: false, reason: 'locked' });
    expect(moves).toEqual(['setSelection', 'pasteWithoutFormatting', 'setSelection']);
    expect(engine.getSelectionRange()).toEqual(before);
    expect(await documentXml(engine)).toBe(xmlBefore);
  });

  test('a clipboard refusal of block html restores the previous selection', async () => {
    const view = await mount();
    caretAt(view.editor, 0, 4);
    const before = view.editor.getSelectionRange();
    const point = pointInParagraph(view.editor, 1);
    const moves: string[] = [];
    const engine = view.editor;
    const xmlBefore = await documentXml(engine);
    // The engine refuses html that its clipboard lane cannot use with this exact shape.
    const refusing = new Proxy(engine, {
      get(target, key) {
        if (key === 'exec') {
          return (command: Parameters<Editor['exec']>[0]) => {
            moves.push(command.type);
            if (command.type === 'paste')
              return { ok: false, code: 'unsupported', reason: 'unsupported-content' };
            return target.exec(command);
          };
        }
        const value: unknown = Reflect.get(target, key, target);
        return typeof value === 'function' ? value.bind(target) : value;
      },
    });

    const result = insertDocxTextBlockAtPoint(refusing, RICH, point.x, point.y);
    expect(result).toEqual({ ok: false, reason: 'unsupported-content' });
    // No plain fallback runs after a refusal: only a paste that changed nothing falls back.
    expect(moves).toEqual(['setSelection', 'paste', 'setSelection']);
    expect(engine.getSelectionRange()).toEqual(before);
    expect(await documentXml(engine)).toBe(xmlBefore);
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

  test('a bold selection is captured as plain text, without html', async () => {
    const bold = '<w:p><w:r><w:rPr><w:b/></w:rPr><w:t>Cláusula padrão</w:t></w:r></w:p>';
    const view = await mount((host) => host.bytes.set(docx(bold)));
    const paragraphId = paragraphIds(view.editor)[0]!;
    view.editor.surface!.setSelection({
      anchor: { paragraphId, offset: 0 },
      head: { paragraphId, offset: 'Cláusula padrão'.length },
    });
    const block = view.host.packaged().captureTextBlockFromSelection('Cláusula');
    expect(block).toMatchObject({ name: 'Cláusula', text: 'Cláusula padrão' });
    expect(block).not.toHaveProperty('html');
  });
});
