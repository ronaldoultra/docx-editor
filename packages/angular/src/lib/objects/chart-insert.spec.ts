// Task 8.3: Insert > Chart in the toolbar, and the packaged panes commit through the engine. A
// pick inserts the chart, selects it, and asks for the Chart pane without the focus; a chart type
// change in the Chart pane and a fill pick in the Format shape pane each write one undo step.
import { ChangeDetectionStrategy, Component, Directive, viewChild } from '@angular/core';
import {
  CHART_INSERT_CHOICES,
  listenPaneRequests,
  requestPane,
  type DocxEditorInstance,
  type PaneRequest,
} from '@docx-editor.dev/core/editor';
import { strFromU8, strToU8, unzipSync, zipSync } from 'fflate';
import { afterAll, afterEach, beforeAll, beforeEach, describe, expect, test } from 'vitest';
import { installStubChartRenderer } from '../../testing/chart-renderer';
import { docx, paragraph } from '../../testing/docx';
import { configureZoneless, engineOf, render, settle } from '../../testing/harness';
import { pressEscape } from '../../testing/toolbar';
import { DocxEditorContentComponent } from '../content.component';
import { DocxEditorRootDirective } from '../root.directive';
import { DOCX_TOOLBAR_PLACEMENT } from '../toolbar/toolbar-context';
import { DocxEditorViewportComponent } from '../viewport.component';
import { DocxEditorSidePanelComponent } from './side-panel.component';
import { DocxToolbarChartInsertComponent } from './toolbar-chart-insert.component';

const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const WP = 'http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing';
const A = 'http://schemas.openxmlformats.org/drawingml/2006/main';
const WPS = 'http://schemas.microsoft.com/office/word/2010/wordprocessingShape';
const EMU = 12_700;

/** A paragraph that anchors a yellow rectangle in front of the text. */
function shapeDocx(): Uint8Array {
  const shape =
    '<w:r><w:drawing><wp:anchor distT="0" distB="0" distL="0" distR="0" simplePos="0" ' +
    'relativeHeight="1" behindDoc="0" locked="0" layoutInCell="1" allowOverlap="1">' +
    '<wp:simplePos x="0" y="0"/>' +
    '<wp:positionH relativeFrom="margin"><wp:posOffset>0</wp:posOffset></wp:positionH>' +
    `<wp:positionV relativeFrom="margin"><wp:posOffset>${100 * EMU}</wp:posOffset></wp:positionV>` +
    `<wp:extent cx="${200 * EMU}" cy="${60 * EMU}"/><wp:effectExtent l="0" t="0" r="0" b="0"/>` +
    '<wp:wrapNone/><wp:docPr id="1" name="Box"/><wp:cNvGraphicFramePr/>' +
    `<a:graphic><a:graphicData uri="${WPS}"><wps:wsp><wps:cNvSpPr/><wps:spPr>` +
    `<a:xfrm><a:off x="0" y="0"/><a:ext cx="${200 * EMU}" cy="${60 * EMU}"/></a:xfrm>` +
    '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom>' +
    '<a:solidFill><a:srgbClr val="FFE699"/></a:solidFill>' +
    '<a:ln w="12700"><a:solidFill><a:srgbClr val="000000"/></a:solidFill></a:ln>' +
    '</wps:spPr><wps:bodyPr/></wps:wsp></a:graphicData></a:graphic></wp:anchor></w:drawing></w:r>';
  const bytes = unzipSync(docx(paragraph('hello')));
  bytes['word/document.xml'] = strToU8(
    `<w:document xmlns:w="${W}" xmlns:wp="${WP}" xmlns:a="${A}" xmlns:wps="${WPS}"><w:body>` +
      `<w:p>${shape}<w:r><w:t>hello</w:t></w:r></w:p></w:body></w:document>`
  );
  return zipSync(bytes);
}

/** The parts below render as "⋯" panel rows. */
@Directive({
  selector: '[specChartPanelRows]',
  providers: [{ provide: DOCX_TOOLBAR_PLACEMENT, useValue: 'panel' }],
})
class PanelRowsDirective {}

@Directive()
abstract class Host {
  readonly bytes: Uint8Array = docx(paragraph('hello world'));
  readonly root = viewChild.required(DocxEditorRootDirective);

  editor(): DocxEditorInstance {
    return engineOf(this.root().context.editor());
  }
}

const IMPORTS = [
  DocxEditorRootDirective,
  DocxEditorViewportComponent,
  DocxEditorContentComponent,
  DocxToolbarChartInsertComponent,
];

@Component({
  selector: 'docx-spec-chart-insert-host',
  imports: [...IMPORTS, PanelRowsDirective],
  changeDetection: ChangeDetectionStrategy.OnPush,
  template: `<ng-container docxEditorRoot [document]="bytes">
    <div docxToolbarChartInsert className="docx-spec-extra"></div>
    <div specChartPanelRows><div docxToolbarChartInsert></div></div>
    <docx-editor-viewport><docx-editor-content /></docx-editor-viewport>
  </ng-container>`,
})
class InsertHostComponent extends Host {}

@Component({
  selector: 'docx-spec-chart-pane-commit-host',
  imports: [...IMPORTS, DocxEditorSidePanelComponent],
  changeDetection: ChangeDetectionStrategy.OnPush,
  template: `<ng-container docxEditorRoot [document]="bytes">
    <docx-editor-viewport><docx-editor-content /></docx-editor-viewport>
    <aside docxEditorSidePanel></aside>
  </ng-container>`,
})
class PaneHostComponent extends Host {}

@Component({
  selector: 'docx-spec-shape-pane-commit-host',
  imports: [...IMPORTS, DocxEditorSidePanelComponent],
  changeDetection: ChangeDetectionStrategy.OnPush,
  template: `<ng-container docxEditorRoot [document]="bytes">
    <docx-editor-viewport><docx-editor-content /></docx-editor-viewport>
    <aside docxEditorSidePanel></aside>
  </ng-container>`,
})
class ShapeHostComponent extends Host {
  override readonly bytes = shapeDocx();
}

async function mount<T extends Host>(component: new () => T) {
  const fixture = await render(component);
  const root: HTMLElement = fixture.nativeElement;
  document.body.append(root);
  return { root, fixture, editor: fixture.componentInstance.editor() };
}

function caretInFirstParagraph(editor: DocxEditorInstance): void {
  const surface = editor.surface!;
  const paragraphId = surface.session.paragraphIds()[0]!;
  surface.setSelection({ anchor: { paragraphId, offset: 1 }, head: { paragraphId, offset: 1 } });
}

/** The chart parts of the saved package, as one string. */
async function savedCharts(editor: DocxEditorInstance): Promise<string> {
  const files = unzipSync(new Uint8Array(await editor.save()));
  return Object.keys(files)
    .filter((name) => /^word\/charts\/chart\d+\.xml$/.test(name))
    .map((name) => strFromU8(files[name]!))
    .join('');
}

describe('docxToolbarChartInsert', () => {
  // The chart chrome shows only while a chart renderer is installed (`chartsRenderable`).
  let uninstallChartRenderer = () => {};
  beforeAll(() => {
    uninstallChartRenderer = installStubChartRenderer();
  });
  afterAll(() => uninstallChartRenderer());
  beforeEach(() => configureZoneless());
  afterEach(() => document.body.replaceChildren());

  test('a pick inserts the chart, selects it, and asks for the Chart pane without the focus', async () => {
    const { root, fixture, editor } = await mount(InsertHostComponent);
    const requests: PaneRequest[] = [];
    const stop = listenPaneRequests(editor, (request) => requests.push(request));
    caretInFirstParagraph(editor);
    await settle(fixture);

    const part = root.querySelector<HTMLElement>('.docx-toolbar__chart-insert')!;
    const trigger = part.querySelector<HTMLButtonElement>('button[data-slot="insert.chart"]')!;
    expect(trigger.disabled).toBe(false);
    expect(trigger.getAttribute('aria-haspopup')).toBe('menu');
    expect(trigger.getAttribute('aria-label')).toBe(trigger.getAttribute('title'));
    expect(trigger.classList.contains('docx-toolbar__button')).toBe(true);
    expect(trigger.classList.contains('docx-spec-extra')).toBe(true);
    expect(trigger.querySelector('svg')).not.toBeNull();

    trigger.click();
    await settle(fixture);
    const menu = part.querySelector<HTMLElement>('[role="menu"]')!;
    expect(trigger.getAttribute('aria-expanded')).toBe('true');
    expect(trigger.getAttribute('aria-controls')).toBe(menu.id);
    const items = Array.from(menu.querySelectorAll<HTMLButtonElement>('[role="menuitem"]'));
    expect(items.map((item) => item.dataset['value'])).toEqual([...CHART_INSERT_CHOICES]);
    expect(items[1]!.textContent?.trim()).toBe('Bar');
    expect(items[1]!.getAttribute('aria-label')).toContain('Bar');

    items[1]!.click();
    await settle(fixture);
    expect(part.querySelector('[role="menu"]')).toBeNull();
    expect(editor.snapshot().chart).not.toBeNull();
    expect(requests).toEqual([{ pane: 'chart', focus: false }]);
    expect(await savedCharts(editor)).toContain('<c:barDir val="bar"/>');
    stop();
  });

  test('Escape closes the menu and focuses the trigger; the panel row is labeled', async () => {
    const { root, fixture, editor } = await mount(InsertHostComponent);
    caretInFirstParagraph(editor);
    await settle(fixture);
    const [bar, panel] = Array.from(
      root.querySelectorAll<HTMLElement>('.docx-toolbar__chart-insert')
    );
    const trigger = bar!.querySelector<HTMLButtonElement>('button')!;
    trigger.click();
    await settle(fixture);
    const item = bar!.querySelector<HTMLButtonElement>('[role="menuitem"]')!;
    item.focus();
    await pressEscape(item);
    await settle(fixture);
    expect(bar!.querySelector('[role="menu"]')).toBeNull();
    expect(document.activeElement).toBe(trigger);

    const row = panel!.querySelector<HTMLButtonElement>('button')!;
    expect(row.classList.contains('docx-toolbar__more-command')).toBe(true);
    expect(row.querySelector('.docx-toolbar__more-command-label')?.textContent).toBe(
      row.getAttribute('aria-label')
    );
    row.click();
    await settle(fixture);
    expect(panel!.querySelector('[role="menu"]')).not.toBeNull();
  });

  test('a disabled trigger shows the reason and opens no menu', async () => {
    const { root, fixture, editor } = await mount(InsertHostComponent);
    caretInFirstParagraph(editor);
    expect(editor.exec({ type: 'setEditingMode', mode: 'viewing' }).ok).toBe(true);
    await settle(fixture);
    // A read-only document takes no chart.
    const trigger = root.querySelector<HTMLButtonElement>('button[data-slot="insert.chart"]')!;
    expect(trigger.disabled).toBe(true);
    expect(trigger.hasAttribute('data-disabled')).toBe(true);
    expect(trigger.getAttribute('title')).not.toBe(trigger.getAttribute('aria-label'));
    trigger.click();
    await settle(fixture);
    expect(root.querySelector('.docx-toolbar__chart-insert [role="menu"]')).toBeNull();
  });
});

describe('docxToolbarChartInsert without a chart renderer', () => {
  beforeEach(() => configureZoneless());
  afterEach(() => document.body.replaceChildren());

  test('renders nothing, because the pages would show a placeholder', async () => {
    const { root } = await mount(InsertHostComponent);
    expect(root.querySelector('.docx-toolbar__chart-insert')).not.toBeNull();
    expect(root.querySelector('button[data-slot="insert.chart"]')).toBeNull();
  });
});

describe('the packaged panes commit through the engine', () => {
  // The chart chrome shows only while a chart renderer is installed (`chartsRenderable`).
  let uninstallChartRenderer = () => {};
  beforeAll(() => {
    uninstallChartRenderer = installStubChartRenderer();
  });
  afterAll(() => uninstallChartRenderer());
  beforeEach(() => configureZoneless());
  afterEach(() => document.body.replaceChildren());

  test('a chart type change in the Chart pane writes the chart, as one undo step', async () => {
    const { root, fixture, editor } = await mount(PaneHostComponent);
    caretInFirstParagraph(editor);
    expect(editor.exec({ type: 'insertChart', chartType: 'columnClustered' }).ok).toBe(true);
    await settle(fixture);
    const version = editor.snapshot().chart!.version;
    const select = () =>
      root.querySelector<HTMLSelectElement>('.docx-chart-pane [data-slot="chart.type"] select')!;
    expect(select().value).toBe('columnClustered');

    select().value = 'line';
    select().dispatchEvent(new Event('change', { bubbles: true }));
    await settle(fixture);
    expect(editor.snapshot().chart!.version).toBeGreaterThan(version);
    expect(select().value).toBe('line');
    expect(await savedCharts(editor)).toContain('<c:lineChart>');

    expect(editor.exec({ type: 'undo' })).toMatchObject({ ok: true, changed: true });
    await settle(fixture);
    expect(select().value).toBe('columnClustered');
  });

  test('a fill pick in the Format shape pane sets the fill, as one undo step', async () => {
    const { root, fixture, editor } = await mount(ShapeHostComponent);
    const surface = editor.surface!;
    const drawing = surface.layout().pages[0]!.anchoredDrawings![0]!;
    expect(surface.selectDrawing(drawing.drawingNodeId, drawing.paragraphId)).toBe(true);
    requestPane(editor, 'shape', { focus: false });
    await settle(fixture);
    expect(editor.snapshot().image?.shapeFormat?.fill.color).toBe('FFE699');

    const fill = root.querySelector<HTMLElement>('.docx-shape-pane [data-slot="shape.fill"]')!;
    fill.querySelector<HTMLButtonElement>('button[aria-haspopup]')!.click();
    await settle(fixture);
    const swatch = Array.from(
      fill.querySelectorAll<HTMLButtonElement>('button[data-color-swatch]')
    ).find((button) => /^#[0-9A-F]{6}$/i.test(button.dataset['pick'] ?? ''))!;
    const pick = swatch.dataset['pick']!.slice(1).toUpperCase();
    expect(pick).not.toBe('FFE699');
    swatch.click();
    await settle(fixture);
    expect(editor.snapshot().image?.shapeFormat?.fill.color).toBe(pick);

    expect(editor.exec({ type: 'undo' })).toMatchObject({ ok: true, changed: true });
    await settle(fixture);
    expect(editor.snapshot().image?.shapeFormat?.fill.color).toBe('FFE699');
  });
});
