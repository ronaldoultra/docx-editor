// Task 8.2: the side panel, the packaged panes, and the object parts in the toolbar. The panel
// follows the selection and the pane requests, closes on its button and on Escape, and gives
// the focus back to the document. Host content replaces the packaged panes and takes the focus
// of an Edit chart request.
import { ChangeDetectionStrategy, Component, Directive, signal, viewChild } from '@angular/core';
import { requestPane, type DocxEditorInstance } from '@docx-editor.dev/core/editor';
import { afterEach, beforeEach, describe, expect, test } from 'vitest';
import { docx, paragraph } from '../../testing/docx';
import { configureZoneless, engineOf, render, settle } from '../../testing/harness';
import { DocxEditorContentComponent } from '../content.component';
import { DocxEditorRootDirective } from '../root.directive';
import { DocxEditorToolbarComponent } from '../toolbar/toolbar.component';
import { DocxEditorViewportComponent } from '../viewport.component';
import { restoreResizeObserver, toolbarOf, useMockResizeObserver } from '../../testing/toolbar';
import { DocxEditorSidePanelComponent } from './side-panel.component';

const SOURCE = docx(paragraph('hello world'));

@Directive()
abstract class Host {
  readonly bytes = SOURCE;
  readonly shown = signal(true);
  closes = 0;
  readonly root = viewChild.required(DocxEditorRootDirective);

  editor(): DocxEditorInstance {
    return engineOf(this.root().context.editor());
  }
}

const IMPORTS = [
  DocxEditorRootDirective,
  DocxEditorViewportComponent,
  DocxEditorContentComponent,
  DocxEditorSidePanelComponent,
];

@Component({
  selector: 'docx-spec-side-panel-host',
  imports: IMPORTS,
  changeDetection: ChangeDetectionStrategy.OnPush,
  template: `<ng-container docxEditorRoot [document]="bytes">
    <docx-editor-viewport><docx-editor-content /></docx-editor-viewport>
    @if (shown()) {
      <aside
        docxEditorSidePanel
        closable
        (closeRequest)="closes = closes + 1; shown.set(false)"
      ></aside>
    }
  </ng-container>`,
})
class PanelHostComponent extends Host {}

@Component({
  selector: 'docx-spec-side-panel-content-host',
  imports: IMPORTS,
  changeDetection: ChangeDetectionStrategy.OnPush,
  template: `<ng-container docxEditorRoot [document]="bytes">
    <docx-editor-viewport><docx-editor-content /></docx-editor-viewport>
    <aside docxEditorSidePanel>
      <label>Custom <input class="docx-spec-custom" /></label>
    </aside>
  </ng-container>`,
})
class ContentHostComponent extends Host {}

@Component({
  selector: 'docx-spec-side-panel-toolbar-host',
  imports: [...IMPORTS, DocxEditorToolbarComponent],
  changeDetection: ChangeDetectionStrategy.OnPush,
  template: `<ng-container docxEditorRoot [document]="bytes">
    <fieldset docxEditorToolbar></fieldset>
    <docx-editor-viewport><docx-editor-content /></docx-editor-viewport>
    <aside docxEditorSidePanel></aside>
  </ng-container>`,
})
class ToolbarHostComponent extends Host {}

async function mount<T extends Host>(component: new () => T) {
  const fixture = await render(component);
  const root: HTMLElement = fixture.nativeElement;
  document.body.append(root);
  const host = fixture.componentInstance;
  return {
    root,
    host,
    fixture,
    panel: () => root.querySelector<HTMLElement>('aside.docx-side-panel'),
    destroy: () => {
      fixture.destroy();
      root.remove();
    },
  };
}

function caretInFirstParagraph(editor: DocxEditorInstance): void {
  const surface = editor.surface!;
  const paragraphId = surface.session.paragraphIds()[0]!;
  surface.setSelection({ anchor: { paragraphId, offset: 1 }, head: { paragraphId, offset: 1 } });
}

describe('docxEditorSidePanel', () => {
  beforeEach(() => configureZoneless());
  afterEach(() => document.body.replaceChildren());

  test('shows the Chart pane, then the chart the selection picks', async () => {
    const view = await mount(PanelHostComponent);
    const panel = view.panel()!;
    expect(panel.getAttribute('data-pane')).toBe('chart');
    expect(panel.getAttribute('aria-label')).toBe('Chart');
    expect(panel.querySelector('.docx-side-panel__title')?.textContent).toBe('Chart');
    expect(panel.querySelector('.docx-chart-pane__empty-title')).not.toBeNull();

    const editor = view.host.editor();
    caretInFirstParagraph(editor);
    expect(editor.exec({ type: 'insertChart', chartType: 'columnClustered' }).ok).toBe(true);
    await settle(view.fixture);
    expect(editor.snapshot().chart).not.toBeNull();
    const pane = panel.querySelector('.docx-chart-pane')!;
    expect(pane.getAttribute('data-chart-version')).not.toBe('');
    expect(
      Array.from(pane.querySelectorAll('section[data-section]')).map((el) =>
        el.getAttribute('data-section')
      )
    ).toEqual(['type', 'elements', 'colors', 'data']);
    // Each part is a field in the pane.
    expect(pane.querySelector('.docx-object-control--compact')).toBeNull();
    const type = pane.querySelector<HTMLSelectElement>('[data-slot="chart.type"] select')!;
    expect(type.disabled).toBe(false);
    expect(type.value).toBe('columnClustered');
    expect(pane.querySelector('[data-slot="chart.data"] .docx-chart-pane__list')).not.toBeNull();
    view.destroy();
  });

  test('a Format shape request switches to the shape pane', async () => {
    const view = await mount(PanelHostComponent);
    requestPane(view.host.editor(), 'shape', { focus: false });
    await settle(view.fixture);
    const panel = view.panel()!;
    expect(panel.getAttribute('data-pane')).toBe('shape');
    expect(panel.getAttribute('aria-label')).toBe('Format shape');
    expect(panel.querySelector('.docx-shape-pane .docx-chart-pane__empty-title')).not.toBeNull();
    view.destroy();
  });

  test('the close button and Escape close the panel and focus the document', async () => {
    const view = await mount(PanelHostComponent);
    const editor = view.host.editor();
    let focused = 0;
    const focus = editor.focus.bind(editor);
    editor.focus = (scope) => {
      focused += 1;
      return focus(scope);
    };
    const close = view.panel()!.querySelector<HTMLButtonElement>('.docx-side-panel__close')!;
    expect(close.getAttribute('aria-label')).toBe('Close the chart pane');
    close.click();
    await settle(view.fixture);
    expect(view.host.closes).toBe(1);
    expect(focused).toBe(1);
    expect(view.panel()).toBeNull();

    view.host.shown.set(true);
    await settle(view.fixture);
    view.panel()!.dispatchEvent(new KeyboardEvent('keydown', { key: 'Escape', bubbles: true }));
    await settle(view.fixture);
    expect(view.host.closes).toBe(2);
    expect(focused).toBe(2);
    view.destroy();
  });

  test('host content replaces the packaged panes and takes the focus of a request', async () => {
    const view = await mount(ContentHostComponent);
    const panel = view.panel()!;
    expect(panel.querySelector('.docx-chart-pane')).toBeNull();
    expect(panel.querySelector('.docx-side-panel__close')).toBeNull();
    requestPane(view.host.editor(), 'chart');
    await settle(view.fixture);
    expect(document.activeElement).toBe(panel.querySelector('.docx-spec-custom'));
    view.destroy();
  });

  test('a selected chart shows its parts in the toolbar as compact controls', async () => {
    useMockResizeObserver();
    try {
      const view = await mount(ToolbarHostComponent);
      const editor = view.host.editor();
      caretInFirstParagraph(editor);
      expect(editor.exec({ type: 'insertChart', chartType: 'columnClustered' }).ok).toBe(true);
      await settle(view.fixture);
      const toolbar = toolbarOf(view.root);
      const type = toolbar.querySelector<HTMLElement>(
        '.docx-object-control[data-slot="chart.type"]'
      );
      expect(type).not.toBeNull();
      expect(type!.classList.contains('docx-object-control--compact')).toBe(true);
      // The label is for screen readers only in the toolbar.
      expect(type!.querySelector('label')!.classList.contains('docx-editor-sr-only')).toBe(true);
      const labels = () =>
        toolbar.querySelector<HTMLButtonElement>('[data-slot="chart.dataLabels"] button')!;
      expect(labels().getAttribute('aria-pressed')).toBe('false');
      labels().click();
      await settle(view.fixture);
      expect(editor.snapshot().chart).not.toBeNull();
      expect(labels().getAttribute('aria-pressed')).toBe('true');
      view.destroy();
    } finally {
      restoreResizeObserver();
    }
  });
});
