// Task 8.2: the claims of `packages/vue/test/object-control-types.ts`, as compile-time checks.
// The spec build type-checks this file and its templates (`strictTemplates`): typed slot values,
// `toggle` only on toggle slots, and the snippets of the object controls guide. A wrong type
// fails the build, and an unused `@ts-expect-error` fails it too. The runtime tests check that
// the snippets also render and run.
import { ChangeDetectionStrategy, Component, signal, viewChild } from '@angular/core';
import { TestBed } from '@angular/core/testing';
import { requestPane, type ColorPick } from '@docx-editor.dev/core/editor';
import { afterEach, beforeEach, describe, expect, test } from 'vitest';
import { docx, paragraph } from '../../testing/docx';
import { configureZoneless, engineOf, render, settle } from '../../testing/harness';
import { DocxEditorContentComponent } from '../content.component';
import { DocxEditorRootDirective } from '../root.directive';
import { DocxEditorViewportComponent } from '../viewport.component';
import { DOCX_COLOR_PICKER } from './color-picker.component';
import { injectObjectControl } from './object-control';
import { DocxEditorPaneSectionsComponent } from './pane-sections.component';
import {
  DocxEditorShapeFillComponent,
  DocxEditorShapeOutlineDashComponent,
} from './shape-parts.component';
import { injectPaneRequest } from './side-panel.component';

/** Typed slot values: call it in an injection context. */
function typedControls(): { width: number | null; read: ColorPick | 'none' | null } {
  const width = injectObjectControl('shape.outlineWidth');
  const widthValue: number | null = width.value();
  width.execute(2.25);
  injectObjectControl('chart.axes').toggle();
  // @ts-expect-error A value slot has no toggle.
  void width.toggle;
  // @ts-expect-error A legend position is not any text.
  injectObjectControl('chart.legend').execute('middle');
  const fill = injectObjectControl('shape.fill');
  // A color slot reads back a grid pick or `none`, and still takes a color name.
  const read: ColorPick | 'none' | null = fill.value();
  fill.execute('red');
  return { width: widthValue, read };
}

/** The guide's shape toolbar and pane request. */
@Component({
  selector: 'docx-spec-shape-toolbar-and-popover',
  imports: [
    DocxEditorShapeFillComponent,
    DocxEditorShapeOutlineDashComponent,
    DocxEditorPaneSectionsComponent,
  ],
  changeDetection: ChangeDetectionStrategy.OnPush,
  template: `<div role="toolbar" aria-label="Shape">
      <docx-shape-fill variant="compact" />
      <docx-shape-outline-dash variant="compact" />
    </div>
    @if (open()) {
      <div role="dialog" aria-label="Chart">
        <docx-editor-pane-sections pane="chart" [sections]="['type', 'elements']" />
      </div>
    }`,
})
class ShapeToolbarAndPopoverComponent {
  readonly open = signal(false);

  constructor() {
    injectPaneRequest(() => this.open.set(true), { panes: ['chart'] });
  }
}

/** The guide's color picker: the read value goes to the picker root with no cast. */
@Component({
  selector: 'docx-spec-outline-color',
  imports: [DOCX_COLOR_PICKER],
  changeDetection: ChangeDetectionStrategy.OnPush,
  template: `<div
    docxColorPicker
    [value]="outline.value()"
    [disabled]="!outline.isEnabled()"
    (pick)="outline.execute($event)"
  >
    <button docxColorPickerTrigger [attr.aria-label]="outline.label()"></button>
    <docx-color-picker-content />
  </div>`,
})
class OutlineColorComponent {
  readonly outline = injectObjectControl('shape.outlineColor');
}

@Component({
  selector: 'docx-spec-object-guide-host',
  imports: [
    DocxEditorRootDirective,
    DocxEditorViewportComponent,
    DocxEditorContentComponent,
    ShapeToolbarAndPopoverComponent,
    OutlineColorComponent,
  ],
  changeDetection: ChangeDetectionStrategy.OnPush,
  template: `<ng-container docxEditorRoot [document]="bytes">
    <docx-spec-shape-toolbar-and-popover />
    <docx-spec-outline-color />
    <docx-editor-viewport><docx-editor-content /></docx-editor-viewport>
  </ng-container>`,
})
class GuideHostComponent {
  readonly bytes = docx(paragraph('hello world'));
  readonly root = viewChild.required(DocxEditorRootDirective);
}

describe('object control types (object-control-types.ts)', () => {
  beforeEach(() => configureZoneless());
  afterEach(() => document.body.replaceChildren());

  test('the typed controls run outside an editor and read no value', () => {
    const read = TestBed.runInInjectionContext(typedControls);
    expect(read).toEqual({ width: null, read: null });
  });

  test('the guide snippets render, and a chart request opens the popover', async () => {
    const fixture = await render(GuideHostComponent);
    const root: HTMLElement = fixture.nativeElement;
    document.body.append(root);
    const toolbar = root.querySelector('[role="toolbar"]')!;
    expect(
      Array.from(toolbar.querySelectorAll('.docx-object-control')).map((el) =>
        el.getAttribute('data-slot')
      )
    ).toEqual(['shape.fill', 'shape.outlineDash']);
    expect(toolbar.querySelector('.docx-object-control--compact')).not.toBeNull();
    // No shape is selected, so the controls are disabled.
    expect(toolbar.querySelector<HTMLButtonElement>('.docx-color-picker__trigger')?.disabled).toBe(
      true
    );
    const outline = root.querySelector('docx-spec-outline-color .docx-color-picker__trigger');
    expect(outline?.getAttribute('aria-label')).toBe('Outline color');

    const editor = engineOf(fixture.componentInstance.root().context.editor());
    const surface = editor.surface!;
    const paragraphId = surface.session.paragraphIds()[0]!;
    surface.setSelection({ anchor: { paragraphId, offset: 1 }, head: { paragraphId, offset: 1 } });
    expect(editor.exec({ type: 'insertChart', chartType: 'columnClustered' }).ok).toBe(true);
    // Insert > Chart and Edit chart ask for the pane.
    expect(requestPane(editor, 'chart', { focus: false })).toBe(true);
    await settle(fixture);
    const dialog = root.querySelector('[role="dialog"]');
    expect(dialog).not.toBeNull();
    expect(
      Array.from(dialog!.querySelectorAll('section')).map((el) => el.getAttribute('data-section'))
    ).toEqual(['type', 'elements']);
    expect(dialog!.querySelector('[data-slot="chart.type"] select')).not.toBeNull();
    fixture.destroy();
  });
});
