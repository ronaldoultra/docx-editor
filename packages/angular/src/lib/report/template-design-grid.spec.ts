// The design grid of the report template designer (`report-designer-snap-grid` task 1.3):
// a column grid painted as page furniture, under the content, that no copy and no save holds.
import { ChangeDetectionStrategy, Component, signal, viewChild } from '@angular/core';
import { TestBed, type ComponentFixture } from '@angular/core/testing';
import type { DrawingColumnGrid } from '@docx-editor.dev/core';
import { createTemplateDesigner, type DocxEditorInstance } from '@docx-editor.dev/core/editor';
import { afterEach, beforeEach, describe, expect, test } from 'vitest';
import { docx, paragraph } from '../../testing/docx';
import { configureZoneless, engineOf, settle } from '../../testing/harness';
import { DocxEditorComponent } from '../docx-editor.component';

const SOURCE = docx(paragraph('first line') + paragraph('second line'));
const OTHER = docx(paragraph('another document'));
const GRID: DrawingColumnGrid = { columns: 12, gutterPt: 12, rowPitchPt: 18 };

@Component({
  selector: 'spec-template-design-grid-host',
  imports: [DocxEditorComponent],
  changeDetection: ChangeDetectionStrategy.OnPush,
  template: `<docx-editor [document]="bytes()" />`,
})
class DesignGridHost {
  readonly bytes = signal<Uint8Array>(SOURCE);
  readonly packaged = viewChild.required(DocxEditorComponent);
  editor(): DocxEditorInstance {
    return engineOf(this.packaged().getEditor());
  }
}

async function mount(): Promise<{
  fixture: ComponentFixture<DesignGridHost>;
  container: HTMLElement;
  editor: DocxEditorInstance;
}> {
  const fixture = TestBed.createComponent(DesignGridHost);
  const container = fixture.nativeElement as HTMLElement;
  document.body.append(container);
  await settle(fixture);
  return { fixture, container, editor: fixture.componentInstance.editor() };
}

function grids(container: HTMLElement): HTMLElement[] {
  return [...container.querySelectorAll<HTMLElement>('.docx-column-grid')];
}

/** jsdom has no DataTransfer: a plain store takes the copy. */
function clipboard() {
  const store = new Map<string, string>();
  return {
    setData: (type: string, value: string) => void store.set(type, value),
    getData: (type: string) => store.get(type) ?? '',
    get types() {
      return [...store.keys()];
    },
    items: [],
    files: [],
  };
}

function copyAll(container: HTMLElement, editor: DocxEditorInstance): Map<string, string> {
  const surface = editor.surface!;
  const ids = surface.session.paragraphIds();
  surface.setSelection({
    anchor: { paragraphId: ids[0]!, offset: 0 },
    head: { paragraphId: ids.at(-1)!, offset: 'second line'.length },
  });
  const data = clipboard();
  const event = new Event('copy', { bubbles: true, cancelable: true }) as ClipboardEvent;
  Object.defineProperty(event, 'clipboardData', { value: data });
  container.querySelector('.docx-pages')!.dispatchEvent(event);
  return new Map(data.types.map((type) => [type, data.getData(type)]));
}

describe('template design grid', () => {
  beforeEach(() => configureZoneless());
  afterEach(() => document.body.replaceChildren());

  test('show and hide repaint the grid without a document change or an undo step', async () => {
    const { fixture, container, editor } = await mount();
    expect(grids(container)).toEqual([]);
    const text = editor.surface!.session.bodyText();

    const designer = await createTemplateDesigner(editor);
    expect(designer.setDesignGrid(GRID)).toBe(true);
    await settle(fixture);

    const [layer] = grids(container);
    expect(layer).toBeDefined();
    expect(layer!.querySelectorAll('.docx-column-grid-column')).toHaveLength(24);
    expect(layer!.querySelectorAll('.docx-column-grid-rows')).toHaveLength(1);
    expect(layer!.hasAttribute('data-docx-marker')).toBe(true);
    expect(layer!.getAttribute('contenteditable')).toBe('false');
    expect(layer!.getAttribute('aria-hidden')).toBe('true');
    expect(layer!.closest('[data-paragraph-id]')).toBeNull();
    // Under the document content: the grid comes before the content box on the sheet.
    const content = layer!.parentElement!.querySelector('.docx-page-content')!;
    expect(layer!.compareDocumentPosition(content) & Node.DOCUMENT_POSITION_FOLLOWING).toBe(
      Node.DOCUMENT_POSITION_FOLLOWING
    );

    expect(designer.setDesignGrid(null)).toBe(true);
    await settle(fixture);
    expect(grids(container)).toEqual([]);
    expect(editor.surface!.session.bodyText()).toBe(text);
    expect(editor.snapshot().canUndo).toBe(false);
  });

  test('a surface that mounts later starts with no grid', async () => {
    const { fixture, container, editor } = await mount();
    const designer = await createTemplateDesigner(editor);
    designer.setDesignGrid(GRID);
    await settle(fixture);
    expect(grids(container).length).toBeGreaterThan(0);

    fixture.componentInstance.bytes.set(OTHER);
    await settle(fixture);
    await settle(fixture);
    const next = fixture.componentInstance.editor();
    expect(next.surface!.session.bodyText()).toContain('another document');
    expect(next.surface!.designGrid()).toBeNull();
    expect(grids(container)).toEqual([]);
  });

  test('a select-all copy and a save hold no grid content', async () => {
    const { fixture, container, editor } = await mount();
    const plainCopy = copyAll(container, editor);
    const plainSave = new Uint8Array(await editor.save());

    const designer = await createTemplateDesigner(editor);
    designer.setDesignGrid(GRID);
    await settle(fixture);
    expect(grids(container).length).toBeGreaterThan(0);

    const gridCopy = copyAll(container, editor);
    expect(gridCopy.size).toBeGreaterThan(0);
    expect(gridCopy).toEqual(plainCopy);
    for (const value of gridCopy.values()) expect(value).not.toContain('docx-column-grid');
    expect(new Uint8Array(await editor.save())).toEqual(plainSave);
  });
});
