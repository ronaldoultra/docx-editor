// Tasks 5.2 and 5.3: the guide overlay, the root-level snap state, and the `snap` input of
// `<docx-editor>` and of the text blocks pane. Every spec runs zoneless.
import { ChangeDetectionStrategy, Component, signal } from '@angular/core';
import type { ComponentFixture } from '@angular/core/testing';
import { TestBed } from '@angular/core/testing';
import { By } from '@angular/platform-browser';
import type { DrawingSnapGuide } from '@docx-editor.dev/core';
import type { DocxEditorInstance } from '@docx-editor.dev/core/editor';
import { afterEach, beforeEach, describe, expect, test } from 'vitest';
import { docx, paragraph } from '../../testing/docx';
import { configureZoneless, engineOf, settle } from '../../testing/harness';
import { DocxEditorComponent } from '../docx-editor.component';
import { DocxEditorTextBlocksComponent } from '../text-blocks/text-blocks.component';
import { DocxSnapGuidesComponent } from './snap-guides.component';
import type { DocxEditorSnapInput, DocxEditorSnapOptions } from './snap-options';
import { DocxSnapState } from './snap-state';

const BODY = paragraph('First paragraph') + paragraph('Second paragraph');
const SCALE = 4 / 3;

@Component({
  selector: 'spec-snap-guides-host',
  imports: [DocxEditorComponent],
  changeDetection: ChangeDetectionStrategy.OnPush,
  template: `<docx-editor
    [document]="bytes"
    [snap]="snap()"
    [textBlocks]="{ blocks: [], snap: paneSnap() }"
  />`,
})
class GuidesHost {
  readonly bytes = docx(BODY);
  readonly snap = signal<DocxEditorSnapInput>(undefined);
  readonly paneSnap = signal<boolean | DocxEditorSnapOptions | undefined>(undefined);
}

async function mount(snap?: DocxEditorSnapInput) {
  const fixture = TestBed.createComponent(GuidesHost);
  fixture.componentInstance.snap.set(snap);
  document.body.append(fixture.nativeElement as HTMLElement);
  await settle(fixture);
  const guides = fixture.debugElement.query(By.directive(DocxSnapGuidesComponent));
  const state = guides.injector.get(DocxSnapState);
  const packaged = fixture.debugElement.query(By.directive(DocxEditorComponent))
    .componentInstance as DocxEditorComponent;
  const editor = engineOf(packaged.getEditor());
  editor.setZoom(1);
  await settle(fixture, 2);
  return { fixture, state, editor };
}

function layer(fixture: ComponentFixture<unknown>): HTMLElement | null {
  return (fixture.nativeElement as HTMLElement).querySelector('[data-docx-snap-guides]');
}

function lines(fixture: ComponentFixture<unknown>): HTMLElement[] {
  return [
    ...(fixture.nativeElement as HTMLElement).querySelectorAll<HTMLElement>(
      '.docx-snap-guides__line'
    ),
  ];
}

/** The margin box of the first page, in points from the page corner. */
function margin(editor: DocxEditorInstance) {
  const page = editor.surface!.layout().pages[0]!;
  return { left: page.contentBox.x - page.box.x, top: page.contentBox.y - page.box.y };
}

const GUIDES: readonly DrawingSnapGuide[] = [
  { axis: 'x', positionPt: 100, fromPt: 20, toPt: 220, kind: 'object' },
  { axis: 'x', positionPt: 160, fromPt: 20, toPt: 220, kind: 'page' },
  { axis: 'y', positionPt: 90, fromPt: 40, toPt: 340, kind: 'line' },
];

function px(value: string): number {
  return Number.parseFloat(value);
}

describe('snap guide overlay', () => {
  beforeEach(() => configureZoneless());
  afterEach(() => document.body.replaceChildren());

  test('no guides render before a snap shows them', async () => {
    const { fixture } = await mount();
    expect(layer(fixture)).toBeNull();
  });

  test('guides render as furniture over the pages', async () => {
    const { fixture, state } = await mount();
    state.show(0, GUIDES);
    await settle(fixture);
    const host = layer(fixture)!;
    expect(host).not.toBeNull();
    expect(host.getAttribute('contenteditable')).toBe('false');
    expect(host.getAttribute('aria-hidden')).toBe('true');
    expect(host.getAttribute('data-page-index')).toBe('0');
    expect(host.classList.contains('docx-snap-guides')).toBe(true);
    // Beside the painted pages, not on the page canvas, so it is not printed or saved.
    expect(host.closest('.docx-paginated-surface')).toBeNull();
    expect(host.closest('.docx-content-mount')).not.toBeNull();

    const [first, second, row] = lines(fixture);
    expect(lines(fixture)).toHaveLength(3);
    expect([first!.dataset['axis'], first!.dataset['kind']]).toEqual(['x', 'object']);
    expect([row!.dataset['axis'], row!.dataset['kind']]).toEqual(['y', 'line']);
    // A vertical guide is 1 px wide and as long as its span; a horizontal one is 1 px high.
    expect(px(first!.style.width)).toBe(1);
    expect(px(first!.style.height)).toBeCloseTo(200 * SCALE);
    expect(px(row!.style.height)).toBe(1);
    expect(px(row!.style.width)).toBeCloseTo(300 * SCALE);
    // Positions follow the page points at the paint scale.
    expect(px(second!.style.left) - px(first!.style.left)).toBeCloseTo(60 * SCALE);
    expect(px(row!.style.top) + 0.5 - (px(first!.style.top) - 20 * SCALE)).toBeCloseTo(90 * SCALE);
    expect(px(row!.style.left) - (px(first!.style.left) + 0.5 - 100 * SCALE)).toBeCloseTo(
      40 * SCALE
    );
  });

  test('guides follow the zoom', async () => {
    const { fixture, state, editor } = await mount();
    editor.setZoom(2);
    await settle(fixture, 2);
    state.show(0, GUIDES);
    await settle(fixture);
    const [first, second] = lines(fixture);
    expect(px(second!.style.left) - px(first!.style.left)).toBeCloseTo(60 * SCALE * 2);
  });

  test('clear and an empty list remove the guides', async () => {
    const { fixture, state } = await mount();
    state.show(0, GUIDES);
    await settle(fixture);
    state.clear();
    await settle(fixture);
    expect(layer(fixture)).toBeNull();
    state.show(0, GUIDES);
    await settle(fixture);
    state.show(0, []);
    await settle(fixture);
    expect(layer(fixture)).toBeNull();
  });

  test('an equal guide list keeps the same view', async () => {
    const { state } = await mount();
    state.show(0, GUIDES);
    const view = state.guides();
    state.show(
      0,
      GUIDES.map((guide) => ({ ...guide }))
    );
    expect(state.guides()).toBe(view);
  });
});

describe('snap input', () => {
  beforeEach(() => configureZoneless());
  afterEach(() => document.body.replaceChildren());

  test('by default a box near the left margin snaps to it with a page guide', async () => {
    const { state, editor } = await mount();
    const { left, top } = margin(editor);
    const box = { leftPt: left + 2, topPt: top + 3, widthPt: 80, heightPt: 40 };
    const result = state.snap(editor, { pageIndex: 0, box });
    expect(result.box.leftPt).toBeCloseTo(left);
    expect(result.box.widthPt).toBe(80);
    expect(result.box.heightPt).toBe(40);
    expect(result.guides).toContainEqual(
      expect.objectContaining({ axis: 'x', positionPt: left, kind: 'page' })
    );
  });

  test('bypass leaves the box where it is', async () => {
    const { state, editor } = await mount();
    const { left, top } = margin(editor);
    const box = { leftPt: left + 2, topPt: top + 3, widthPt: 80, heightPt: 40 };
    expect(state.snap(editor, { pageIndex: 0, box, bypass: true })).toEqual({ box, guides: [] });
  });

  test('[snap]="false" gives no snap and no guides', async () => {
    const { fixture, state, editor } = await mount(false);
    expect(state.options()).toBeNull();
    const { left, top } = margin(editor);
    const box = { leftPt: left + 2, topPt: top + 3, widthPt: 80, heightPt: 40 };
    const result = state.snap(editor, { pageIndex: 0, box });
    expect(result).toEqual({ box, guides: [] });
    state.show(0, result.guides);
    await settle(fixture);
    expect(layer(fixture)).toBeNull();
  });

  test('an options object reaches the root state', async () => {
    const { fixture, state } = await mount({ objects: false, thresholdPx: 10 });
    expect(state.options()).toMatchObject({ objects: false, lines: true, thresholdPx: 10 });
    fixture.componentInstance.snap.set(true);
    await settle(fixture);
    expect(state.options()).toMatchObject({ objects: true, thresholdPx: 6 });
  });

  test('the pane uses the root options unless its own snap is set', async () => {
    const { fixture } = await mount(false);
    const pane = fixture.debugElement.query(By.directive(DocxEditorTextBlocksComponent))
      .componentInstance as DocxEditorTextBlocksComponent;
    expect(pane['snapOptions']()).toBeNull();
    fixture.componentInstance.paneSnap.set({ columnGrid: { columns: 12, gutterPt: 12 } });
    await settle(fixture);
    expect(pane['snapOptions']()).toMatchObject({
      lines: true,
      columnGrid: { columns: 12, gutterPt: 12 },
    });
    fixture.componentInstance.paneSnap.set(false);
    await settle(fixture);
    expect(pane['snapOptions']()).toBeNull();
  });
});
