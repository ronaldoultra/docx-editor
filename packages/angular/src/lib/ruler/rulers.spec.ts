// Task 9.4b: the ruler frame and the vertical ruler. Ports the ruler claims of the Vue
// `viewport-rail.test.ts` and `editor-accessibility.test.ts`, and the vertical ruler claim of
// `props-primitives.test.ts`.
import { ChangeDetectionStrategy, Component, signal, viewChild } from '@angular/core';
import { TestBed } from '@angular/core/testing';
import type { DocxEditorInstance } from '@docx-editor.dev/core/editor';
import type { Translations } from '@docx-editor.dev/core/i18n';
import { afterEach, beforeEach, describe, expect, test } from 'vitest';
import { docx, largeDocx, paragraph } from '../../testing/docx';
import { configureZoneless, engineOf, render, settle } from '../../testing/harness';
import { DocxEditorContentComponent } from '../content.component';
import { DocxEditorI18nDirective } from '../i18n';
import { DocxEditorRootDirective } from '../root.directive';
import { DocxEditorViewportComponent } from '../viewport.component';
import { DocxEditorVerticalRulerComponent, DocxRulerFrameComponent } from './rulers.component';
import { DocxVerticalRulerComponent, RULER_WIDTH } from './vertical-ruler.component';

const PAGE_SETUP = {
  pageWidthTwips: 12240,
  pageHeightTwips: 15840,
  orientation: 'portrait' as const,
  marginsTwips: { top: 1440, right: 1440, bottom: 1440, left: 1440 },
};

function press(target: Element, key: string, shiftKey = false): void {
  target.dispatchEvent(
    new KeyboardEvent('keydown', { key, shiftKey, bubbles: true, cancelable: true })
  );
}

@Component({
  selector: 'spec-vertical-ruler-root',
  imports: [
    DocxEditorI18nDirective,
    DocxEditorRootDirective,
    DocxEditorViewportComponent,
    DocxEditorContentComponent,
    DocxEditorVerticalRulerComponent,
  ],
  changeDetection: ChangeDetectionStrategy.OnPush,
  template: `<div [docxEditorI18n]="catalog()">
    <ng-container docxEditorRoot [document]="bytes">
      <docx-editor-vertical-ruler />
      <docx-editor-viewport><docx-editor-content /></docx-editor-viewport>
    </ng-container>
  </div>`,
})
class VerticalRulerHost {
  readonly bytes = docx(paragraph('Margins'));
  readonly catalog = signal<Translations | undefined>(undefined);
  readonly root = viewChild.required(DocxEditorRootDirective);
  editor(): DocxEditorInstance {
    return engineOf(this.root().context.editor());
  }
}

@Component({
  selector: 'spec-ruler-frame-root',
  imports: [
    DocxEditorRootDirective,
    DocxEditorViewportComponent,
    DocxEditorContentComponent,
    DocxRulerFrameComponent,
  ],
  changeDetection: ChangeDetectionStrategy.OnPush,
  template: `<ng-container docxEditorRoot [document]="bytes">
    <docx-ruler-frame><span class="spec-ruler"></span></docx-ruler-frame>
    <docx-editor-viewport><docx-editor-content /></docx-editor-viewport>
  </ng-container>`,
})
class RulerFrameHost {
  readonly bytes = docx(paragraph('Frame'));
  readonly root = viewChild.required(DocxEditorRootDirective);
  editor(): DocxEditorInstance {
    return engineOf(this.root().context.editor());
  }
}

describe('<docx-vertical-ruler>', () => {
  beforeEach(() => configureZoneless());
  afterEach(() => document.body.replaceChildren());

  test('exports RULER_WIDTH and renders from its inputs alone', async () => {
    expect(RULER_WIDTH).toBeGreaterThan(0);
    const fixture = TestBed.createComponent(DocxVerticalRulerComponent);
    fixture.componentRef.setInput('pageSetup', PAGE_SETUP);
    fixture.componentRef.setInput('zoom', 1);
    document.body.append(fixture.nativeElement as HTMLElement);
    await settle(fixture, 1);
    const ruler = document.querySelector<HTMLElement>('.docx-vertical-ruler');
    expect(ruler).not.toBeNull();
    expect(ruler?.getAttribute('aria-label')).toBe('Vertical ruler');
    fixture.destroy();
  });

  test('vertical margin keys commit bounded values and respect disabled controls', async () => {
    const changes: number[] = [];
    let commits = 0;
    const fixture = TestBed.createComponent(DocxVerticalRulerComponent);
    fixture.componentRef.setInput('editable', true);
    fixture.componentInstance.topMarginChange.subscribe((value) => changes.push(value));
    fixture.componentInstance.marginDragEnd.subscribe(() => (commits += 1));
    document.body.append(fixture.nativeElement as HTMLElement);
    await settle(fixture, 1);
    const top = document.querySelector<HTMLElement>('.docx-ruler-marker-topMargin')!;
    press(top, 'Home');
    press(top, 'End');
    press(top, 'ArrowDown', true);
    expect(changes).toEqual([0, 13680, 1439]);
    expect(commits).toBe(3);
    expect(top.getAttribute('aria-valuemin')).toBe('0');
    expect(top.getAttribute('aria-valuemax')).toBe('13680');
    fixture.componentRef.setInput('editable', false);
    await settle(fixture, 1);
    press(top, 'ArrowUp');
    expect(changes).toHaveLength(3);
    expect(top.tabIndex).toBe(-1);
    expect(top.getAttribute('aria-disabled')).toBe('true');
    fixture.destroy();
  });
});

describe('<docx-editor-vertical-ruler>', () => {
  beforeEach(() => configureZoneless());
  afterEach(() => document.body.replaceChildren());

  test('a margin key applies one undo step, and the label follows the catalog', async () => {
    const fixture = await render(VerticalRulerHost);
    const container = fixture.nativeElement as HTMLElement;
    document.body.append(container);
    await settle(fixture);
    const top = container.querySelector<HTMLElement>('.docx-ruler-marker-topMargin')!;
    expect(top).not.toBeNull();
    expect(top.closest('[aria-hidden="true"]')).toBeNull();
    top.focus();
    expect(document.activeElement).toBe(top);
    const before = Number(top.getAttribute('aria-valuenow'));
    press(top, 'ArrowUp');
    await settle(fixture);
    expect(Number(top.getAttribute('aria-valuenow'))).toBe(before + 180);
    fixture.componentInstance.editor().exec({ type: 'undo' });
    await settle(fixture);
    expect(Number(top.getAttribute('aria-valuenow'))).toBe(before);
    fixture.componentInstance.catalog.set({ ruler: { topMargin: 'Górny margines' } });
    await settle(fixture);
    expect(top.getAttribute('aria-label')).toBe('Górny margines');
    fixture.destroy();
  });
});

describe('<docx-ruler-frame>', () => {
  beforeEach(() => configureZoneless());
  afterEach(() => document.body.replaceChildren());

  test('snaps the ruler reservation while a replacement document opens', async () => {
    const fixture = await render(RulerFrameHost);
    const container = fixture.nativeElement as HTMLElement;
    document.body.append(container);
    await settle(fixture);
    expect(container.querySelector('.docx-ruler-frame .spec-ruler')).not.toBeNull();
    const editor = fixture.componentInstance.editor();
    void editor.load(largeDocx());
    expect(editor.snapshot().isOpening).toBe(true);
    await settle(fixture, 1);
    expect(container.querySelector('.docx-ruler-frame--opening')).not.toBeNull();
    const deadline = Date.now() + 10_000;
    while (editor.snapshot().isOpening && Date.now() < deadline) await settle(fixture, 1);
    await settle(fixture, 1);
    expect(container.querySelector('.docx-ruler-frame--opening')).toBeNull();
    expect(container.querySelector('.docx-ruler-frame')).not.toBeNull();
    fixture.destroy();
  });
});
