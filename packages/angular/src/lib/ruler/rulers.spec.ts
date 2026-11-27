// Task 9.4b: the ruler frame and the vertical ruler, with the ruler claims of the viewport rail
// and the editor accessibility, and the vertical ruler claim of the primitive inputs. Task 9.4c:
// the horizontal ruler claim of the primitive inputs. Task 9.6: the `rulers` claims of the live
// inputs and the packaged host.
import { ChangeDetectionStrategy, Component, signal, viewChild } from '@angular/core';
import { TestBed } from '@angular/core/testing';
import type { DocxEditorInstance } from '@docx-editor.dev/core/editor';
import type { Translations } from '@docx-editor.dev/core/i18n';
import { afterEach, beforeEach, describe, expect, test } from 'vitest';
import { docx, largeDocx, paragraph } from '../../testing/docx';
import { configureZoneless, engineOf, render, settle } from '../../testing/harness';
import { DocxEditorContentComponent } from '../content.component';
import { DocxEditorComponent } from '../docx-editor.component';
import { DocxEditorI18nDirective } from '../i18n';
import { DocxEditorRootDirective } from '../root.directive';
import { DocxEditorViewportComponent } from '../viewport.component';
import { DocxHorizontalRulerComponent } from './horizontal-ruler.component';
import {
  DocxEditorHorizontalRulerComponent,
  DocxEditorVerticalRulerComponent,
  DocxRulerFrameComponent,
} from './rulers.component';
import { DocxVerticalRulerComponent, RULER_WIDTH } from './vertical-ruler.component';

const PAGE_SETUP = {
  pageWidthTwips: 12240,
  pageHeightTwips: 15840,
  orientation: 'portrait' as const,
  marginsTwips: { top: 1440, right: 1440, bottom: 1440, left: 1440 },
};

function pointer(target: EventTarget, type: string, clientX = 0): void {
  target.dispatchEvent(new MouseEvent(type, { clientX, bubbles: true, cancelable: true }));
}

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
  selector: 'spec-horizontal-ruler-root',
  imports: [
    DocxEditorRootDirective,
    DocxEditorViewportComponent,
    DocxEditorContentComponent,
    DocxEditorHorizontalRulerComponent,
  ],
  changeDetection: ChangeDetectionStrategy.OnPush,
  template: `<ng-container docxEditorRoot [document]="bytes">
    <docx-editor-horizontal-ruler [styles]="{ transform: 'scale(1)' }" />
    <docx-editor-viewport><docx-editor-content /></docx-editor-viewport>
  </ng-container>`,
})
class HorizontalRulerHost {
  readonly bytes = docx(paragraph('Indents'));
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

@Component({
  selector: 'spec-packaged-rulers',
  imports: [DocxEditorComponent],
  changeDetection: ChangeDetectionStrategy.OnPush,
  template: `<docx-editor [document]="bytes" [rulers]="rulers()" [chrome]="chrome()" />`,
})
class PackagedRulersHost {
  readonly bytes = docx(paragraph('Rulers'));
  readonly rulers = signal(true);
  readonly chrome = signal(true);
  readonly packaged = viewChild.required(DocxEditorComponent);
  editor(): DocxEditorInstance {
    return engineOf(this.packaged().getEditor());
  }
}

const RULER_ROW = '[data-testid="docx-editor-ruler-row"]';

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

describe('<docx-horizontal-ruler>', () => {
  beforeEach(() => configureZoneless());
  afterEach(() => document.body.replaceChildren());

  test('renders ticks from its inputs alone', async () => {
    const fixture = TestBed.createComponent(DocxHorizontalRulerComponent);
    fixture.componentRef.setInput('pageSetup', PAGE_SETUP);
    fixture.componentRef.setInput('zoom', 1);
    document.body.append(fixture.nativeElement as HTMLElement);
    await settle(fixture, 1);
    const ruler = document.querySelector<HTMLElement>('.docx-horizontal-ruler');
    expect(ruler).not.toBeNull();
    expect(ruler?.style.marginInline).toBe('auto');
    expect(ruler?.style.flexShrink).toBe('0');
    expect(ruler?.style.width).toBe('816px');
    expect(ruler?.getAttribute('aria-label')).toBe('Horizontal ruler');
    // Without a paragraph, the ruler shows no handles.
    expect(document.querySelector('.docx-ruler-indent')).toBeNull();
    fixture.destroy();
  });

  test('indent keys emit snapped indents, and a read-only ruler keeps its handles inert', async () => {
    const changes: { left: number; right: number; firstLine: number }[] = [];
    let commits = 0;
    const fixture = TestBed.createComponent(DocxHorizontalRulerComponent);
    fixture.componentRef.setInput('pageSetup', PAGE_SETUP);
    fixture.componentRef.setInput('showIndentHandles', true);
    fixture.componentRef.setInput('indentEditable', true);
    fixture.componentRef.setInput('indent', { left: 720, right: 0, firstLine: 0 });
    fixture.componentInstance.indentChange.subscribe((value) => changes.push({ ...value }));
    fixture.componentInstance.indentDragEnd.subscribe(() => (commits += 1));
    document.body.append(fixture.nativeElement as HTMLElement);
    await settle(fixture, 1);
    const handles = [...document.querySelectorAll<HTMLElement>('[role="slider"]')];
    expect(handles.map((handle) => handle.getAttribute('aria-label'))).toEqual([
      'First line indent',
      'Hanging indent',
      'Left indent',
      'Right indent',
    ]);
    const box = document.querySelector<HTMLElement>('.docx-ruler-indent--box')!;
    expect(box.getAttribute('aria-valuenow')).toBe('720');
    expect(box.getAttribute('aria-valuetext')).toBe('0.50"');
    press(box, 'ArrowRight');
    press(box, 'ArrowLeft', true);
    expect(changes).toEqual([
      { left: 900, right: 0, firstLine: 0 },
      { left: 719, right: 0, firstLine: 0 },
    ]);
    expect(commits).toBe(2);
    fixture.componentRef.setInput('indentEditable', false);
    await settle(fixture, 1);
    press(box, 'ArrowRight');
    expect(changes).toHaveLength(2);
    expect(box.tabIndex).toBe(-1);
    expect(box.getAttribute('aria-disabled')).toBe('true');
    fixture.destroy();
  });

  test('a margin drag emits bounded margins and ends once; a tab double click removes it', async () => {
    const lefts: number[] = [];
    const removed: number[] = [];
    let ends = 0;
    const fixture = TestBed.createComponent(DocxHorizontalRulerComponent);
    fixture.componentRef.setInput('pageSetup', PAGE_SETUP);
    fixture.componentRef.setInput('editable', true);
    fixture.componentRef.setInput('tabMarks', [{ position: 2880, alignment: 'center' }]);
    fixture.componentInstance.leftMarginChange.subscribe((value) => lefts.push(value));
    fixture.componentInstance.marginDragEnd.subscribe(() => (ends += 1));
    fixture.componentInstance.tabMarkRemove.subscribe((value) => removed.push(value));
    document.body.append(fixture.nativeElement as HTMLElement);
    await settle(fixture, 1);
    pointer(document.querySelector('.docx-ruler-margin-left')!, 'pointerdown');
    await settle(fixture, 1);
    pointer(document, 'pointermove', 144);
    pointer(document, 'pointermove', 9999);
    pointer(document, 'pointerup');
    await settle(fixture, 1);
    pointer(document, 'pointermove', 96);
    expect(lefts).toEqual([2160, 12240 - 1440 - 720]);
    expect(ends).toBe(1);
    const tab = document.querySelector<HTMLElement>('.docx-ruler-tab')!;
    expect(tab.textContent?.trim()).toBe('C');
    tab.dispatchEvent(new MouseEvent('dblclick', { bubbles: true }));
    expect(removed).toEqual([2880]);
    fixture.destroy();
  });
});

describe('<docx-editor-horizontal-ruler>', () => {
  beforeEach(() => configureZoneless());
  afterEach(() => document.body.replaceChildren());

  test('an indent key and a margin drag each apply one undo step', async () => {
    const fixture = await render(HorizontalRulerHost);
    const container = fixture.nativeElement as HTMLElement;
    document.body.append(container);
    await settle(fixture);
    const editor = fixture.componentInstance.editor();
    const ids = editor.surface!.session.paragraphIds();
    const at = { paragraphId: ids[0]!, offset: 1 };
    editor.surface!.setSelection({ anchor: at, head: at });
    await settle(fixture);
    const ruler = container.querySelector<HTMLElement>('.docx-ruler-frame .docx-horizontal-ruler')!;
    expect(ruler).not.toBeNull();
    expect(ruler.style.transform).toBe('scale(1) translateX(0px)');
    const box = container.querySelector<HTMLElement>('.docx-ruler-indent--box')!;
    expect(box).not.toBeNull();
    expect(box.getAttribute('aria-valuenow')).toBe('0');
    press(box, 'ArrowRight');
    await settle(fixture);
    expect(box.getAttribute('aria-valuenow')).toBe('180');
    editor.exec({ type: 'undo' });
    await settle(fixture);
    expect(box.getAttribute('aria-valuenow')).toBe('0');

    const left = editor.snapshot().pageSetup!.marginsTwips.left;
    pointer(container.querySelector('.docx-ruler-margin-left')!, 'pointerdown');
    await settle(fixture, 1);
    const origin = ruler.getBoundingClientRect().left;
    pointer(document, 'pointermove', origin + 144);
    await settle(fixture, 1);
    // The drag shows its margin before it applies it.
    expect(editor.snapshot().pageSetup!.marginsTwips.left).toBe(left);
    pointer(document, 'pointerup');
    await settle(fixture);
    expect(editor.snapshot().pageSetup!.marginsTwips.left).toBe(2160);
    editor.exec({ type: 'undo' });
    await settle(fixture);
    expect(editor.snapshot().pageSetup!.marginsTwips.left).toBe(left);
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

describe('<docx-editor> rulers', () => {
  beforeEach(() => configureZoneless());
  afterEach(() => document.body.replaceChildren());

  test('hides both rulers at start, and Review > Show rulers shows and hides them', async () => {
    const fixture = await render(PackagedRulersHost);
    const container = fixture.nativeElement as HTMLElement;
    document.body.append(container);
    await settle(fixture);
    const editor = fixture.componentInstance.editor();
    expect(editor.snapshot().showRulers).toBe(false);
    expect(container.querySelector(RULER_ROW)).toBeNull();
    expect(container.querySelector('.docx-vertical-ruler')).toBeNull();

    const review = container.querySelector<HTMLElement>(
      '[data-menu="review"] .docx-menubar__trigger'
    );
    expect(review).not.toBeNull();
    review!.dispatchEvent(new KeyboardEvent('keydown', { key: 'Enter', bubbles: true }));
    await settle(fixture);
    const row = () => container.querySelector<HTMLElement>('[data-slot="review.rulers"]');
    expect(row()?.getAttribute('role')).toBe('menuitemcheckbox');
    expect(row()?.getAttribute('aria-checked')).toBe('false');
    expect(row()?.textContent).toContain('Show rulers');
    row()!.click();
    await settle(fixture);
    expect(editor.snapshot().showRulers).toBe(true);
    expect(container.querySelector(`${RULER_ROW} .docx-horizontal-ruler`)).not.toBeNull();
    expect(container.querySelector('.docx-vertical-ruler')).not.toBeNull();

    editor.exec({ type: 'toggleRulers' });
    await settle(fixture);
    expect(container.querySelector(RULER_ROW)).toBeNull();
    expect(container.querySelector('.docx-vertical-ruler')).toBeNull();
    fixture.destroy();
  });

  test('shows both rulers once turned on; rulers and chrome false remove them', async () => {
    const fixture = await render(PackagedRulersHost);
    const container = fixture.nativeElement as HTMLElement;
    document.body.append(container);
    await settle(fixture);
    fixture.componentInstance.editor().exec({ type: 'toggleRulers' });
    await settle(fixture);
    expect(container.querySelector(`${RULER_ROW} .docx-horizontal-ruler`)).not.toBeNull();
    expect(container.querySelector('.docx-vertical-ruler')).not.toBeNull();

    fixture.componentInstance.rulers.set(false);
    await settle(fixture);
    expect(container.querySelector(RULER_ROW)).toBeNull();
    expect(container.querySelector('.docx-vertical-ruler')).toBeNull();

    fixture.componentInstance.rulers.set(true);
    fixture.componentInstance.chrome.set(false);
    await settle(fixture);
    expect(container.querySelector(RULER_ROW)).toBeNull();
    expect(container.querySelector('.docx-vertical-ruler')).toBeNull();
    fixture.destroy();
  });

  test('clamps the rulers with the page on a narrow viewport', async () => {
    const descriptor = Object.getOwnPropertyDescriptor(HTMLElement.prototype, 'clientWidth');
    Object.defineProperty(HTMLElement.prototype, 'clientWidth', {
      configurable: true,
      get: () => 400,
    });
    try {
      const fixture = await render(PackagedRulersHost);
      const container = fixture.nativeElement as HTMLElement;
      document.body.append(container);
      await settle(fixture);
      fixture.componentInstance.editor().exec({ type: 'toggleRulers' });
      await settle(fixture);
      const row = container.querySelector<HTMLElement>(RULER_ROW);
      const horizontal = container.querySelector<HTMLElement>('.docx-horizontal-ruler');
      expect(row?.style.display).toBe('');
      expect(horizontal?.style.marginInline).toBe('auto');
      expect(container.querySelector('.docx-vertical-ruler')).toBeNull();
      fixture.destroy();
    } finally {
      if (descriptor) Object.defineProperty(HTMLElement.prototype, 'clientWidth', descriptor);
      else delete (HTMLElement.prototype as { clientWidth?: number }).clientWidth;
    }
  });
});
