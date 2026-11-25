// Task 12.1: composition helpers (injectEditorCaret, injectChromeTranslate, injectNavigationShift,
// injectScopedChromeAnchor), core composition re-exports, and <docx-editor> title bar slots.

import { ChangeDetectionStrategy, Component, effect, signal, viewChild } from '@angular/core';
import { TestBed, type ComponentFixture } from '@angular/core/testing';
import {
  PANE_SECTIONS as CORE_PANE_SECTIONS,
  SHAPE_OUTLINE_DASHES as CORE_SHAPE_OUTLINE_DASHES,
  SHAPE_OUTLINE_WIDTHS as CORE_SHAPE_OUTLINE_WIDTHS,
  paneSections as corePaneSections,
  type DocxEditorInstance,
} from '@docx-editor.dev/core/editor';
import { en, ptBR } from '@docx-editor.dev/core/i18n';
import { afterEach, beforeEach, describe, expect, test } from 'vitest';
import {
  DocxEditorComponent,
  DocxEditorContentComponent,
  DocxEditorRootDirective,
  DocxEditorViewportComponent,
  DocxTitleBarLeftDirective,
  DocxTitleBarRightDirective,
  PANE_SECTIONS,
  SHAPE_OUTLINE_DASHES,
  SHAPE_OUTLINE_WIDTHS,
  injectChromeTranslate,
  injectEditorCaret,
  injectNavigationShift,
  injectScopedChromeAnchor,
  paneSections,
  provideDocxEditorI18n,
  type EditorCaret,
  type ScopedChromeAnchorPlacement,
} from '../public-api';
import { docx, paragraph } from '../testing/docx';
import { configureZoneless, engineOf, settle } from '../testing/harness';
import { injectNavigationLayout } from './navigation/navigation-layout';

const SOURCE = docx(paragraph('hello world'));

@Component({
  selector: 'spec-caret-probe',
  changeDetection: ChangeDetectionStrategy.OnPush,
  template: '',
})
class CaretProbeComponent {
  readonly caret = injectEditorCaret();
  readonly seen: Array<EditorCaret | null> = [];
  constructor() {
    effect(() => {
      this.seen.push(this.caret());
    });
  }
}

@Component({
  selector: 'spec-caret-host',
  imports: [
    DocxEditorRootDirective,
    DocxEditorViewportComponent,
    DocxEditorContentComponent,
    CaretProbeComponent,
  ],
  changeDetection: ChangeDetectionStrategy.OnPush,
  template: `<ng-container docxEditorRoot [document]="bytes">
    <docx-editor-viewport>
      <spec-caret-probe />
      <docx-editor-content />
    </docx-editor-viewport>
  </ng-container>`,
})
class CaretHostComponent {
  readonly bytes = SOURCE;
  readonly root = viewChild.required(DocxEditorRootDirective);
  readonly probe = viewChild.required(CaretProbeComponent);
  editor(): DocxEditorInstance {
    return engineOf(this.root().context.editor());
  }
}

@Component({
  selector: 'spec-lone-caret-probe',
  changeDetection: ChangeDetectionStrategy.OnPush,
  template: '',
})
class LoneCaretProbeComponent {
  readonly caret = injectEditorCaret();
  readonly shift = injectNavigationShift();
}

@Component({
  selector: 'spec-chrome-translate-probe',
  providers: [provideDocxEditorI18n(ptBR)],
  changeDetection: ChangeDetectionStrategy.OnPush,
  template: '',
})
class ChromeTranslateProbeComponent {
  readonly plain = injectChromeTranslate();
  readonly overridden = injectChromeTranslate(new Map([['formattingBar.bold', 'Strong']]));
}

@Component({
  selector: 'spec-nav-shift-probe',
  changeDetection: ChangeDetectionStrategy.OnPush,
  template: '',
})
class NavShiftProbeComponent {
  readonly shift = injectNavigationShift();
  readonly layout = injectNavigationLayout();
}

@Component({
  selector: 'spec-nav-shift-host',
  imports: [
    DocxEditorRootDirective,
    DocxEditorViewportComponent,
    DocxEditorContentComponent,
    NavShiftProbeComponent,
  ],
  changeDetection: ChangeDetectionStrategy.OnPush,
  template: `<ng-container docxEditorRoot [document]="bytes">
    <docx-editor-viewport>
      <spec-nav-shift-probe />
      <docx-editor-content />
    </docx-editor-viewport>
  </ng-container>`,
})
class NavShiftHostComponent {
  readonly bytes = SOURCE;
  readonly probe = viewChild.required(NavShiftProbeComponent);
}

@Component({
  selector: 'spec-title-bar-slots-host',
  imports: [DocxEditorComponent, DocxTitleBarLeftDirective, DocxTitleBarRightDirective],
  changeDetection: ChangeDetectionStrategy.OnPush,
  template: `<docx-editor [document]="bytes" [chrome]="chrome()">
    <ng-template docxTitleBarLeft>
      <span data-testid="host-title-left">Logo</span>
    </ng-template>
    <ng-template docxTitleBarRight>
      <button type="button" data-testid="host-title-right">Share</button>
    </ng-template>
  </docx-editor>`,
})
class TitleBarSlotsHostComponent {
  readonly bytes = SOURCE;
  readonly chrome = signal(true);
}

let fixture: ComponentFixture<object> | undefined;

async function mount<T extends object>(type: new () => T): Promise<ComponentFixture<T>> {
  const created = TestBed.createComponent(type);
  fixture = created as ComponentFixture<object>;
  document.body.append(created.nativeElement as HTMLElement);
  await settle(created, 4);
  return created;
}

describe('composition helpers and title bar slots', () => {
  beforeEach(() => configureZoneless());
  afterEach(() => {
    fixture?.destroy();
    fixture = undefined;
    document.body.replaceChildren();
    TestBed.resetTestingModule();
  });

  test('injectEditorCaret updates after typing and ignores unrelated changes', async () => {
    const view = await mount(CaretHostComponent);
    const host = view.componentInstance;
    const editor = host.editor();
    editor.focus();
    editor.exec({ type: 'insertText', text: '!' });
    await settle(view, 4);

    const { seen } = host.probe();
    expect(seen.some((pos) => pos !== null)).toBe(true);
    const last = seen.at(-1)!;
    const head = editor.getSelectionRange()!.head;
    expect(last.blockId).toBe(head.blockId);
    expect(last.paragraphId).toBe(head.blockId);
    expect(last.offset).toBe(head.offset);

    const updates = seen.length;
    editor.setZoom(1.5);
    await settle(view, 4);
    expect(seen.length).toBe(updates);
  });

  test('injectEditorCaret and injectNavigationShift return safe defaults outside a root', async () => {
    const view = await mount(LoneCaretProbeComponent);
    expect(view.componentInstance.caret()).toBeNull();
    expect(view.componentInstance.shift()).toBe(0);
  });

  test('injectChromeTranslate reads the active catalog and applies key overrides', async () => {
    const view = await mount(ChromeTranslateProbeComponent);
    const { plain, overridden } = view.componentInstance;
    expect(plain()('formattingBar.bold')).toBe(ptBR.formattingBar?.bold ?? en.formattingBar.bold);
    expect(overridden()('formattingBar.bold')).toBe('Strong');
    expect(overridden()('formattingBar.italic')).toBe(
      ptBR.formattingBar?.italic ?? en.formattingBar.italic
    );
  });

  test('injectNavigationShift tracks the live navigation shift inside a root', async () => {
    const view = await mount(NavShiftHostComponent);
    const probe = view.componentInstance.probe();
    expect(probe.shift()).toBe(0);
    probe.layout!.setShift(128);
    await settle(view, 2);
    expect(probe.shift()).toBe(128);
  });

  test('public API re-exports composition constants and injectScopedChromeAnchor', () => {
    expect(PANE_SECTIONS).toBe(CORE_PANE_SECTIONS);
    expect(paneSections).toBe(corePaneSections);
    expect(SHAPE_OUTLINE_DASHES).toBe(CORE_SHAPE_OUTLINE_DASHES);
    expect(SHAPE_OUTLINE_WIDTHS).toBe(CORE_SHAPE_OUTLINE_WIDTHS);
    expect(typeof injectScopedChromeAnchor).toBe('function');
    const placement: ScopedChromeAnchorPlacement = 'story-label';
    expect(placement).toBe('story-label');
  });

  test('docxTitleBarLeft and docxTitleBarRight render around the title bar while chrome is on', async () => {
    const view = await mount(TitleBarSlotsHostComponent);
    const root = view.nativeElement as HTMLElement;
    const left = root.querySelector('[data-testid="host-title-left"]');
    const title = root.querySelector('[data-testid="docx-editor-title"]');
    const right = root.querySelector('[data-testid="host-title-right"]');
    expect(left).not.toBeNull();
    expect(title).not.toBeNull();
    expect(right).not.toBeNull();
    expect(left!.compareDocumentPosition(title!) & Node.DOCUMENT_POSITION_FOLLOWING).toBeTruthy();
    expect(title!.compareDocumentPosition(right!) & Node.DOCUMENT_POSITION_FOLLOWING).toBeTruthy();

    view.componentInstance.chrome.set(false);
    await settle(view, 2);
    expect(root.querySelector('[data-testid="host-title-left"]')).toBeNull();
    expect(root.querySelector('[data-testid="host-title-right"]')).toBeNull();
  });
});
