// Task 12.1: composition helpers (injectEditorCaret, injectChromeTranslate, injectNavigationShift).

import { ChangeDetectionStrategy, Component, effect, viewChild } from '@angular/core';
import { TestBed, type ComponentFixture } from '@angular/core/testing';
import { type DocxEditorInstance } from '@docx-editor.dev/core/editor';
import { en, ptBR } from '@docx-editor.dev/core/i18n';
import { afterEach, beforeEach, describe, expect, test } from 'vitest';
import {
  DocxEditorContentComponent,
  DocxEditorRootDirective,
  DocxEditorViewportComponent,
  injectChromeTranslate,
  injectEditorCaret,
  injectNavigationShift,
  provideDocxEditorI18n,
  type EditorCaret,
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

let fixture: ComponentFixture<object> | undefined;

async function mount<T extends object>(type: new () => T): Promise<ComponentFixture<T>> {
  const created = TestBed.createComponent(type);
  fixture = created as ComponentFixture<object>;
  document.body.append(created.nativeElement as HTMLElement);
  await settle(created, 4);
  return created;
}

describe('composition helpers', () => {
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
});
