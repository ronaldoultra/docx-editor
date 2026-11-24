// Task 10.5: the claims of packages/vue/test/selection-range-state.test.ts,
// scoped-chrome-anchor.test.ts, and deferred-notifier.test.ts, and the claims of
// editor-composition.test.ts that no other spec has: the editor outside a root, the engine
// identity, and the `paragraphsChange` event.

import {
  ChangeDetectionStrategy,
  Component,
  ElementRef,
  computed,
  effect,
  signal,
  viewChild,
  type Signal,
} from '@angular/core';
import { TestBed } from '@angular/core/testing';
import type { Editor, EditorSnapshot } from '@docx-editor.dev/core/contracts/editor';
import type { DocxEditorInstance } from '@docx-editor.dev/core/editor';
import { afterEach, beforeEach, describe, expect, test, vi } from 'vitest';
import { docx, paragraph } from '../testing/docx';
import { configureZoneless, engineOf, settle } from '../testing/harness';
import { DocxEditorContentComponent } from './content.component';
import { injectDocxEditor } from './context';
import { deferredTick } from './deferred-notifier';
import { injectEditorEvent, injectEditorState } from './editor-state';
import { injectScopedChromeAnchor } from './header-footer/scoped-chrome-anchor';
import { DocxEditorRootDirective } from './root.directive';
import { DocxEditorViewportComponent } from './viewport.component';

const SOURCE = docx(paragraph('hello world'));
const selectRange = (snapshot: EditorSnapshot) => snapshot.selectionRange;

/** Records what a component inside the root reads. */
@Component({ selector: 'spec-root-audit-probe', template: '' })
class ProbeComponent {
  readonly editor = injectDocxEditor();
  readonly offsets: (number | null)[] = [];
  readonly changed: string[][] = [];
  readonly identities: DocxEditorInstance[] = [];
  constructor() {
    const range = injectEditorState(selectRange);
    effect(() => {
      const next = range();
      this.offsets.push(next ? next.head.offset : null);
    });
    effect(() => {
      const instance = this.editor();
      if (instance) this.identities.push(instance);
    });
    injectEditorEvent('paragraphsChange', (event) => this.changed.push([...event.changed]));
  }
}

@Component({
  selector: 'spec-root-audit-host',
  imports: [
    DocxEditorRootDirective,
    DocxEditorViewportComponent,
    DocxEditorContentComponent,
    ProbeComponent,
  ],
  changeDetection: ChangeDetectionStrategy.OnPush,
  template: `<ng-container docxEditorRoot [document]="bytes" (ready)="ready.push($event)">
    <docx-editor-viewport>
      <spec-root-audit-probe />
      <docx-editor-content />
    </docx-editor-viewport>
  </ng-container>`,
})
class RootHost {
  readonly bytes = SOURCE;
  readonly ready: Editor[] = [];
  readonly root = viewChild.required(DocxEditorRootDirective);
  readonly probe = viewChild.required(ProbeComponent);
  editor(): DocxEditorInstance {
    return engineOf(this.root().context.editor());
  }
}

async function mountRoot() {
  const fixture = TestBed.createComponent(RootHost);
  document.body.append(fixture.nativeElement as HTMLElement);
  await settle(fixture);
  return { fixture, host: fixture.componentInstance };
}

describe('editor state through a root', () => {
  beforeEach(() => configureZoneless());
  afterEach(() => document.body.replaceChildren());

  test('a selectionRange reader updates for caret moves only', async () => {
    const { fixture, host } = await mountRoot();
    const editor = host.editor();
    const { offsets } = host.probe();
    const paragraphId = editor.surface!.session.paragraphIds()[0]!;
    const caret = async (offset: number) => {
      const at = { blockId: paragraphId, offset };
      expect(editor.exec({ type: 'setSelection', range: { anchor: at, head: at } }).ok).toBe(true);
      await settle(fixture);
    };
    await caret(3);
    expect(offsets.at(-1)).toBe(3);
    await caret(7);
    expect(offsets.at(-1)).toBe(7);
    expect(editor.snapshot().selectionRange?.head).toEqual({ blockId: paragraphId, offset: 7 });
    const updates = offsets.length;
    expect(editor.setZoom(1.5).ok).toBe(true);
    await settle(fixture);
    expect(editor.snapshot().zoom).toBe(1.5);
    expect(offsets.length).toBe(updates);
  });

  test('the injected editor is the engine object that ready emits, not a proxy', async () => {
    const { host } = await mountRoot();
    const engine = host.editor();
    expect(host.ready).toEqual([engine]);
    expect(host.probe().identities.length).toBeGreaterThan(0);
    expect(host.probe().identities.every((identity) => identity === engine)).toBe(true);
    expect(engine.snapshot()).toBe(engine.snapshot());
  });

  test('paragraphsChange reports the paragraphs that an edit changed', async () => {
    const { fixture, host } = await mountRoot();
    const editor = host.editor();
    expect(host.probe().changed).toEqual([]);
    editor.exec({ type: 'insertText', text: 'X' });
    await settle(fixture);
    const [first] = editor.getParagraphs();
    expect(host.probe().changed).toEqual([[first!.blockId]]);
  });
});

@Component({ selector: 'spec-root-audit-lone-probe', template: '' })
class LoneProbeComponent {
  readonly editor = injectDocxEditor();
}

test('injectDocxEditor gives null outside a root', async () => {
  configureZoneless();
  const fixture = TestBed.createComponent(LoneProbeComponent);
  await settle(fixture);
  expect(fixture.componentInstance.editor()).toBeNull();
});

test('deferredTick coalesces a burst into one notification', async () => {
  let count = 0;
  const notify = deferredTick(() => {
    count++;
  });
  notify();
  notify();
  notify();
  expect(count).toBe(0);
  await new Promise<void>((resolve) => queueMicrotask(resolve));
  expect(count).toBe(1);
});

/** A viewport with an open header and the chrome that the anchor places on its label. */
@Component({
  selector: 'spec-root-audit-anchor',
  template: `<div class="docx-editor__scroll-container">
    <div class="docx-paginated-surface"><div data-docx-hf-active></div></div>
    <div #chrome data-testid="probe" [style]="style()"></div>
  </div>`,
})
class AnchorProbeComponent {
  private readonly chrome = viewChild<ElementRef<HTMLElement>>('chrome');
  readonly style: Signal<Readonly<Record<string, string>>> = injectScopedChromeAnchor(
    computed(() => this.chrome()?.nativeElement),
    (viewport) => viewport.querySelector<HTMLElement>('[data-docx-hf-active]'),
    'story-label'
  );
  writes = 0;
  constructor() {
    effect(() => {
      this.style();
      this.writes += 1;
    });
  }
}

test('a frame that does not move the chrome writes no new placement', async () => {
  configureZoneless();
  const rect = vi
    .spyOn(HTMLElement.prototype, 'getBoundingClientRect')
    .mockImplementation(function (this: HTMLElement) {
      if (this.hasAttribute('data-docx-hf-active')) return new DOMRect(120, 80, 500, 30);
      if (this.classList.contains('docx-editor__scroll-container'))
        return new DOMRect(0, 0, 800, 600);
      return new DOMRect(0, 0, 0, 0);
    });
  const frame = () => new Promise<void>((resolve) => requestAnimationFrame(() => resolve()));
  try {
    const fixture = TestBed.createComponent(AnchorProbeComponent);
    const element = fixture.nativeElement as HTMLElement;
    document.body.append(element);
    await settle(fixture);
    await frame();
    await settle(fixture);
    expect(element.querySelector<HTMLElement>('[data-testid="probe"]')!.style.left).toBe('120px');
    const viewport = element.querySelector<HTMLElement>('.docx-editor__scroll-container')!;
    const settled = fixture.componentInstance.writes;
    for (let i = 0; i < 3; i += 1) {
      viewport.dispatchEvent(new Event('scroll'));
      await frame();
      await settle(fixture);
    }
    expect(fixture.componentInstance.writes).toBe(settled);
  } finally {
    rect.mockRestore();
    document.body.replaceChildren();
  }
});
