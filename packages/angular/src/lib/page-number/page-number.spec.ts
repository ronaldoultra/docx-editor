// Task 9.4a: the page number. Ports the claims of the Vue `page-number.test.ts` and
// `page-number-opening.test.ts`.
import { ChangeDetectionStrategy, Component, signal, viewChild } from '@angular/core';
import { TestBed, type ComponentFixture } from '@angular/core/testing';
import type { DocxEditorInstance } from '@docx-editor.dev/core/editor';
import { afterEach, beforeEach, describe, expect, test } from 'vitest';
import { docx, largeDocx, paragraph, slicedDocx } from '../../testing/docx';
import { configureZoneless, engineOf, render, settle } from '../../testing/harness';
import { DocxEditorContentComponent } from '../content.component';
import { DocxEditorComponent } from '../docx-editor.component';
import { injectEditorState } from '../editor-state';
import { DocxEditorRootDirective, type DocxEditorTranslate } from '../root.directive';
import { DocxEditorViewportComponent } from '../viewport.component';
import { DocxEditorPageNumberComponent } from './page-number.component';

const pageBreak = '<w:p><w:r><w:br w:type="page"/></w:r></w:p>';
const THREE_PAGES = docx(
  paragraph('one') + pageBreak + paragraph('two') + pageBreak + paragraph('three')
);

const PARTS = [
  DocxEditorRootDirective,
  DocxEditorViewportComponent,
  DocxEditorContentComponent,
  DocxEditorPageNumberComponent,
];

@Component({
  selector: 'spec-page-number-beside',
  imports: PARTS,
  changeDetection: ChangeDetectionStrategy.OnPush,
  template: `<ng-container docxEditorRoot [document]="bytes" [translate]="translate()">
    <div class="host-workspace" style="position: relative">
      <docx-editor-viewport>
        <docx-editor-content />
      </docx-editor-viewport>
      <docx-editor-page-number className="host-chip" />
    </div>
  </ng-container>`,
})
class BesideHost {
  bytes = THREE_PAGES;
  readonly translate = signal<DocxEditorTranslate | undefined>(undefined);
  readonly root = viewChild.required(DocxEditorRootDirective);
  editor(): DocxEditorInstance {
    return engineOf(this.root().context.editor());
  }
}

@Component({
  selector: 'spec-page-number-inside',
  imports: PARTS,
  changeDetection: ChangeDetectionStrategy.OnPush,
  template: `<ng-container docxEditorRoot [document]="bytes">
    <div [class]="workspaceClass" style="position: relative">
      <docx-editor-viewport>
        <docx-editor-content />
        @if (shown()) {
          <docx-editor-page-number />
        }
      </docx-editor-viewport>
    </div>
  </ng-container>`,
})
class InsideHost {
  readonly bytes = THREE_PAGES;
  workspaceClass = 'host-workspace';
  readonly shown = signal(true);
}

@Component({
  selector: 'spec-page-number-scoped',
  imports: PARTS,
  changeDetection: ChangeDetectionStrategy.OnPush,
  template: `<ng-container docxEditorRoot [document]="bytes">
    <div class="docx-editor host-workspace" style="position: relative">
      <docx-editor-viewport>
        <docx-editor-content />
        <docx-editor-page-number />
      </docx-editor-viewport>
    </div>
  </ng-container>`,
})
class ScopedHost {
  readonly bytes = THREE_PAGES;
}

@Component({
  selector: 'spec-page-number-packaged',
  imports: [DocxEditorComponent],
  changeDetection: ChangeDetectionStrategy.OnPush,
  template: `<docx-editor [document]="bytes" />`,
})
class PackagedHost {
  readonly bytes = THREE_PAGES;
}

/** Every total a counter renders, from the published page total. */
const rendered: number[] = [];

@Component({
  selector: 'spec-page-total',
  changeDetection: ChangeDetectionStrategy.OnPush,
  template: `<span data-testid="page-total">{{ record(total()) }}</span>`,
})
class PageTotal {
  protected readonly total = injectEditorState((snapshot) => snapshot.page.total);
  protected record(total: number): number {
    rendered.push(total);
    return total;
  }
}

@Component({
  selector: 'spec-page-total-host',
  imports: [
    DocxEditorRootDirective,
    DocxEditorViewportComponent,
    DocxEditorContentComponent,
    PageTotal,
  ],
  changeDetection: ChangeDetectionStrategy.OnPush,
  template: `<ng-container docxEditorRoot [document]="bytes">
    <spec-page-total />
    <docx-editor-viewport><docx-editor-content /></docx-editor-viewport>
  </ng-container>`,
})
class PageTotalHost {
  readonly bytes = slicedDocx();
  readonly root = viewChild.required(DocxEditorRootDirective);
}

async function mount<T>(host: new () => T) {
  const fixture = await render(host);
  const container = fixture.nativeElement as HTMLElement;
  document.body.append(container);
  await settle(fixture);
  return { fixture, container };
}

async function scrollPages(container: HTMLElement, fixture: ComponentFixture<unknown>) {
  const viewport = container.querySelector<HTMLElement>('[data-testid="docx-editor-scroll"]')!;
  Object.defineProperty(viewport, 'clientHeight', { value: 300, configurable: true });
  viewport.scrollTop = 400;
  viewport.dispatchEvent(new Event('scroll'));
  await settle(fixture, 1);
}

describe('<docx-editor-page-number> placement', () => {
  beforeEach(() => configureZoneless());
  afterEach(() => document.body.replaceChildren());

  test('beside the viewport it stays outside the scroll container and scopes itself', async () => {
    const { fixture, container } = await mount(BesideHost);
    const viewport = container.querySelector<HTMLElement>('[data-testid="docx-editor-scroll"]')!;
    const workspace = container.querySelector<HTMLElement>('.host-workspace')!;
    const status = container.querySelector<HTMLElement>('[role="status"]')!;
    expect(status).not.toBeNull();
    // The host element has `display: contents`, so the wrapper positions the readout.
    expect(status.parentElement!.tagName.toLowerCase()).toBe('docx-editor-page-number');
    expect(status.parentElement!.parentElement).toBe(workspace);
    expect(viewport.contains(status)).toBe(false);
    // The wrapper is not scoped, so the readout scopes itself.
    expect(status.classList.contains('docx-editor')).toBe(true);
    expect(status.classList.contains('host-chip')).toBe(true);
    expect(status.getAttribute('aria-live')).toBe('polite');
    expect(status.getAttribute('data-visible')).toBe('false');

    await scrollPages(container, fixture);
    expect(status.getAttribute('data-visible')).toBe('true');
    expect(status.textContent).toContain('of 3');
    // It fades after 600 ms without a scroll.
    await new Promise((resolve) => setTimeout(resolve, 700));
    await settle(fixture, 1);
    expect(status.getAttribute('data-visible')).toBe('false');
    fixture.destroy();
  });

  test('inside the viewport it moves into the viewport parent, and leaves with the part', async () => {
    const { fixture, container } = await mount(InsideHost);
    const viewport = container.querySelector<HTMLElement>('[data-testid="docx-editor-scroll"]')!;
    const workspace = container.querySelector<HTMLElement>('.host-workspace')!;
    const status = container.querySelector<HTMLElement>('[role="status"]')!;
    expect(status).not.toBeNull();
    // A direct child of the positioned wrapper, so scrolling the pages never moves it.
    expect(status.parentElement).toBe(workspace);
    expect(viewport.contains(status)).toBe(false);
    expect(status.classList.contains('docx-editor')).toBe(true);

    await scrollPages(container, fixture);
    expect(status.getAttribute('data-visible')).toBe('true');
    expect(status.textContent).toContain('of 3');

    fixture.componentInstance.shown.set(false);
    await settle(fixture, 1);
    expect(container.querySelector('[role="status"]')).toBeNull();
    fixture.destroy();
  });

  test('does not scope itself again under a scoped wrapper', async () => {
    const { fixture, container } = await mount(ScopedHost);
    const status = container.querySelector<HTMLElement>('[role="status"]')!;
    expect(status.parentElement?.classList.contains('host-workspace')).toBe(true);
    expect(status.classList.contains('docx-editor')).toBe(false);
    fixture.destroy();
  });

  test('reads its label from the root translate input', async () => {
    const { fixture, container } = await mount(BesideHost);
    fixture.componentInstance.translate.set((key, params) =>
      key === 'viewer.pageIndicator' ? `Seite ${params?.['current']} von ${params?.['total']}` : key
    );
    await settle(fixture, 2);
    const status = container.querySelector<HTMLElement>('[role="status"]')!;
    expect(status.textContent?.trim()).toBe('Seite 1 von 3');
    fixture.destroy();
  });

  test('the packaged editor renders it in the workspace row under one scope', async () => {
    const { fixture, container } = await mount(PackagedHost);
    const viewport = container.querySelector<HTMLElement>('[data-testid="docx-editor-scroll"]')!;
    const chip = container.querySelector<HTMLElement>('.docx-editor__page-number')!;
    expect(chip).not.toBeNull();
    const workspace = container.querySelector<HTMLElement>(
      '[data-testid="docx-editor-workspace"]'
    )!;
    expect(viewport.parentElement).toBe(workspace);
    expect(chip.parentElement!.parentElement).toBe(workspace);
    expect(viewport.contains(chip)).toBe(false);
    // One `.docx-editor` scope: the packaged wrapper, not a second one on the readout.
    expect(chip.classList.contains('docx-editor')).toBe(false);
    const scope = chip.closest('.docx-editor');
    expect(scope).not.toBeNull();
    expect(scope!.parentElement?.closest('.docx-editor') ?? null).toBeNull();
    fixture.destroy();
  });
});

describe('<docx-editor-page-number> while a document opens', () => {
  beforeEach(() => configureZoneless());
  afterEach(() => document.body.replaceChildren());

  // A partial layout's total would be wrong, so no count shows while a document opens.
  test('shows no count while a document opens', async () => {
    const { fixture, container } = await mount(BesideHost);
    expect(container.querySelector('.docx-editor__page-number')).not.toBeNull();
    const editor = fixture.componentInstance.editor();
    void editor.load(largeDocx());
    expect(editor.snapshot().isOpening).toBe(true);
    await settle(fixture, 1);
    expect(container.querySelector('.docx-editor__page-number')).toBeNull();
    const deadline = Date.now() + 10_000;
    while (editor.snapshot().isOpening && Date.now() < deadline) await settle(fixture, 1);
    fixture.destroy();
  });

  // The open ends at the mount with a partial layout. The pages laid out after it move no
  // revision and no caret; the counter must still hear the final total.
  test('a counter shows the final page total once the last page is laid out', async () => {
    rendered.length = 0;
    const fixture = TestBed.createComponent(PageTotalHost);
    const container = fixture.nativeElement as HTMLElement;
    document.body.append(container);
    const deadline = Date.now() + 20_000;
    let final = 0;
    while (Date.now() < deadline) {
      await settle(fixture, 1);
      const editor = fixture.componentInstance.root().context.editor();
      const opening = container.querySelector('[data-docx-opening-preview]') !== null;
      // `snapshot()` reads the live total without forcing the remaining pages.
      final = editor?.snapshot().page.total ?? 0;
      if (editor?.surface && !opening && rendered.at(-1) === final) break;
    }
    // The first total rendered with a document mounted is the partial one.
    expect(rendered.find((total) => total > 0)).toBeLessThan(final);
    expect(rendered.at(-1)).toBe(final);
    fixture.destroy();
  }, 60_000);
});
