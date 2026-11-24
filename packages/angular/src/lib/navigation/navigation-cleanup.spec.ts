// Ports the watcher cleanup claims of `packages/vue/test/lifecycle-regression.test.ts`: a new
// search query cancels the previous debounce, and a new pane measurement disconnects the
// previous `ResizeObserver`.
import { ChangeDetectionStrategy, Component, signal, viewChild } from '@angular/core';
import { SEARCH_DEBOUNCE_MS, type DocxEditorInstance } from '@docx-editor.dev/core/editor';
import { afterEach, beforeEach, describe, expect, test, vi } from 'vitest';
import { docx, paragraph } from '../../testing/docx';
import { configureZoneless, engineOf, render, settle } from '../../testing/harness';
import { DocxEditorContentComponent } from '../content.component';
import { DocxEditorRootDirective } from '../root.directive';
import { DocxEditorViewportComponent } from '../viewport.component';
import { injectDocumentSearch, type DocumentSearchResult } from './document-search';
import { injectNavigationPane } from './navigation-pane';

const SOURCE = docx(paragraph('hello world'));
const wait = (ms: number) => new Promise((resolve) => setTimeout(resolve, ms));

/** What the probe runs in its injection context. Each test sets it before it renders. */
let probe: () => void = () => {};

@Component({ selector: 'docx-spec-cleanup-probe', template: '' })
class ProbeComponent {
  constructor() {
    probe();
  }
}

@Component({
  selector: 'docx-spec-cleanup-host',
  imports: [
    DocxEditorRootDirective,
    DocxEditorViewportComponent,
    DocxEditorContentComponent,
    ProbeComponent,
  ],
  changeDetection: ChangeDetectionStrategy.OnPush,
  template: `<ng-container docxEditorRoot [document]="bytes">
    <docx-editor-viewport>
      <docx-editor-content />
      @if (show()) {
        <docx-spec-cleanup-probe />
      }
    </docx-editor-viewport>
  </ng-container>`,
})
class CleanupHostComponent {
  readonly bytes = SOURCE;
  readonly show = signal(true);
  readonly root = viewChild.required(DocxEditorRootDirective);

  editor(): DocxEditorInstance {
    return engineOf(this.root().context.editor());
  }
}

const views: HTMLElement[] = [];

async function mount(show = true) {
  const fixture = await render(CleanupHostComponent);
  fixture.componentInstance.show.set(show);
  const root: HTMLElement = fixture.nativeElement;
  document.body.append(root);
  views.push(root);
  const flush = () => settle(fixture);
  await flush();
  return { host: fixture.componentInstance, flush };
}

const originalResizeObserver = window.ResizeObserver;

beforeEach(() => {
  configureZoneless();
  probe = () => {};
  Element.prototype.scrollTo ??= () => {};
});

afterEach(() => {
  for (const root of views.splice(0)) root.remove();
  window.ResizeObserver = originalResizeObserver;
});

describe('watcher cleanup', () => {
  test('a new query cancels the previous document-search debounce', async () => {
    let search: DocumentSearchResult | null = null;
    probe = () => {
      search = injectDocumentSearch();
    };
    const { host, flush } = await mount();
    const findMatches = vi.fn((_query: string, _options?: unknown) => []);
    (host.editor() as unknown as { findMatches: typeof findMatches }).findMatches = findMatches;

    search!.setQuery('h');
    await flush();
    search!.setQuery('hello');
    await wait(SEARCH_DEBOUNCE_MS + 25);
    await flush();

    expect(findMatches).toHaveBeenCalledTimes(1);
    expect(findMatches.mock.calls[0]?.[0]).toBe('hello');
  });

  test('a new pane measurement disconnects the previous ResizeObserver', async () => {
    const disconnects: Array<ReturnType<typeof vi.fn>> = [];
    class TrackingResizeObserver {
      readonly disconnect = vi.fn();
      constructor(_callback: ResizeObserverCallback) {
        disconnects.push(this.disconnect);
      }
      observe(): void {}
      unobserve(): void {}
    }
    window.ResizeObserver = TrackingResizeObserver as unknown as typeof ResizeObserver;
    const open = signal(false);
    probe = () => {
      injectNavigationPane(() => ({ open: open() }));
    };
    const { host, flush } = await mount(false);
    // Only the observers that the probe creates count.
    disconnects.length = 0;
    host.show.set(true);
    await flush();
    // The pane and its review gutter each keep one observer. Each new measurement disconnects
    // the observer of the previous one, so the live count stays the same.
    const live = () => disconnects.filter((disconnect) => !disconnect.mock.calls.length).length;
    const created = disconnects.length;
    const settled = live();
    expect(settled).toBeGreaterThan(0);

    open.set(true);
    await flush();
    expect(disconnects.length).toBeGreaterThan(created);
    expect(live()).toBe(settled);
    expect(disconnects.every((disconnect) => disconnect.mock.calls.length <= 1)).toBe(true);

    host.show.set(false);
    await flush();
    expect(live()).toBe(0);
  });
});
