// Task 7.2: the claims of packages/vue/test/text-highlights.test.ts. Find marks its matches, and
// `injectHighlights` owns a host set while its injection context is active.
import {
  ChangeDetectionStrategy,
  Component,
  effect,
  signal,
  viewChild,
  type Signal,
} from '@angular/core';
import type { Editor, HighlightHit, TextMatch } from '@docx-editor.dev/core/contracts/editor';
import {
  HIGHLIGHT_REFRESH_MS,
  SEARCH_DEBOUNCE_MS,
  SEARCH_HIGHLIGHT_SET,
  createDocumentSearch,
  type DocumentSearchHighlight,
  type DocxEditorInstance,
  type HighlightSource,
} from '@docx-editor.dev/core/editor';
import { afterEach, beforeEach, describe, expect, test } from 'vitest';
import { contextMenuPanel, contextMenuRows, rightClick } from '../../testing/context-menu';
import { docx, paragraph } from '../../testing/docx';
import { configureZoneless, engineOf, render, settle } from '../../testing/harness';
import { DocxEditorContentComponent } from '../content.component';
import {
  DocxContextMenuItemComponent,
  DocxContextMenuStartComponent,
} from '../context-menu/context-menu-item.component';
import {
  injectContextMenuAnchor,
  injectContextMenuHighlights,
} from '../context-menu/context-menu-state';
import type { ContextMenuAnchor } from '../context-menu/context-menu-target';
import { DocxEditorContextMenuComponent } from '../context-menu/context-menu.component';
import { injectDocumentSearch, type DocumentSearchResult } from '../navigation/document-search';
import { DocxEditorNavigationComponent } from '../navigation/navigation.component';
import { DocxEditorRootDirective } from '../root.directive';
import { DocxEditorViewportComponent } from '../viewport.component';
import { injectHighlightAt } from './highlight-at';
import { injectHighlights, type HighlightsState } from './highlights';

const SOURCE = docx(paragraph('Supplier pays Supplier.') + paragraph('The Supplier signs.'));
const wait = (ms: number) => new Promise((resolve) => setTimeout(resolve, ms));

/** What the probe runs in its injection context. Each test sets it before it renders. */
let probe: () => void = () => {};

@Component({ selector: 'docx-spec-highlight-probe', template: '' })
class ProbeComponent {
  constructor() {
    probe();
  }
}

type SpellingRange = TextMatch & { readonly suggestions: readonly string[] };
let anchor: ContextMenuAnchor | null = null;
let allHits: readonly HighlightHit[] = [];
let spellingHits: readonly HighlightHit<SpellingRange>[] = [];

/** Host rows that suggest words for the spelling mark under the open. */
@Component({
  selector: 'docx-spec-highlight-suggestions',
  imports: [DocxContextMenuItemComponent],
  template: `@for (word of words(); track word) {
    <docx-context-menu-item [label]="word" />
  }`,
})
class SuggestionsComponent {
  private readonly opened = injectContextMenuAnchor();
  private readonly all = injectContextMenuHighlights();
  private readonly spelling = injectContextMenuHighlights<SpellingRange>('spelling');

  constructor() {
    effect(() => {
      anchor = this.opened();
      allHits = this.all();
      spellingHits = this.spelling();
    });
  }

  words(): readonly string[] {
    return this.spelling()[0]?.range.suggestions ?? [];
  }
}

@Component({
  selector: 'docx-spec-highlights-host',
  imports: [
    DocxEditorRootDirective,
    DocxEditorViewportComponent,
    DocxEditorContentComponent,
    DocxEditorNavigationComponent,
    DocxEditorContextMenuComponent,
    DocxContextMenuStartComponent,
    SuggestionsComponent,
    ProbeComponent,
  ],
  changeDetection: ChangeDetectionStrategy.OnPush,
  template: `<ng-container docxEditorRoot [document]="bytes">
    <docx-editor-viewport>
      <docx-editor-content />
      @if (navigation()) {
        <docx-editor-navigation [open]="open()" [tab]="tab()" />
      }
      @if (menu()) {
        <div docxEditorContextMenu>
          <docx-context-menu-start><docx-spec-highlight-suggestions /></docx-context-menu-start>
        </div>
      }
    </docx-editor-viewport>
    @if (show()) {
      <docx-spec-highlight-probe />
    }
  </ng-container>`,
})
class HighlightsHostComponent {
  readonly bytes = SOURCE;
  readonly show = signal(true);
  readonly navigation = signal(false);
  readonly menu = signal(false);
  readonly open = signal(true);
  readonly tab = signal<'find' | 'headings'>('find');
  readonly root = viewChild.required(DocxEditorRootDirective);

  editor(): DocxEditorInstance {
    return engineOf(this.root().context.editor());
  }
}

interface View {
  readonly root: HTMLElement;
  readonly host: HighlightsHostComponent;
  readonly editor: () => DocxEditorInstance;
  readonly flush: () => Promise<void>;
}

const views: HTMLElement[] = [];

async function mount(): Promise<View> {
  const fixture = await render(HighlightsHostComponent);
  const root: HTMLElement = fixture.nativeElement;
  document.body.append(root);
  views.push(root);
  const flush = () => settle(fixture);
  await flush();
  const host = fixture.componentInstance;
  return { root, host, editor: () => host.editor(), flush };
}

function marks(root: HTMLElement, set: string): HTMLElement[] {
  return [
    ...root.querySelectorAll<HTMLElement>(`[data-highlight-set="${set}"] .docx-text-highlight`),
  ];
}
const indexes = (elements: readonly HTMLElement[]) =>
  [...new Set(elements.map((element) => Number(element.dataset['highlightIndex'])))].sort(
    (a, b) => a - b
  );
const activeIndexes = (elements: readonly HTMLElement[]) =>
  indexes(elements.filter((element) => element.classList.contains('docx-text-highlight--active')));

/** Put the caret before the first match of `word` and type `text`. */
function typeBefore(editor: Editor, word: string, text: string): void {
  const first = editor.findMatches(word)[0]!;
  const caret = { paragraphId: first.blockId, offset: first.start };
  editor.exec({ type: 'setSelection', range: { anchor: caret, head: caret } });
  editor.exec({ type: 'insertText', text });
}

/** A pointer move. jsdom has no `PointerEvent`, and the listener reads only the point. */
const pointerMove = (x: number, y: number) =>
  new MouseEvent('pointermove', { bubbles: true, clientX: x, clientY: y });

/** The test DOM has no layout: put the mark layer at the origin of the viewport. */
function pinMarkLayer(root: HTMLElement): void {
  const layer = root.querySelector<HTMLElement>('.docx-text-highlight-overlay')!;
  layer.getBoundingClientRect = () => ({ left: 0, top: 0 }) as DOMRect;
}

beforeEach(() => {
  configureZoneless();
  probe = () => {};
  Element.prototype.scrollTo ??= () => {};
});

afterEach(() => {
  for (const root of views.splice(0)) root.remove();
});

describe('injectDocumentSearch highlights', () => {
  test('marks every match, follows navigation, and clears', async () => {
    let search: DocumentSearchResult | null = null;
    const mode = signal<DocumentSearchHighlight>('all');
    probe = () => {
      search = injectDocumentSearch(() => ({ highlight: mode() }));
    };
    const view = await mount();
    search!.setQuery('Supplier');
    await wait(SEARCH_DEBOUNCE_MS + 30);
    await view.flush();
    expect(indexes(marks(view.root, SEARCH_HIGHLIGHT_SET))).toEqual([0, 1, 2]);

    search!.next();
    await view.flush();
    expect(activeIndexes(marks(view.root, SEARCH_HIGHLIGHT_SET))).toEqual([0]);

    mode.set('active');
    await view.flush();
    expect(activeIndexes(marks(view.root, SEARCH_HIGHLIGHT_SET))).toEqual([0]);
    expect(
      marks(view.root, SEARCH_HIGHLIGHT_SET).every((mark) => mark.dataset['highlightIndex'] === '0')
    ).toBe(true);

    mode.set('none');
    await view.flush();
    expect(marks(view.root, SEARCH_HIGHLIGHT_SET)).toHaveLength(0);

    mode.set('all');
    await view.flush();
    search!.clear();
    await view.flush();
    expect(marks(view.root, SEARCH_HIGHLIGHT_SET)).toHaveLength(0);
  });

  test('the navigation pane marks matches only while the Find tab is open', async () => {
    const view = await mount();
    view.host.navigation.set(true);
    await view.flush();
    const input = view.root.querySelector<HTMLInputElement>(
      '#docx-nav-panel-find .docx-nav__search-input'
    )!;
    input.value = 'Supplier';
    input.dispatchEvent(new Event('input'));
    await wait(SEARCH_DEBOUNCE_MS + 30);
    await view.flush();
    expect(indexes(marks(view.root, SEARCH_HIGHLIGHT_SET))).toEqual([0, 1, 2]);

    view.host.tab.set('headings');
    await view.flush();
    expect(marks(view.root, SEARCH_HIGHLIGHT_SET)).toHaveLength(0);

    view.host.tab.set('find');
    await view.flush();
    expect(indexes(marks(view.root, SEARCH_HIGHLIGHT_SET))).toEqual([0, 1, 2]);

    view.host.open.set(false);
    await view.flush();
    expect(marks(view.root, SEARCH_HIGHLIGHT_SET)).toHaveLength(0);
  });
});

describe('shared search session', () => {
  test('a search started from code shows in the open pane, and the pane drives it back', async () => {
    const view = await mount();
    view.host.navigation.set(true);
    await view.flush();
    const search = createDocumentSearch(view.editor());
    search.find('Supplier');
    await view.flush();
    const input = view.root.querySelector<HTMLInputElement>(
      '#docx-nav-panel-find .docx-nav__search-input'
    )!;
    expect(input.value).toBe('Supplier');
    expect(indexes(marks(view.root, SEARCH_HIGHLIGHT_SET))).toEqual([0, 1, 2]);
    search.goTo(2);
    await view.flush();
    expect(activeIndexes(marks(view.root, SEARCH_HIGHLIGHT_SET))).toEqual([2]);
    view.root
      .querySelector<HTMLButtonElement>('#docx-nav-panel-find button[aria-label="Next result"]')!
      .click();
    await view.flush();
    expect(search.getState().activeIndex).toBe(0);
  });
});

describe('injectHighlights', () => {
  test('applies a signal of ranges, reports the result, and clears with its context', async () => {
    const ranges = signal<HighlightSource>([]);
    let result: Signal<HighlightsState> | null = null;
    probe = () => {
      result = injectHighlights('glossary', ranges, { className: 'term' });
    };
    const view = await mount();
    ranges.set(view.editor().findMatches('Supplier'));
    await view.flush();
    expect(result!()).toMatchObject({ applied: 3, unavailable: 0 });
    const painted = marks(view.root, 'glossary');
    expect(indexes(painted)).toEqual([0, 1, 2]);
    expect(painted.every((mark) => mark.classList.contains('term'))).toBe(true);

    view.host.show.set(false);
    await view.flush();
    expect(marks(view.root, 'glossary')).toHaveLength(0);
  });

  test('passes the proofing kind, so covered text reports aria-invalid', async () => {
    const kind = signal<'spelling' | 'grammar'>('spelling');
    probe = () => {
      injectHighlights(
        'proofing',
        (editor) => editor.findMatches('pays'),
        () => ({ kind: kind() })
      );
    };
    const view = await mount();
    const invalid = () =>
      [...view.root.querySelectorAll('[aria-invalid]')].map((span) =>
        span.getAttribute('aria-invalid')
      );
    expect(invalid()).toEqual(['spelling']);
    kind.set('grammar');
    await view.flush();
    expect(invalid()).toEqual(['grammar']);
  });

  test('a function source runs again after document changes', async () => {
    let runs = 0;
    probe = () => {
      injectHighlights('glossary', (editor) => {
        runs += 1;
        return editor.findMatches('Supplier');
      });
    };
    const view = await mount();
    expect(indexes(marks(view.root, 'glossary'))).toEqual([0, 1, 2]);
    const before = runs;
    typeBefore(view.editor(), 'signs', 'Supplier ');
    await wait(HIGHLIGHT_REFRESH_MS + 50);
    await view.flush();
    expect(runs).toBeGreaterThan(before);
    expect(indexes(marks(view.root, 'glossary'))).toEqual([0, 1, 2, 3]);
  });

  test('a fixed array is not applied again after document changes', async () => {
    let calls = 0;
    const ranges = signal<HighlightSource>([]);
    probe = () => {
      injectHighlights('glossary', ranges);
    };
    const view = await mount();
    const editor = view.editor();
    const setHighlights = editor.setHighlights.bind(editor);
    editor.setHighlights = (...args) => {
      calls += 1;
      return setHighlights(...args);
    };
    ranges.set(editor.findMatches('Supplier'));
    await view.flush();
    expect(calls).toBe(1);
    editor.exec({ type: 'insertText', text: 'X' });
    await wait(HIGHLIGHT_REFRESH_MS + 50);
    await view.flush();
    expect(calls).toBe(1);
  });

  test('a signal that holds an editor function also runs again after document changes', async () => {
    const source = signal<HighlightSource>((editor: Editor) => editor.findMatches('Supplier'));
    probe = () => {
      injectHighlights('glossary', source);
    };
    const view = await mount();
    expect(indexes(marks(view.root, 'glossary'))).toEqual([0, 1, 2]);
    typeBefore(view.editor(), 'signs', 'Supplier ');
    await wait(HIGHLIGHT_REFRESH_MS + 50);
    await view.flush();
    expect(indexes(marks(view.root, 'glossary'))).toEqual([0, 1, 2, 3]);
  });

  test('stale matches are checked against the text they were found in', async () => {
    const ranges = signal<HighlightSource>([]);
    probe = () => {
      injectHighlights('glossary', ranges);
    };
    const view = await mount();
    const editor = view.editor();
    const stale = editor.findMatches('Supplier');
    // Edit inside the last match: its text no longer exists in the paragraph.
    const caret = { paragraphId: stale[2]!.blockId, offset: stale[2]!.start + 3 };
    editor.exec({ type: 'setSelection', range: { anchor: caret, head: caret } });
    editor.exec({ type: 'insertText', text: 'X' });
    ranges.set(stale);
    await view.flush();
    expect(indexes(marks(view.root, 'glossary'))).toEqual([0, 1]);
  });

  test('injectHighlightAt reports the mark under the pointer, with the range fields you added', async () => {
    type GlossaryRange = TextMatch & { readonly definition: string };
    let hit: Signal<HighlightHit<GlossaryRange> | null> | null = null;
    probe = () => {
      injectHighlights('glossary', (editor): GlossaryRange[] =>
        editor.findMatches('signs').map((match) => ({ ...match, definition: 'Executes it.' }))
      );
      hit = injectHighlightAt<GlossaryRange>('glossary');
    };
    const view = await mount();
    pinMarkLayer(view.root);
    const mark = marks(view.root, 'glossary')[0]!;
    const x = Number.parseFloat(mark.style.left) + 1;
    const y = Number.parseFloat(mark.style.top) + 1;
    view.root.querySelector('[data-page-index]')!.dispatchEvent(pointerMove(x, y));
    await wait(40);
    expect(hit!()?.range.definition).toBe('Executes it.');
    document.body.dispatchEvent(pointerMove(x, y));
    await wait(40);
    expect(hit!()).toBeNull();
  });
});

describe('injectHighlights refresh', () => {
  test('runs a function source again for state that is not a signal, with a stable identity', async () => {
    // A plain set: a change to it is invisible to signals and to the editor.
    const ignored = new Set<string>();
    let runs = 0;
    let highlights: Signal<HighlightsState> | null = null;
    probe = () => {
      highlights = injectHighlights('spelling', (editor) => {
        runs += 1;
        return editor
          .findMatches(['Supplier', 'signs'])
          .flat()
          .filter((match) => !ignored.has(match.text));
      });
    };
    const view = await mount();
    expect(indexes(marks(view.root, 'spelling'))).toEqual([0, 1, 2, 3]);
    const before = runs;
    const refresh = highlights!().refresh;

    ignored.add('Supplier');
    highlights!().refresh();
    await view.flush();
    expect(runs).toBe(before + 1);
    expect(indexes(marks(view.root, 'spelling'))).toEqual([0]);
    expect(highlights!().applied).toBe(1);
    // The counts changed, and `refresh` is still the same function.
    expect(highlights!().refresh).toBe(refresh);
  });

  test('applies an array source again and does nothing after the context ends', async () => {
    const ranges = signal<HighlightSource>([]);
    let highlights: Signal<HighlightsState> | null = null;
    probe = () => {
      highlights = injectHighlights('glossary', ranges);
    };
    const view = await mount();
    ranges.set(view.editor().findMatches('Supplier'));
    await view.flush();
    expect(indexes(marks(view.root, 'glossary'))).toEqual([0, 1, 2]);

    // Another owner removes the set. `refresh` applies the ranges again.
    view.editor().clearHighlights('glossary');
    expect(marks(view.root, 'glossary')).toHaveLength(0);
    highlights!().refresh();
    await view.flush();
    expect(indexes(marks(view.root, 'glossary'))).toEqual([0, 1, 2]);

    const refresh = highlights!().refresh;
    view.host.show.set(false);
    await view.flush();
    expect(() => refresh()).not.toThrow();
    await view.flush();
    expect(marks(view.root, 'glossary')).toHaveLength(0);
  });
});

describe('injectHighlights refresh after an edit', () => {
  test('an edit and a refresh run a function source once', async () => {
    let runs = 0;
    let highlights: Signal<HighlightsState> | null = null;
    probe = () => {
      highlights = injectHighlights('glossary', (editor) => {
        runs += 1;
        return editor.findMatches('Supplier');
      });
    };
    const view = await mount();
    const before = runs;
    view.editor().exec({ type: 'insertText', text: 'X' });
    highlights!().refresh();
    await wait(HIGHLIGHT_REFRESH_MS + 50);
    await view.flush();
    expect(runs).toBe(before + 1);
  });
});

describe('context menu highlights', () => {
  async function mountMenu(): Promise<View> {
    anchor = null;
    allHits = [];
    spellingHits = [];
    probe = () => {
      injectHighlights('spelling', (editor): SpellingRange[] =>
        editor.findMatches('signs').map((match) => ({ ...match, suggestions: ['sings'] }))
      );
      injectHighlights('glossary', (editor) => editor.findMatches('The'));
    };
    const view = await mount();
    view.host.menu.set(true);
    await view.flush();
    pinMarkLayer(view.root);
    return view;
  }

  const surface = (root: HTMLElement) => root.querySelector('.docx-paginated-surface')!;

  function markPoint(root: HTMLElement): { x: number; y: number } {
    const mark = marks(root, 'spelling')[0]!;
    return {
      x: Number.parseFloat(mark.style.left) + 1,
      y: Number.parseFloat(mark.style.top) + 1,
    };
  }

  test('rows read the marks under the right-click, typed and filtered by set', async () => {
    const view = await mountMenu();
    const point = markPoint(view.root);
    await rightClick(surface(view.root), point);
    await view.flush();
    expect(anchor).toEqual({ ...point, trigger: 'pointer' });
    expect(spellingHits).toHaveLength(1);
    expect(spellingHits[0]!.range.suggestions).toEqual(['sings']);
    expect(allHits.length).toBeGreaterThanOrEqual(1);
    expect(contextMenuRows(view.root)[0]?.textContent?.trim()).toBe('sings');
  });

  test('an edit while the menu is open never leaves a hit on text that moved', async () => {
    const view = await mountMenu();
    const editor = view.editor();
    await rightClick(surface(view.root), markPoint(view.root));
    await view.flush();
    const before = spellingHits[0]!;
    expect(before.start).toBe(editor.findMatches('signs')[0]!.start);
    // A collaborator types at the paragraph start while the menu stays open.
    const caret = { blockId: before.range.blockId, offset: 0 };
    editor.exec({ type: 'setSelection', range: { anchor: caret, head: caret } });
    editor.exec({ type: 'insertText', text: 'Now ' });
    await view.flush();
    expect(contextMenuPanel(view.root)).not.toBeNull();
    const now = editor.findMatches('signs')[0]!;
    expect(now.start).toBe(before.start + 4);
    // Read again at the same point: the moved word with its new offsets, or nothing.
    expect(spellingHits.every((hit) => hit.start === now.start && hit.length === now.length)).toBe(
      true
    );
    expect(spellingHits).not.toContain(before);
  });

  test('a press away from any mark reads no marks', async () => {
    const view = await mountMenu();
    await rightClick(surface(view.root), { x: 5000, y: 5000 });
    await view.flush();
    expect(anchor?.trigger).toBe('pointer');
    expect(allHits).toEqual([]);
  });

  /**
   * The test DOM has no layout: every element reports a zero rectangle, so the caret's host and
   * the mark layer disagree by the page offset. Place the mark layer so that the start of the
   * marked word is where the caret paints at that offset, as in a browser.
   */
  async function alignMarksWithCaret(view: View): Promise<void> {
    const editor = view.editor();
    const match = editor.findMatches('signs')[0]!;
    const start = { blockId: match.blockId, offset: match.start };
    editor.exec({ type: 'setSelection', range: { anchor: start, head: start } });
    await view.flush();
    const caret = editor.getCaretRect()!;
    const mark = marks(view.root, 'spelling')[0]!;
    const layer = view.root.querySelector<HTMLElement>('.docx-text-highlight-overlay')!;
    const left = caret.left - Number.parseFloat(mark.style.left);
    const top = caret.top - Number.parseFloat(mark.style.top);
    layer.getBoundingClientRect = () => ({ left, top }) as DOMRect;
  }

  async function keyboardOpenAt(view: View, offsetInWord: number, word = 'signs') {
    await alignMarksWithCaret(view);
    const editor = view.editor();
    const match = editor.findMatches(word)[0]!;
    const caret = { blockId: match.blockId, offset: match.start + offsetInWord };
    editor.exec({ type: 'setSelection', range: { anchor: caret, head: caret } });
    await view.flush();
    // Shift+F10 and the Menu key report no pointer position.
    await rightClick(surface(view.root), undefined, true);
    await view.flush();
  }

  test('a keyboard open reads the marks at the caret, inside the word and at both edges', async () => {
    for (const offset of [2, 0, 5]) {
      const view = await mountMenu();
      await keyboardOpenAt(view, offset);
      expect(contextMenuPanel(view.root)).not.toBeNull();
      expect(anchor?.trigger).toBe('keyboard');
      expect(spellingHits).toHaveLength(1);
      expect(spellingHits[0]!.start).toBe(view.editor().findMatches('signs')[0]!.start);
      expect(spellingHits[0]!.range.suggestions).toEqual(['sings']);
      expect(contextMenuRows(view.root)[0]?.textContent?.trim()).toBe('sings');
      for (const root of views.splice(0)) root.remove();
    }
  });

  test('a keyboard open away from any mark reads no marks', async () => {
    const view = await mountMenu();
    // "pays" in the first paragraph carries no mark.
    await keyboardOpenAt(view, 2, 'pays');
    expect(contextMenuPanel(view.root)).not.toBeNull();
    expect(anchor?.trigger).toBe('keyboard');
    expect(allHits).toEqual([]);
  });
});
