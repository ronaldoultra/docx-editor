// The Go to tab of the navigation pane. The Angular twin of the Vue `NavigationGoTo`.
//
// A search box that is a combobox over the document's bookmarks. Typing filters the list, the
// arrow keys move through it, and Enter or a click jumps: the bookmark text is selected in the
// story that holds it, scrolled into view, and the document takes focus. A name that no
// bookmark has shows a message in the pane. Escape clears the search first. With nothing typed,
// Escape closes the pane, as on the other tabs.
//
// Bookmark names come from the file. They go into text content only, never into markup.

import { NgTemplateOutlet } from '@angular/common';
import {
  ChangeDetectionStrategy,
  Component,
  ElementRef,
  Injector,
  afterNextRender,
  computed,
  effect,
  inject,
  untracked,
  type Signal,
} from '@angular/core';
import type { BookmarkPlace, BookmarkSummary } from '@docx-editor.dev/core/contracts/editor';
import { goToBookmarkGroups, goToBookmarkMatch } from '@docx-editor.dev/core/editor';
import { injectDocxEditor } from '../context';
import { injectEditorCommand, type EditorCommandState } from '../editor-command';
import { injectEditorState } from '../editor-state';
import { injectGoToBookmark, type GoToBookmarkState } from './go-to-bookmark';
import { DocxNavigationContext, injectNavigationContext } from './navigation-context';
import { BOOKMARK_PATH } from './navigation-icons';
import { DocxNavigationIconComponent, selectDocumentAbsent } from './navigation-parts.component';

/** The tag for a place that is not the main text, on a row of the list sorted by name. */
const PLACE_KEYS: Record<Exclude<BookmarkPlace, 'body'>, string> = {
  header: 'navigation.goTo.places.header',
  footer: 'navigation.goTo.places.footer',
  footnote: 'navigation.goTo.places.footnote',
  endnote: 'navigation.goTo.places.endnote',
};

/** The heading of each place, on the list sorted by location. */
const GROUP_KEYS: Record<BookmarkPlace, string> = {
  body: 'navigation.goTo.groups.body',
  header: 'navigation.goTo.groups.header',
  footer: 'navigation.goTo.groups.footer',
  footnote: 'navigation.goTo.groups.footnote',
  endnote: 'navigation.goTo.groups.endnote',
};

/** One row of the list, with its index in the rows and the parts of its name. @internal */
export interface GoToRowView {
  readonly row: BookmarkSummary;
  readonly index: number;
  /** The name before the match, the match, and the name after it. */
  readonly name: readonly [string, string, string];
  /** The place tag, or `null` for the main text and on the list sorted by location. */
  readonly placeKey: string | null;
}

/** A group of rows on the list sorted by location, or the one group of the list by name. @internal */
export interface GoToGroupView {
  readonly place: BookmarkPlace | null;
  readonly labelKey: string | null;
  readonly rows: readonly GoToRowView[];
}

let nextId = 0;

/**
 * The Go to tab panel: a bookmark search box, the sort order, the hidden bookmarks option, and
 * the bookmarks. On the list sorted by location, the bookmarks are in groups by place.
 *
 * @public
 */
@Component({
  selector: '[docxNavigationGoTo]',
  changeDetection: ChangeDetectionStrategy.OnPush,
  imports: [NgTemplateOutlet, DocxNavigationIconComponent],
  host: {
    class: 'docx-nav__panel docx-nav__panel--goto',
    role: 'tabpanel',
    id: 'docx-nav-panel-goto',
    'aria-labelledby': 'docx-nav-tab-goto',
    '[hidden]': "context.value.pane.tab() !== 'goto'",
  },
  templateUrl: './navigation-goto.component.html',
})
export class DocxNavigationGoToComponent {
  /** @internal */
  protected readonly context: DocxNavigationContext = injectNavigationContext('docxNavigationGoTo');
  /** @internal */
  protected readonly label: Signal<
    (key: string, params?: Record<string, string | number>) => string
  > = computed(() => this.context.value.t());
  /** @internal */
  protected readonly goTo: GoToBookmarkState = injectGoToBookmark(() => {
    const { pane } = this.context.value;
    return { enabled: pane.open() && pane.tab() === 'goto' };
  });
  /** @internal */
  protected readonly addBookmark: EditorCommandState = injectEditorCommand('insert.bookmark');
  /** @internal */
  protected readonly absent: Signal<boolean> = injectEditorState(selectDocumentAbsent);
  /** @internal */
  protected readonly icon: string = BOOKMARK_PATH;
  /** @internal */
  protected readonly baseId: string = `docx-nav-goto-${(nextId += 1)}`;
  private readonly editor = injectDocxEditor();
  private readonly host: HTMLElement = inject(ElementRef).nativeElement;

  /** The message under the controls. @internal */
  protected readonly message: Signal<string> = computed(() => {
    const t = this.label();
    const problem = this.goTo.problem();
    if (problem === 'notFound') {
      return t('navigation.goTo.notFound', { name: this.goTo.problemName() });
    }
    if (problem === 'failed') return t('navigation.goTo.failed');
    if (problem === 'empty') return t('navigation.goTo.typeName');
    return this.goTo.bookmarks().length > 0 && this.goTo.rows().length === 0
      ? t('navigation.goTo.noMatches')
      : '';
  });

  /** The count beside the list heading. @internal */
  protected readonly count: Signal<string> = computed(() => {
    const shown = this.goTo.rows().length;
    if (this.goTo.query().trim().length === 0) return String(shown);
    const showHidden = this.goTo.showHidden();
    const total = this.goTo.bookmarks().filter((row) => showHidden || !row.hidden).length;
    return this.label()('navigation.goTo.countFiltered', { shown, total });
  });

  /** The rows, in one group, or in groups by place on the list sorted by location. @internal */
  protected readonly groups: Signal<readonly GoToGroupView[]> = computed(() => {
    const rows = this.goTo.rows();
    const query = this.goTo.query();
    const byLocation = this.goTo.sortBy() === 'location';
    const view = (row: BookmarkSummary, index: number): GoToRowView => {
      const match = goToBookmarkMatch(row.name, query);
      return {
        row,
        index,
        name: match
          ? [
              row.name.slice(0, match.start),
              row.name.slice(match.start, match.end),
              row.name.slice(match.end),
            ]
          : [row.name, '', ''],
        placeKey: !byLocation && row.place !== 'body' ? PLACE_KEYS[row.place] : null,
      };
    };
    if (!byLocation) {
      return [{ place: null, labelKey: null, rows: rows.map((row, index) => view(row, index)) }];
    }
    return goToBookmarkGroups(rows).map((group) => ({
      place: group.place,
      labelKey: GROUP_KEYS[group.place],
      rows: group.rows.map(({ row, index }) => view(row, index)),
    }));
  });

  constructor() {
    const injector = inject(Injector);
    // The arrow keys move the highlight. Keep that row in view in a long list.
    effect(() => {
      const index = this.goTo.activeIndex();
      if (index < 0) return;
      const id = this.optionId(index);
      afterNextRender(
        () => {
          const row = this.host.querySelector<HTMLElement>(`[id="${id}"]`);
          row?.scrollIntoView?.({ block: 'nearest' });
        },
        { injector }
      );
    });
  }

  /** @internal */
  protected optionId(index: number): string {
    return `${this.baseId}-option-${index}`;
  }

  /** @internal */
  protected jump(name?: string): void {
    if (!this.goTo.go(name).ok) return;
    // An overlaying pane closes on a pick. Either way, the document takes focus, so that typing
    // continues at the bookmark.
    this.context.value.intents.picked();
    untracked(this.editor)?.focus();
  }

  /** @internal */
  protected onKeyDown(event: KeyboardEvent): void {
    if (event.isComposing) return;
    if (event.key === 'ArrowDown' || event.key === 'ArrowUp') {
      event.preventDefault();
      this.goTo.move(event.key === 'ArrowDown' ? 1 : -1);
    } else if ((event.key === 'Home' || event.key === 'End') && this.goTo.activeIndex() >= 0) {
      // Home and End move the caret in the text until a row is highlighted.
      event.preventDefault();
      this.goTo.setActiveIndex(event.key === 'Home' ? 0 : this.goTo.rows().length - 1);
    } else if (event.key === 'Enter') {
      event.preventDefault();
      this.jump();
    } else if (event.key === 'Escape' && this.goTo.query().length > 0) {
      // The first Escape clears the search. The pane's own Escape handling sees it prevented.
      event.preventDefault();
      this.goTo.setQuery('');
    }
  }

  /** @internal */
  protected inputValue(event: Event): string {
    return (event.target as HTMLInputElement).value;
  }

  /** @internal */
  protected checked(event: Event): boolean {
    return (event.target as HTMLInputElement).checked;
  }
}
