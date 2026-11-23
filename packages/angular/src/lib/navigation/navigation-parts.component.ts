// The parts of the navigation pane. The Angular twins of the Vue `DocxEditor.Navigation.*`
// parts. Each part is an attribute component on the element that it renders, so a host that
// composes the pane writes the same elements that the packaged pane renders:
//
//   <docx-editor-navigation>
//     <div docxNavigationHeader></div>
//     <div docxNavigationTabs></div>
//     <div docxNavigationHeadings></div>
//     <div docxNavigationFind></div>
//   </docx-editor-navigation>
//
// Document text (headings, matches) goes into text content only, never into markup.

import {
  ChangeDetectionStrategy,
  Component,
  ElementRef,
  Injector,
  afterNextRender,
  booleanAttribute,
  computed,
  effect,
  inject,
  input,
  output,
  signal,
  viewChild,
  type Signal,
} from '@angular/core';
import type { EditorSnapshot } from '@docx-editor.dev/core/contracts/editor';
import { platformShortcut } from '@docx-editor.dev/core/i18n';
import { injectEditorState } from '../editor-state';
import { DocxNavigationContext, injectNavigationContext } from './navigation-context';
import {
  ARROW_BACK_PATH,
  ARROW_DOWN_PATH,
  ARROW_UP_PATH,
  CLOSE_PATH,
  SEARCH_PATH,
  TOC_PATH,
} from './navigation-icons';
import { findKeyShortcuts, goToKeyShortcuts, goToShortcutLabel } from './navigation-keys';
import type { OutlineHeadingItem } from './document-outline';
import type { NavigationTab } from './navigation-pane';

const TABS: readonly NavigationTab[] = ['headings', 'find', 'goto'];

/** True while the editor has no painted document. @internal */
export const selectDocumentAbsent = (snapshot: EditorSnapshot): boolean =>
  snapshot.isLoading || snapshot.parseError !== null || snapshot.pageSetup == null;

/** A Material Symbols icon of the pane. Decoration only. @internal */
@Component({
  selector: 'svg[docxNavigationIcon]',
  changeDetection: ChangeDetectionStrategy.OnPush,
  host: {
    viewBox: '0 -960 960 960',
    fill: 'currentColor',
    'aria-hidden': 'true',
    focusable: 'false',
    style: 'display: inline-flex; flex-shrink: 0',
    '[attr.width]': 'size()',
    '[attr.height]': 'size()',
  },
  template: '<svg:path [attr.d]="docxNavigationIcon()" />',
})
export class DocxNavigationIconComponent {
  /** The SVG path data. */
  readonly docxNavigationIcon = input.required<string>();
  /** The size, in px. */
  readonly size = input(20);
}

/** The label function of the enclosing pane, as a signal. */
function injectNavigationLabel(context: DocxNavigationContext) {
  return computed(() => context.value.t());
}

/**
 * The close arrow of the navigation pane. It closes the pane and gives focus back to the element
 * that opened it. Content replaces the arrow icon.
 *
 * @public
 */
@Component({
  selector: 'button[docxNavigationClose]',
  changeDetection: ChangeDetectionStrategy.OnPush,
  imports: [DocxNavigationIconComponent],
  host: {
    type: 'button',
    class: 'docx-nav__close',
    '[attr.aria-label]': "label()('navigation.closeAriaLabel')",
    '[attr.title]': "label()('navigation.closeTitle')",
    '(click)': 'context.value.intents.close()',
  },
  template: `<ng-content><svg [docxNavigationIcon]="icon" [size]="20"></svg></ng-content>`,
})
export class DocxNavigationCloseComponent {
  /** @internal */
  protected readonly context: DocxNavigationContext =
    injectNavigationContext('docxNavigationClose');
  /** @internal */
  protected readonly label: Signal<(key: string) => string> = injectNavigationLabel(this.context);
  /** @internal */
  protected readonly icon: string = ARROW_BACK_PATH;
}

/**
 * The title of the navigation pane. Content replaces the translated title.
 *
 * @public
 */
@Component({
  selector: '[docxNavigationTitle]',
  changeDetection: ChangeDetectionStrategy.OnPush,
  host: { class: 'docx-nav__title' },
  template: `<ng-content>{{ label()('navigation.title') }}</ng-content>`,
})
export class DocxNavigationTitleComponent {
  /** @internal */
  protected readonly label: Signal<(key: string) => string> = injectNavigationLabel(
    injectNavigationContext('docxNavigationTitle')
  );
}

/**
 * The header of the navigation pane: the close arrow and the title by default. Content replaces
 * them.
 *
 * @public
 */
@Component({
  selector: '[docxNavigationHeader]',
  changeDetection: ChangeDetectionStrategy.OnPush,
  imports: [DocxNavigationCloseComponent, DocxNavigationTitleComponent],
  host: { class: 'docx-nav__header' },
  template: `<ng-content
    ><button docxNavigationClose></button>
    <h2 docxNavigationTitle></h2
  ></ng-content>`,
})
export class DocxNavigationHeaderComponent {
  constructor() {
    injectNavigationContext('docxNavigationHeader');
  }
}

/**
 * One tab of the navigation pane. Set the attribute to the tab: `headings`, `find`, or `goto`.
 * Content replaces the translated name.
 *
 * @public
 */
@Component({
  selector: 'button[docxNavigationTab]',
  changeDetection: ChangeDetectionStrategy.OnPush,
  host: {
    type: 'button',
    role: 'tab',
    class: 'docx-nav__tab',
    '[id]': "'docx-nav-tab-' + docxNavigationTab()",
    '[attr.aria-selected]': 'selected()',
    '[attr.aria-controls]': "'docx-nav-panel-' + docxNavigationTab()",
    '[attr.tabindex]': 'selected() ? 0 : -1',
    '[class.docx-nav__tab--selected]': 'selected()',
    '[attr.title]': 'goToTitle()',
    '[attr.aria-keyshortcuts]': 'goToTitle() === null ? null : goToKeys',
    '(click)': 'context.value.pane.setTab(docxNavigationTab())',
  },
  template: `<ng-content>{{ label()('navigation.tabs.' + docxNavigationTab()) }}</ng-content>`,
})
export class DocxNavigationTabComponent {
  /** The tab that this button selects. */
  readonly docxNavigationTab = input.required<NavigationTab>();

  /** @internal */
  protected readonly context: DocxNavigationContext = injectNavigationContext('docxNavigationTab');
  /** @internal */
  protected readonly label: Signal<(key: string) => string> = injectNavigationLabel(this.context);
  /** @internal */
  protected readonly selected: Signal<boolean> = computed(
    () => this.context.value.pane.tab() === this.docxNavigationTab()
  );
  /** @internal */
  protected readonly goToKeys: string = goToKeyShortcuts();
  /** The Go to tab names its shortcut while the shortcut is on. @internal */
  protected readonly goToTitle: Signal<string | null> = computed(() =>
    this.docxNavigationTab() === 'goto' && this.context.value.goToShortcut()
      ? this.context.value.t()('navigation.goTo.tabTitle', {
          shortcut: platformShortcut(goToShortcutLabel()),
        })
      : null
  );
}

/**
 * The tab list of the navigation pane. The arrow keys move between the tabs. Content replaces
 * the three packaged tabs.
 *
 * @public
 */
@Component({
  selector: '[docxNavigationTabs]',
  changeDetection: ChangeDetectionStrategy.OnPush,
  imports: [DocxNavigationTabComponent],
  host: {
    class: 'docx-nav__tabs',
    role: 'tablist',
    '[attr.aria-label]': "label()('navigation.title')",
    '(keydown)': 'onKeyDown($event)',
  },
  template: `<ng-content>
    @for (tab of tabs; track tab) {
      <button [docxNavigationTab]="tab"></button>
    }
  </ng-content>`,
})
export class DocxNavigationTabsComponent {
  private readonly context = injectNavigationContext('docxNavigationTabs');
  /** @internal */
  protected readonly label: Signal<(key: string) => string> = injectNavigationLabel(this.context);
  /** @internal */
  protected readonly tabs: readonly NavigationTab[] = TABS;

  /** @internal */
  protected onKeyDown(event: KeyboardEvent): void {
    const delta = event.key === 'ArrowRight' ? 1 : event.key === 'ArrowLeft' ? -1 : 0;
    if (delta === 0) return;
    event.preventDefault();
    const { pane } = this.context.value;
    const index = TABS.indexOf(pane.tab());
    pane.setTab(TABS[(index + delta + TABS.length) % TABS.length]!);
  }
}

/** The search field of a tab. @internal */
@Component({
  selector: '[docxNavigationSearchBox]',
  changeDetection: ChangeDetectionStrategy.OnPush,
  imports: [DocxNavigationIconComponent],
  host: { class: 'docx-nav__searchbox' },
  template: `<svg class="docx-nav__search-icon" [docxNavigationIcon]="searchIcon" [size]="18"></svg>
    <input
      #field
      type="search"
      class="docx-nav__search-input"
      [value]="value()"
      [attr.placeholder]="placeholder()"
      [attr.aria-label]="label()"
      (input)="valueChange.emit(field.value)"
      (keydown)="onKeyDown($event)"
    />
    @if (value().length > 0) {
      <button
        type="button"
        class="docx-nav__search-clear"
        [attr.aria-label]="clearLabel()"
        (click)="cleared.emit()"
      >
        <svg [docxNavigationIcon]="closeIcon" [size]="16"></svg>
      </button>
    }`,
})
export class DocxNavigationSearchBoxComponent {
  readonly value = input.required<string>();
  readonly placeholder = input.required<string>();
  readonly label = input.required<string>();
  readonly clearLabel = input.required<string>();
  /** Focus the field when it turns true, and when it renders true. */
  readonly autoFocus = input(false, { transform: booleanAttribute });
  /** True when Enter is handled: Enter and Shift+Enter emit `enter`. */
  readonly handlesEnter = input(false, { transform: booleanAttribute });
  readonly valueChange = output<string>();
  readonly cleared = output<void>();
  /** Enter (`false`) or Shift+Enter (`true`). */
  readonly enter = output<boolean>();

  /** @internal */
  protected readonly searchIcon: string = SEARCH_PATH;
  /** @internal */
  protected readonly closeIcon: string = CLOSE_PATH;
  private readonly field = viewChild.required<ElementRef<HTMLInputElement>>('field');

  constructor() {
    const injector = inject(Injector);
    // The panel stays in the DOM (hidden or inert), so a typed query stays after a close. Focus
    // the field when it becomes the visible target.
    effect(() => {
      if (!this.autoFocus()) return;
      afterNextRender(() => this.field().nativeElement.focus(), { injector });
    });
  }

  /** @internal */
  protected onKeyDown(event: KeyboardEvent): void {
    if (!this.handlesEnter() || event.key !== 'Enter' || event.isComposing) return;
    event.preventDefault();
    this.enter.emit(event.shiftKey);
  }
}

/**
 * The Headings tab panel: a filter field and the document headings. A click on a heading puts
 * the caret at the heading text.
 *
 * @public
 */
@Component({
  selector: '[docxNavigationHeadings]',
  changeDetection: ChangeDetectionStrategy.OnPush,
  imports: [DocxNavigationSearchBoxComponent],
  host: {
    class: 'docx-nav__panel',
    role: 'tabpanel',
    id: 'docx-nav-panel-headings',
    'aria-labelledby': 'docx-nav-tab-headings',
    '[hidden]': "context.value.pane.tab() !== 'headings'",
  },
  template: `<div
      docxNavigationSearchBox
      [value]="filter()"
      [placeholder]="label()('navigation.find.placeholder')"
      [label]="label()('navigation.find.inputAriaLabel')"
      [clearLabel]="label()('navigation.find.clearAriaLabel')"
      (valueChange)="filter.set($event)"
      (cleared)="filter.set('')"
    ></div>
    @if (!absent()) {
      @if (context.value.outline.isEmpty()) {
        <p class="docx-nav__empty">{{ label()('navigation.headings.noHeadings') }}</p>
      } @else if (items().length === 0) {
        <p class="docx-nav__empty">{{ label()('navigation.find.noResults') }}</p>
      } @else {
        <ul class="docx-nav__list">
          @for (item of items(); track item.heading.blockId + '-' + $index) {
            <li>
              <button
                type="button"
                class="docx-nav__heading"
                [class.docx-nav__heading--current]="
                  context.value.outline.selectedBlockId() === item.heading.blockId
                "
                [style.padding-inline-start.px]="8 + item.depth * 14"
                [attr.title]="item.heading.text"
                (click)="pick(item.heading.blockId)"
              >
                <bdi [textContent]="item.heading.text"></bdi>
              </button>
            </li>
          }
        </ul>
      }
    }`,
})
export class DocxNavigationHeadingsComponent {
  /** @internal */
  protected readonly context: DocxNavigationContext =
    injectNavigationContext('docxNavigationHeadings');
  /** @internal */
  protected readonly label: Signal<(key: string) => string> = injectNavigationLabel(this.context);
  /** @internal */
  protected readonly filter = signal('');
  /** @internal */
  protected readonly absent: Signal<boolean> = injectEditorState(selectDocumentAbsent);
  /** @internal */
  protected readonly items: Signal<readonly OutlineHeadingItem[]> = computed(() => {
    const all = this.context.value.outline.items();
    const needle = this.filter().trim().toLowerCase();
    if (needle.length === 0) return all;
    return all.filter((item) => item.heading.text.toLowerCase().includes(needle));
  });

  /** @internal */
  protected pick(blockId: string): void {
    this.context.value.outline.goTo(blockId);
    this.context.value.intents.picked();
  }
}

/**
 * The Find tab panel: the query field, match case and whole word, the match count, the
 * previous and next arrows, and the matches. Enter goes to the next match, and Shift+Enter to
 * the previous match.
 *
 * @public
 */
@Component({
  selector: '[docxNavigationFind]',
  changeDetection: ChangeDetectionStrategy.OnPush,
  imports: [DocxNavigationSearchBoxComponent, DocxNavigationIconComponent],
  host: {
    class: 'docx-nav__panel',
    role: 'tabpanel',
    id: 'docx-nav-panel-find',
    'aria-labelledby': 'docx-nav-tab-find',
    '[hidden]': "context.value.pane.tab() !== 'find'",
  },
  templateUrl: './navigation-find.component.html',
})
export class DocxNavigationFindComponent {
  /** @internal */
  protected readonly context: DocxNavigationContext = injectNavigationContext('docxNavigationFind');
  /** @internal */
  protected readonly label: Signal<(key: string) => string> = injectNavigationLabel(this.context);
  /** @internal */
  protected readonly upIcon: string = ARROW_UP_PATH;
  /** @internal */
  protected readonly downIcon: string = ARROW_DOWN_PATH;
  /** @internal */
  protected readonly autoFocus: Signal<boolean> = computed(() => {
    const { pane } = this.context.value;
    return pane.open() && pane.tab() === 'find';
  });
  /** What the result bar says. @internal */
  protected readonly status: Signal<string> = computed(() => {
    const { search, t } = this.context.value;
    const translate = t();
    if (search.query().trim().length === 0) return '';
    if (search.isPending()) return translate('navigation.find.searching');
    const total = search.matches().length;
    if (total === 0) return translate('navigation.find.noResults');
    const truncated = search.truncated();
    const index = search.activeIndex();
    if (index < 0) {
      return translate(truncated ? 'navigation.find.totalTruncated' : 'navigation.find.total', {
        total,
      });
    }
    return translate(truncated ? 'navigation.find.counterTruncated' : 'navigation.find.counter', {
      current: index + 1,
      total,
    });
  });

  /** Enter runs a query that waits for its debounce, then moves to a match. @internal */
  protected onEnter(backward: boolean): void {
    const { search } = this.context.value;
    if (search.isPending()) search.find(search.query());
    if (backward) search.previous();
    else search.next();
  }

  /** @internal */
  protected pick(index: number): void {
    this.context.value.search.goTo(index);
    this.context.value.intents.picked();
  }

  /** @internal */
  protected checked(event: Event): boolean {
    return (event.target as HTMLInputElement).checked;
  }
}

/**
 * The disc that opens the navigation pane. The pane shows it while it is closed. Content
 * replaces the icon.
 *
 * @public
 */
@Component({
  selector: 'button[docxNavigationToggle]',
  changeDetection: ChangeDetectionStrategy.OnPush,
  imports: [DocxNavigationIconComponent],
  host: {
    type: 'button',
    class: 'docx-nav__toggle',
    '[attr.aria-label]': "label()('navigation.openAriaLabel')",
    '[attr.aria-expanded]': 'context.value.pane.open()',
    '[attr.aria-keyshortcuts]': 'keyShortcuts()',
    '[attr.title]': 'title()',
    '(mousedown)': '$event.preventDefault()',
    '(click)': 'context.value.intents.toggle()',
  },
  template: `<ng-content><svg [docxNavigationIcon]="icon" [size]="20"></svg></ng-content>`,
})
export class DocxNavigationToggleComponent {
  /** @internal */
  protected readonly context: DocxNavigationContext =
    injectNavigationContext('docxNavigationToggle');
  /** @internal */
  protected readonly label: Signal<(key: string) => string> = injectNavigationLabel(this.context);
  /** @internal */
  protected readonly icon: string = TOC_PATH;
  /** The Find shortcut for this platform, such as `Ctrl+F` or `⌘+F`. */
  private readonly shortcut = platformShortcut('Ctrl+F');
  /** @internal */
  protected readonly keyShortcuts: Signal<string | null> = computed(() =>
    this.context.value.findShortcut() ? findKeyShortcuts(this.shortcut) : null
  );
  /**
   * The title names the Find shortcut while it is on. The resolved label goes in as a parameter,
   * never as catalog text: a translated modifier would name a key that does not open Find on
   * macOS. @internal
   */
  protected readonly title: Signal<string> = computed(() => {
    const t = this.context.value.t();
    return this.context.value.findShortcut()
      ? t('navigation.openShortcutTitle', { shortcut: this.shortcut })
      : t('navigation.openTitle');
  });
}
