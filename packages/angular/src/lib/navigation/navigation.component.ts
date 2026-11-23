import {
  ChangeDetectionStrategy,
  Component,
  ElementRef,
  NgZone,
  booleanAttribute,
  computed,
  effect,
  inject,
  input,
  numberAttribute,
  output,
  untracked,
  type Signal,
} from '@angular/core';
import { injectScopeClassName } from '../color-mode';
import { injectDocxEditor } from '../context';
import { injectChromeDir, type DocxEditorDirection } from '../i18n';
import type { DocxEditorTranslate } from '../root.directive';
import { injectFormControlLabel } from '../text-form-field/form-control-label';
import type { DocumentSearchHighlight } from '@docx-editor.dev/core/editor';
import { injectDocumentOutline } from './document-outline';
import { injectDocumentSearch } from './document-search';
import { DocxNavigationContext } from './navigation-context';
import { createNavigationFocus } from './navigation-focus';
import { NAVIGATION_PANE_INSET, navigationPaneReservation } from './navigation-geometry';
import { DocxNavigationGoToComponent } from './navigation-goto.component';
import {
  createNavigationPane,
  type NavigationPaneOptions,
  type NavigationPaneState,
  type NavigationTab,
} from './navigation-pane';
import {
  DocxNavigationFindComponent,
  DocxNavigationHeaderComponent,
  DocxNavigationHeadingsComponent,
  DocxNavigationTabsComponent,
  DocxNavigationToggleComponent,
} from './navigation-parts.component';

/**
 * The navigation pane: the document headings, Find, and Go to for bookmarks. Put it in the
 * viewport, before or after the content. The pane opens beside the page and moves the page only
 * when the left gutter is too narrow. On a narrow viewport, it covers the page.
 *
 * Ctrl+F (Cmd+F on macOS) opens the Find tab, and Ctrl+G (Cmd+Option+G on macOS) opens the Go
 * to tab, while focus is in this editor. The `openGoTo` editor command opens the Go to tab too.
 *
 * The pane keeps its own open state and tab. Bind `[(open)]` and `[(tab)]` to control them.
 *
 * Content replaces the packaged parts: `docxNavigationHeader`, `docxNavigationTabs`,
 * `docxNavigationHeadings`, `docxNavigationFind`, and `docxNavigationGoTo`.
 *
 * @example
 * ```html
 * <docx-editor-viewport>
 *   <docx-editor-navigation [(open)]="navigationOpen" />
 *   <docx-editor-content />
 * </docx-editor-viewport>
 * ```
 *
 * @public
 */
@Component({
  selector: 'docx-editor-navigation',
  changeDetection: ChangeDetectionStrategy.OnPush,
  imports: [
    DocxNavigationHeaderComponent,
    DocxNavigationTabsComponent,
    DocxNavigationHeadingsComponent,
    DocxNavigationFindComponent,
    DocxNavigationGoToComponent,
    DocxNavigationToggleComponent,
  ],
  providers: [DocxNavigationContext],
  host: {
    class: 'docx-nav',
    '[class.docx-editor]': "scope() !== ''",
    '[class.dark]': "scope().includes('dark')",
    '[class.docx-nav--open]': 'pane.open()',
    '[class.docx-nav--overlay]': 'pane.overlay()',
    '[attr.dir]': 'chromeDir() ?? null',
    '[attr.data-open]': "pane.open() ? 'true' : 'false'",
    '[style.--docx-nav-width]': "pane.paneWidth() + 'px'",
    '[style.--docx-nav-inset]': "inset + 'px'",
    '[style.--docx-nav-reservation]': "reservation() + 'px'",
    '(keydown)': 'onKeyDown($event)',
  },
  template: `@if (toggle() && !pane.open()) {
      <button docxNavigationToggle></button>
    }
    <aside
      class="docx-nav__panel-shell"
      [attr.aria-label]="label()('navigation.ariaLabel')"
      [attr.inert]="pane.open() ? null : ''"
    >
      <ng-content>
        <div docxNavigationHeader></div>
        <div docxNavigationTabs></div>
        <div docxNavigationHeadings></div>
        <div docxNavigationFind></div>
        <div docxNavigationGoTo></div>
      </ng-content>
    </aside>`,
})
export class DocxEditorNavigationComponent {
  /**
   * The label function. Defaults to the root's `translate`, and for keys that it does not
   * answer, to the active catalog.
   */
  readonly t = input<DocxEditorTranslate | undefined>(undefined);
  /** Show the disc that opens the closed pane. Defaults to `true`. */
  readonly toggle = input(true, { transform: booleanAttribute });
  /**
   * Which Find matches to highlight while the Find tab is open: `'all'` (default), `'active'`,
   * or `'none'`. The pane stops its highlight request when it closes or leaves the tab.
   */
  readonly searchHighlight = input<DocumentSearchHighlight>('all');
  /**
   * Whether Ctrl+F (Cmd+F on macOS) opens the pane on the Find tab. Defaults to `true`. The
   * shortcut applies only while focus is in this editor, so the rest of the page keeps the
   * browser's search. Set `false` to leave the shortcut to the browser everywhere.
   */
  readonly findShortcut = input(true, { transform: booleanAttribute });
  /**
   * Whether Ctrl+G (Cmd+Option+G on macOS) opens the pane on the Go to tab. Defaults to `true`,
   * and applies only while focus is in this editor. The `openGoTo` editor command opens the tab
   * either way.
   */
  readonly goToShortcut = input(true, { transform: booleanAttribute });
  /** The width of the panel, in px. Defaults to `NAVIGATION_PANE_WIDTH`. */
  readonly paneWidth = input<number | undefined, unknown>(undefined, {
    transform: (value: unknown) =>
      value === undefined || value === null ? undefined : numberAttribute(value),
  });
  /** The open state of an uncontrolled pane at the start. A change applies at once. */
  readonly defaultOpen = input<boolean | undefined>(undefined);
  /** The tab of an uncontrolled pane at the start. A change applies at once. */
  readonly defaultTab = input<NavigationTab | undefined>(undefined);
  /** The open state. Bind it to control the pane: a request then only emits `openChange`. */
  readonly open = input<boolean | undefined>(undefined);
  /** The tab. Bind it to control the tab: a request then only emits `tabChange`. */
  readonly tab = input<NavigationTab | undefined>(undefined);
  /** The pane asks to open (`true`) or to close (`false`). */
  readonly openChange = output<boolean>();
  /** The pane asks for a different tab. */
  readonly tabChange = output<NavigationTab>();

  private readonly element: HTMLElement = inject(ElementRef).nativeElement;
  /** @internal */
  protected readonly scope: Signal<'' | 'docx-editor ' | 'docx-editor dark '> =
    injectScopeClassName();
  /** @internal */
  protected readonly chromeDir: Signal<DocxEditorDirection | undefined> = injectChromeDir();
  /** @internal */
  protected readonly inset: number = NAVIGATION_PANE_INSET;
  private readonly rootLabel = injectFormControlLabel();
  /** The pane's `t`, else the root's `translate`, else the catalog. @internal */
  protected readonly label: Signal<DocxEditorTranslate> = computed(
    () => this.t() ?? this.rootLabel()
  );
  private readonly options: Signal<NavigationPaneOptions> = computed(() => ({
    open: this.open(),
    tab: this.tab(),
    defaultOpen: this.defaultOpen(),
    defaultTab: this.defaultTab(),
    paneWidth: this.paneWidth(),
  }));
  /** @internal */
  protected readonly pane: NavigationPaneState = createNavigationPane(
    this.options,
    {
      openChange: (value) => this.openChange.emit(value),
      tabChange: (value) => this.tabChange.emit(value),
    },
    () => this.element
  );
  /** @internal */
  protected readonly reservation: Signal<number> = computed(() =>
    navigationPaneReservation(this.pane.paneWidth())
  );
  private readonly focus = createNavigationFocus(
    this.pane,
    this.element,
    this.findShortcut,
    this.goToShortcut
  );

  constructor() {
    const search = injectDocumentSearch(() => ({
      highlight: this.pane.open() && this.pane.tab() === 'find' ? this.searchHighlight() : 'none',
    }));
    inject(DocxNavigationContext).connect({
      pane: this.pane,
      outline: injectDocumentOutline(),
      search,
      t: this.label,
      intents: this.focus.intents,
      findShortcut: this.findShortcut,
      goToShortcut: this.goToShortcut,
    });

    // The `openGoTo` command opens the Go to tab. One registration for the life of the pane:
    // an input change must not put it back over a host's own Go To UI, so the shortcut flag is
    // read when the chord arrives.
    const editor = injectDocxEditor();
    const zone = inject(NgZone);
    const goToShortcut = this.goToShortcut;
    const intents = this.focus.intents;
    effect((onCleanup) => {
      const instance = editor();
      if (!instance) return;
      onCleanup(
        untracked(() =>
          instance.setGoToChrome({
            onRequest: () => zone.run(() => intents.openTab('goto')),
            get shortcut() {
              return untracked(goToShortcut);
            },
          })
        )
      );
    });
  }

  /** @internal */
  protected onKeyDown(event: KeyboardEvent): void {
    this.focus.onKeyDown(event);
  }
}
