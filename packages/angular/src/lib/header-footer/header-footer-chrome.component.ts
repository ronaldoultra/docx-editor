import {
  ChangeDetectionStrategy,
  Component,
  ElementRef,
  NgZone,
  computed,
  effect,
  inject,
  input,
  signal,
  untracked,
  viewChild,
  type Signal,
} from '@angular/core';
import type { EditorCommand, HeaderFooterState } from '@docx-editor.dev/core/contracts/editor';
import { listenForOutsidePress } from '@docx-editor.dev/core/editor';
import { localizeDisabledReason } from '@docx-editor.dev/core/i18n';
import { injectDocxEditor } from '../context';
import { injectEditorState } from '../editor-state';
import { injectTranslation } from '../i18n';
import { guardToolbarMousedown } from '../toolbar/toolbar-registry';
import { injectHeaderFooterState } from './header-footer-state';
import { injectScopedChromeAnchor } from './scoped-chrome-anchor';

const TWIPS_PER_INCH = 1440;

const twipsToInches = (twips: number): number => Math.round((twips / TWIPS_PER_INCH) * 100) / 100;

const inchesToTwips = (inches: number): number => Math.round(inches * TWIPS_PER_INCH);

const PAGE_FIELDS = [
  { field: 'PAGE', labelKey: 'headerFooter.insertPageNumber' },
  { field: 'NUMPAGES', labelKey: 'headerFooter.insertTotalPages' },
  { field: 'SECTIONPAGES', labelKey: 'headerFooter.insertSectionPages' },
  { field: 'PAGE_X_OF_Y', labelKey: 'headerFooter.insertPageXofY' },
] as const;

/** A command of the options menu, with whether the engine allows it now and why not. */
interface GatedCommand {
  readonly command: EditorCommand;
  readonly enabled: boolean;
  readonly reason: string | null;
}

/** A page field row of the options menu. */
interface PageFieldRow extends GatedCommand {
  readonly field: string;
  readonly label: string;
}

/** The commands of the options menu for the open region. */
interface OptionsMenuModel {
  readonly fields: readonly PageFieldRow[];
  readonly titlePage: GatedCommand;
  readonly evenOdd: GatedCommand;
  readonly link: GatedCommand;
  readonly remove: GatedCommand;
}

/**
 * The bar on the open header or footer: the region label, such as "First page header",
 * "Same as previous" when the section inherits the part, and an Options menu. The menu inserts
 * page fields, sets a different first page and different odd and even pages, links or unlinks
 * the part, sets the distances from the page edge, removes the part, and closes the region.
 *
 * The bar shows only while a header or footer is open, and it follows the painted region. Put it
 * inside `<docx-editor-viewport>`. The packaged `<docx-editor>` shows it with its chrome.
 *
 * @example
 * ```html
 * <docx-editor-viewport>
 *   <docx-editor-header-footer-chrome />
 *   <docx-editor-content />
 * </docx-editor-viewport>
 * ```
 *
 * @public
 */
@Component({
  selector: 'docx-editor-header-footer-chrome',
  changeDetection: ChangeDetectionStrategy.OnPush,
  host: { style: 'display: contents' },
  template: `
    @if (state(); as current) {
      <div
        #bar
        role="region"
        data-testid="docx-hf-chrome"
        [class]="barClass()"
        [attr.aria-label]="label('headerFooter.chromeAriaLabel')"
        [style]="anchor()"
        style="z-index: 10"
        (mousedown)="guard($event)"
      >
        <div class="docx-context-bar__label">
          <span class="docx-context-bar__title">{{ label(regionKey()) }}</span>
          @if (current.inherited) {
            <span
              class="docx-context-bar__status"
              data-testid="docx-hf-inherited"
              [attr.title]="label('headerFooter.sameAsPreviousHint')"
            >
              {{ label('headerFooter.sameAsPrevious') }}
            </span>
          }
        </div>
        <div #options class="docx-hf-chrome__options" (mousedown)="guard($event)">
          <button
            type="button"
            class="docx-context-bar__options-trigger"
            aria-haspopup="menu"
            [attr.aria-expanded]="open()"
            (click)="toggle()"
          >
            {{ label('headerFooter.options') }}
          </button>
          @if (open() && menu(); as items) {
            <div class="docx-hf-chrome__options-menu" role="menu">
              @for (item of items.fields; track item.field) {
                <button
                  type="button"
                  role="menuitem"
                  class="docx-hf-chrome__menu-item"
                  [disabled]="!item.enabled"
                  [attr.title]="item.reason"
                  (click)="run(item.command, true)"
                >
                  {{ item.label }}
                </button>
              }
              <div class="docx-hf-chrome__menu-separator" role="separator"></div>
              <label class="docx-hf-chrome__menu-row">
                <input
                  type="checkbox"
                  [checked]="current.titlePage === true"
                  [disabled]="!items.titlePage.enabled"
                  [attr.title]="items.titlePage.reason"
                  (change)="run(items.titlePage.command)"
                />
                <span>{{ label('headerFooter.differentFirstPage') }}</span>
              </label>
              <label class="docx-hf-chrome__menu-row">
                <input
                  type="checkbox"
                  [checked]="current.evenAndOddHeaders === true"
                  [disabled]="!items.evenOdd.enabled"
                  [attr.title]="items.evenOdd.reason"
                  (change)="run(items.evenOdd.command)"
                />
                <span>
                  {{ label('headerFooter.differentOddEven') }}
                  <span class="docx-hf-chrome__menu-hint">
                    {{ label('headerFooter.differentOddEvenHint') }}
                  </span>
                </span>
              </label>
              <div class="docx-hf-chrome__menu-separator" role="separator"></div>
              <button
                type="button"
                role="menuitem"
                class="docx-hf-chrome__menu-item"
                [disabled]="!items.link.enabled"
                [attr.title]="items.link.reason"
                (click)="run(items.link.command)"
              >
                {{
                  label(
                    current.inherited
                      ? 'headerFooter.unlinkFromPrevious'
                      : 'headerFooter.linkToPrevious'
                  )
                }}
              </button>
              <div class="docx-hf-chrome__menu-separator" role="separator"></div>
              <label class="docx-hf-chrome__menu-row docx-hf-chrome__menu-row--distance">
                <span>{{ label('headerFooter.headerDistance') }}</span>
                <input
                  type="number"
                  min="0"
                  step="0.01"
                  [attr.aria-label]="label('headerFooter.headerDistance')"
                  [value]="headerInches()"
                  (input)="headerInches.set(valueOf($event))"
                  (blur)="applyDistance('headerDistanceTwips', headerInches())"
                />
                <span class="docx-hf-chrome__unit">in</span>
              </label>
              <label class="docx-hf-chrome__menu-row docx-hf-chrome__menu-row--distance">
                <span>{{ label('headerFooter.footerDistance') }}</span>
                <input
                  type="number"
                  min="0"
                  step="0.01"
                  [attr.aria-label]="label('headerFooter.footerDistance')"
                  [value]="footerInches()"
                  (input)="footerInches.set(valueOf($event))"
                  (blur)="applyDistance('footerDistanceTwips', footerInches())"
                />
                <span class="docx-hf-chrome__unit">in</span>
              </label>
              <div class="docx-hf-chrome__menu-separator" role="separator"></div>
              <button
                type="button"
                role="menuitem"
                class="docx-hf-chrome__menu-item"
                [disabled]="!items.remove.enabled"
                [attr.title]="items.remove.reason"
                (click)="run(items.remove.command)"
              >
                {{
                  label(
                    current.editing === 'header'
                      ? 'headerFooter.removeHeader'
                      : 'headerFooter.removeFooter'
                  )
                }}
              </button>
              <div class="docx-hf-chrome__menu-separator" role="separator"></div>
              <button
                type="button"
                role="menuitem"
                class="docx-hf-chrome__menu-item"
                data-testid="docx-hf-close"
                (click)="run({ type: 'exitHeaderFooter' }, true)"
              >
                {{ label('common.close') }}
              </button>
            </div>
          }
        </div>
      </div>
    }
  `,
})
export class DocxEditorHeaderFooterChromeComponent {
  /** Extra classes for the bar. */
  readonly className = input<string | undefined>(undefined);

  private readonly editor = injectDocxEditor();
  private readonly translation = injectTranslation();
  private readonly zone = inject(NgZone);
  private readonly bar = viewChild<ElementRef<HTMLElement>>('bar');
  private readonly options = viewChild<ElementRef<HTMLElement>>('options');
  /** A new value after each engine change, so the command gates run again. */
  private readonly revision = injectEditorState((snapshot) => snapshot);
  private readonly headerFooter = injectHeaderFooterState();

  /** The open region, or `null` while the caret is in the body. @internal */
  protected readonly state: Signal<HeaderFooterState | null> = computed(() => {
    const current = this.headerFooter();
    return current?.editing ? current : null;
  });
  /** @internal */
  protected readonly open = signal(false);
  /** @internal */
  protected readonly headerInches = signal('');
  /** @internal */
  protected readonly footerInches = signal('');
  /** @internal */
  protected readonly anchor: Signal<Readonly<Record<string, string>>> = injectScopedChromeAnchor(
    computed(() => this.bar()?.nativeElement),
    (viewport) => viewport.querySelector<HTMLElement>('[data-docx-hf-active]'),
    'story-label'
  );
  /** @internal */
  protected readonly barClass: Signal<string> = computed(() => {
    const extra = this.className();
    return `docx-context-bar docx-hf-chrome${extra ? ` ${extra}` : ''}`;
  });
  /** @internal */
  protected readonly regionKey: Signal<string> = computed(() => {
    const current = this.state();
    const header = current?.editing === 'header';
    if (current?.variant === 'first') {
      return header ? 'headerFooter.firstPageHeader' : 'headerFooter.firstPageFooter';
    }
    if (current?.variant === 'even') {
      return header ? 'headerFooter.evenPageHeader' : 'headerFooter.evenPageFooter';
    }
    return header ? 'headerFooter.header' : 'headerFooter.footer';
  });
  /** @internal */
  protected readonly menu: Signal<{
    readonly fields: readonly {
      readonly command: EditorCommand;
      readonly enabled: boolean;
      readonly reason: string | null;
      readonly field: string;
      readonly label: string;
    }[];
    readonly titlePage: {
      readonly command: EditorCommand;
      readonly enabled: boolean;
      readonly reason: string | null;
    };
    readonly evenOdd: {
      readonly command: EditorCommand;
      readonly enabled: boolean;
      readonly reason: string | null;
    };
    readonly link: {
      readonly command: EditorCommand;
      readonly enabled: boolean;
      readonly reason: string | null;
    };
    readonly remove: {
      readonly command: EditorCommand;
      readonly enabled: boolean;
      readonly reason: string | null;
    };
  } | null> = computed((): OptionsMenuModel | null => {
    this.revision();
    const current = this.state();
    if (!current?.editing) return null;
    return {
      fields: PAGE_FIELDS.map((item) => ({
        ...this.gate({ type: 'insertPageField', field: item.field }),
        field: item.field,
        label: this.label(item.labelKey),
      })),
      titlePage: this.gate({ type: 'setHeaderFooterOptions', titlePage: !current.titlePage }),
      evenOdd: this.gate({
        type: 'setHeaderFooterOptions',
        evenAndOddHeaders: !current.evenAndOddHeaders,
      }),
      link: this.gate(
        current.inherited
          ? { type: 'unlinkHeaderFooterFromPrevious' }
          : { type: 'linkHeaderFooterToPrevious' }
      ),
      remove: this.gate({ type: 'removeHeaderFooter', position: current.editing }),
    };
  });

  constructor() {
    // Leaving the region closes the menu.
    effect(() => {
      if (!this.state()) untracked(() => this.open.set(false));
    });
    // A press outside the menu closes it, also a press that the pages cancel.
    effect((onCleanup) => {
      const popup = this.open() ? this.options()?.nativeElement : undefined;
      if (!popup) return;
      onCleanup(
        listenForOutsidePress({
          popup,
          close: () => this.zone.run(() => this.open.set(false)),
        })
      );
    });
    // The open menu shows the distances of the section in inches.
    effect(() => {
      const current = this.state();
      if (!this.open() || !current) return;
      const { headerDistanceTwips, footerDistanceTwips } = current;
      if (headerDistanceTwips === undefined || footerDistanceTwips === undefined) return;
      untracked(() => {
        this.headerInches.set(String(twipsToInches(headerDistanceTwips)));
        this.footerInches.set(String(twipsToInches(footerDistanceTwips)));
      });
    });
  }

  /** @internal */
  protected label(key: string): string {
    const t = this.translation.t();
    return t(key as Parameters<typeof t>[0]);
  }

  /** Keep presses on the bar from moving the document caret. Fields keep their focus. @internal */
  protected guard(event: Event): void {
    guardToolbarMousedown(event);
  }

  /** @internal */
  protected toggle(): void {
    this.open.update((open) => !open);
  }

  /** @internal */
  protected valueOf(event: Event): string {
    return (event.target as HTMLInputElement).value;
  }

  /** Run a menu command. `close` also closes the menu. @internal */
  protected run(command: EditorCommand, close = false): void {
    this.editor()?.exec(command);
    if (close) this.open.set(false);
  }

  /** Set a distance from the page edge. A value that is not a number changes nothing. @internal */
  protected applyDistance(field: 'headerDistanceTwips' | 'footerDistanceTwips', raw: string): void {
    const inches = Number.parseFloat(raw);
    if (!Number.isFinite(inches)) return;
    this.editor()?.exec({ type: 'setHeaderFooterOptions', [field]: inchesToTwips(inches) });
  }

  private gate(command: EditorCommand): GatedCommand {
    const editor = this.editor();
    if (!editor) return { command, enabled: false, reason: null };
    const result = untracked(() => editor.can(command));
    return {
      command,
      enabled: result.ok,
      reason: result.ok
        ? null
        : localizeDisabledReason(result.reason ?? null, this.translation.t()),
    };
  }
}
