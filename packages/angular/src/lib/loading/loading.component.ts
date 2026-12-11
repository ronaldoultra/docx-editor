import { NgTemplateOutlet } from '@angular/common';
import {
  ChangeDetectionStrategy,
  Component,
  Directive,
  NgZone,
  TemplateRef,
  ViewContainerRef,
  ViewEncapsulation,
  booleanAttribute,
  computed,
  contentChild,
  effect,
  inject,
  input,
  isDevMode,
  signal,
  untracked,
  viewChild,
  type InputSignal,
  type InputSignalWithTransform,
  type Signal,
} from '@angular/core';
import type { TFunction } from '@docx-editor.dev/core/i18n';
import type { EditorSnapshot } from '@docx-editor.dev/core/contracts/editor';
import { TWIPS_PER_INCH } from '@docx-editor.dev/core/editor';
import { injectDocxEditor, injectDocxEditorContext } from '../context';
import { injectEditorState } from '../editor-state';
import { injectTranslation } from '../i18n';

const twipsToPixels = (twips: number): number => (twips / TWIPS_PER_INCH) * 96;

const selectShowLoading = (snapshot: EditorSnapshot): boolean =>
  snapshot.isLoading || snapshot.isOpening === true;

interface LoadingPageSize {
  readonly width: number;
  readonly height: number;
}

const selectLoadingPageSize = (snapshot: EditorSnapshot): LoadingPageSize => ({
  width: twipsToPixels(snapshot.pageSetup?.pageWidthTwips ?? 12_240) * snapshot.zoom,
  height: twipsToPixels(snapshot.pageSetup?.pageHeightTwips ?? 15_840) * snapshot.zoom,
});

const sameLoadingPageSize = (a: LoadingPageSize, b: LoadingPageSize): boolean =>
  a.width === b.width && a.height === b.height;

const NOT_DARK: Signal<boolean> = signal(false);

let warnedWithoutChrome = false;

/**
 * Warn once that a `docxLoadingIndicator` template in `<docx-editor>` does nothing with
 * `chrome` set to `false`, which renders no loading screen.
 *
 * @internal
 */
export function warnLoadingIndicatorWithoutChrome(): void {
  if (warnedWithoutChrome || !isDevMode()) return;
  warnedWithoutChrome = true;
  console.warn(
    '[docx-editor] the docxLoadingIndicator template is ignored with chrome set to false, ' +
      'which renders no loading screen. Compose <docx-editor-loading overlay> with a ' +
      'docxLoadingIndicator template in a positioned box instead.'
  );
}

/**
 * Your own loading indicator, in place of the packaged spinner. Put it in
 * `<docx-editor-loading>` or in `<docx-editor>`. With `overlay`, the indicator moves below the
 * laid-out pages while a large document lays out its remaining pages.
 *
 * @example
 * ```html
 * <docx-editor-loading overlay>
 *   <ng-template docxLoadingIndicator><my-logo-spinner /></ng-template>
 * </docx-editor-loading>
 * ```
 *
 * @public
 */
@Directive({ selector: 'ng-template[docxLoadingIndicator]' })
export class DocxLoadingIndicatorDirective {
  /** The indicator template. */
  readonly template: TemplateRef<unknown> = inject(TemplateRef);
}

/**
 * Your own first loading screen, in place of the whole packaged screen of
 * `<docx-editor-loading>`.
 *
 * @example
 * ```html
 * <docx-editor-loading>
 *   <ng-template docxLoadingScreen><p>Opening the document…</p></ng-template>
 * </docx-editor-loading>
 * ```
 *
 * @public
 */
@Directive({ selector: 'ng-template[docxLoadingScreen]' })
export class DocxLoadingScreenDirective {
  /** The screen template. */
  readonly template: TemplateRef<unknown> = inject(TemplateRef);
}

/**
 * The packaged loading spinner. It is decorative (`aria-hidden`), so put a text label beside it.
 *
 * @public
 */
@Component({
  selector: 'docx-editor-loading-spinner',
  changeDetection: ChangeDetectionStrategy.OnPush,
  encapsulation: ViewEncapsulation.None,
  host: { style: 'display: contents' },
  template: `<span [class]="spinnerClass()" aria-hidden="true"></span>`,
})
export class DocxEditorLoadingSpinnerComponent {
  /** Extra classes for the spinner. */
  readonly className: InputSignal<string | undefined> = input<string | undefined>(undefined);

  /** @internal */
  protected readonly spinnerClass: Signal<string> = computed(() => {
    const extra = this.className();
    return `docx-editor__loading-spinner${extra ? ` ${extra}` : ''}`;
  });
}

/**
 * The loading screen of the root: a blank page of the document's size with a spinner, while
 * the engine loads or opens a document. Put it inside `docxEditorRoot`.
 *
 * With `overlay`, the screen covers the workspace instead of taking its place in the flow, and
 * while a large document lays out its remaining pages, the indicator moves below the laid-out
 * pages. Give the element that holds it `position: relative`.
 *
 * A `docxLoadingIndicator` template replaces only the spinner. A `docxLoadingScreen` template
 * replaces the whole first screen.
 *
 * @example
 * ```html
 * <ng-container docxEditorRoot [document]="bytes()">
 *   <div style="position: relative; height: 100%">
 *     <docx-editor-viewport><docx-editor-content /></docx-editor-viewport>
 *     <docx-editor-loading overlay />
 *   </div>
 * </ng-container>
 * ```
 *
 * @public
 */
@Component({
  selector: 'docx-editor-loading',
  imports: [NgTemplateOutlet, DocxEditorLoadingSpinnerComponent],
  changeDetection: ChangeDetectionStrategy.OnPush,
  encapsulation: ViewEncapsulation.None,
  host: { style: 'display: contents' },
  template: `
    <ng-template #status>
      @if (indicatorTemplate(); as custom) {
        <ng-container [ngTemplateOutlet]="custom" />
      } @else {
        <docx-editor-loading-spinner />
        <span class="docx-editor-sr-only">{{ t()('loading.label') }}</span>
      }
    </ng-template>
    @if (visible()) {
      <div [class]="screenClass()" [style]="styles() ?? null" role="status" aria-live="polite">
        @if (screen(); as custom) {
          <ng-container [ngTemplateOutlet]="custom.template" />
        } @else {
          <div
            class="docx-paginated-surface docx-editor__loading-surface"
            [style.width.px]="pageWidth()"
            [style.height.px]="pageHeight()"
          >
            <div class="docx-pages">
              <div class="docx-page docx-editor__loading-page">
                <div class="docx-editor__loading-page-status">
                  <ng-container [ngTemplateOutlet]="status" />
                </div>
              </div>
            </div>
          </div>
        }
      </div>
    }
  `,
})
export class DocxEditorLoadingComponent {
  /** Show the screen even when the engine is not loading. */
  readonly when: InputSignalWithTransform<boolean, unknown> = input(false, {
    transform: booleanAttribute,
  });
  /**
   * Cover the workspace, and move the indicator below the laid-out pages while a large
   * document lays out its remaining pages.
   */
  readonly overlay: InputSignalWithTransform<boolean, unknown> = input(false, {
    transform: booleanAttribute,
  });
  /** Extra classes for the screen. */
  readonly className: InputSignal<string | undefined> = input<string | undefined>(undefined);
  /** Inline styles for the screen. */
  readonly styles: InputSignal<Readonly<Record<string, string>> | undefined> = input<
    Readonly<Record<string, string>> | undefined
  >(undefined);
  /**
   * An indicator template in place of the packaged spinner. A `docxLoadingIndicator` template
   * inside the element wins over it.
   */
  readonly indicator: InputSignal<TemplateRef<unknown> | undefined> = input<
    TemplateRef<unknown> | undefined
  >(undefined);

  private readonly ownIndicator = contentChild(DocxLoadingIndicatorDirective);
  /** @internal */
  protected readonly screen: Signal<DocxLoadingScreenDirective | undefined> = contentChild(
    DocxLoadingScreenDirective
  );
  private readonly status = viewChild.required<TemplateRef<unknown>>('status');

  private readonly editor = injectDocxEditor();
  private readonly dark: Signal<boolean> = injectDocxEditorContext()?.dark ?? NOT_DARK;
  /** @internal */
  protected readonly t: Signal<TFunction> = injectTranslation().t;
  private readonly showLoading: Signal<boolean> = injectEditorState(selectShowLoading);
  private readonly pageSize: Signal<LoadingPageSize> = injectEditorState(
    selectLoadingPageSize,
    sameLoadingPageSize
  );
  /** The page width of the packaged screen, in px. @internal */
  protected readonly pageWidth: Signal<number> = computed(() => this.pageSize().width);
  /** The page height of the packaged screen, in px. @internal */
  protected readonly pageHeight: Signal<number> = computed(() => this.pageSize().height);
  /** The element below the laid-out pages that the engine publishes, or `null`. */
  private readonly below = signal<HTMLElement | null>(null);

  /** @internal */
  protected readonly indicatorTemplate: Signal<TemplateRef<unknown> | undefined> = computed(
    () => this.ownIndicator()?.template ?? this.indicator()
  );

  /** The first pages show and take input, so the opening state is over. @internal */
  protected readonly visible: Signal<boolean> = computed(
    () => this.below() === null && (this.when() || this.showLoading())
  );

  /** @internal */
  protected readonly screenClass: Signal<string> = computed(() => {
    const extra = this.className();
    return `docx-editor${this.dark() ? ' dark' : ''} docx-editor__loading${
      this.overlay() ? ' docx-editor__loading--overlay' : ''
    }${extra ? ` ${extra}` : ''}`;
  });

  constructor() {
    const zone = inject(NgZone);
    const below = this.below;
    // Only the overlay takes the element below the pages: the packaged frame has one.
    effect((onCleanup) => {
      const editor = this.editor();
      if (!editor || !this.overlay()) return;
      zone.runOutsideAngular(() => editor.setOpeningIndicatorHost({ publish: below.set }));
      onCleanup(() => {
        zone.runOutsideAngular(() => editor.setOpeningIndicatorHost(null));
        below.set(null);
      });
    });

    // Render the indicator into the published element while the remaining pages lay out.
    const container = inject(ViewContainerRef);
    effect((onCleanup) => {
      const element = this.below();
      const template = this.status();
      // Read the indicator here, so a new template renders again.
      this.indicatorTemplate();
      if (!element) return;
      const view = untracked(() => container.createEmbeddedView(template));
      element.replaceChildren(...view.rootNodes);
      view.detectChanges();
      onCleanup(() => view.destroy());
    });
  }
}
