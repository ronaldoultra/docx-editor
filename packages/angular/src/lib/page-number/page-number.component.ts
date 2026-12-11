import {
  ChangeDetectionStrategy,
  Component,
  DestroyRef,
  ElementRef,
  Injector,
  NgZone,
  ViewEncapsulation,
  afterNextRender,
  computed,
  effect,
  inject,
  input,
  signal,
  untracked,
  viewChild,
  type InputSignal,
  type Signal,
} from '@angular/core';
import type { EditorSnapshot } from '@docx-editor.dev/core/contracts/editor';
import { hostWindowOf } from '@docx-editor.dev/core/editor';
import { injectScopeClassName } from '../color-mode';
import { injectDocxEditor, injectDocxEditorContext } from '../context';
import { injectEditorState } from '../editor-state';
import { injectNavigationLayout } from '../navigation/navigation-layout';
import type { DocxEditorTranslate } from '../root.directive';
import { injectFormControlLabel } from '../text-form-field/form-control-label';
import { DocxEditorViewportComponent } from '../viewport.component';

const HIDE_DELAY_MS = 600;
// No count while a document opens: its layout is still partial, so a total would be wrong.
const selectTotalPages = (snapshot: EditorSnapshot): number =>
  snapshot.isOpening === true ? 0 : snapshot.page.total;

/** Where a page number inside the viewport renders: the viewport's parent element. */
interface OverlayTarget {
  readonly host: HTMLElement;
  /** Whether `host` or an ancestor already carries the `.docx-editor` scope. */
  readonly scoped: boolean;
}

/**
 * The floating, localized page readout of the root's `<docx-editor-viewport>`.
 *
 * It shows while a document of more than one page scrolls, and it fades after 600 ms without a
 * scroll. It shows no count while a document opens. The readout is positioned `absolute`
 * against the nearest positioned ancestor, so give the element that holds the viewport
 * `position: relative`.
 *
 * Put it beside the viewport or inside it. Inside the viewport, it moves its readout into the
 * viewport's parent element, so the readout stays in view while the pages scroll.
 *
 * @example
 * ```html
 * <div style="position: relative; height: 100%">
 *   <docx-editor-viewport>
 *     <docx-editor-content />
 *   </docx-editor-viewport>
 *   <docx-editor-page-number />
 * </div>
 * ```
 *
 * @public
 */
@Component({
  selector: 'docx-editor-page-number',
  changeDetection: ChangeDetectionStrategy.OnPush,
  encapsulation: ViewEncapsulation.None,
  host: { style: 'display: contents' },
  template: `
    @if (shown()) {
      <div
        #chip
        role="status"
        aria-live="polite"
        [class]="chipClass()"
        [style]="styles() ?? null"
        [attr.data-visible]="visible() ? 'true' : 'false'"
      >
        {{ label() }}
      </div>
    }
  `,
})
export class DocxEditorPageNumberComponent {
  /** Extra classes for the readout. */
  readonly className: InputSignal<string | undefined> = input<string | undefined>(undefined);
  /** Inline styles for the readout. */
  readonly styles: InputSignal<Readonly<Record<string, string>> | undefined> = input<
    Readonly<Record<string, string>> | undefined
  >(undefined);

  private readonly editor = injectDocxEditor();
  private readonly layout = injectNavigationLayout();
  private readonly dark: Signal<boolean> = injectDocxEditorContext()?.dark ?? signal(false);
  private readonly ancestorScope = injectScopeClassName();
  private readonly translate: Signal<DocxEditorTranslate> = injectFormControlLabel();
  private readonly inside = inject(DocxEditorViewportComponent, { optional: true }) !== null;
  private readonly target = signal<OverlayTarget | null>(null);
  private readonly current = signal(1);
  private readonly chip = viewChild<ElementRef<HTMLElement>>('chip');
  /** The page total, or `0` while a document opens. @internal */
  protected readonly total: Signal<number> = injectEditorState(selectTotalPages);
  private readonly visibleState = signal(false);
  /** @internal */
  protected readonly visible: Signal<boolean> = this.visibleState.asReadonly();

  /** Inside the viewport, nothing renders until the viewport's parent is known. @internal */
  protected readonly shown: Signal<boolean> = computed(
    () => this.total() > 1 && (!this.inside || this.target() !== null)
  );

  /** @internal */
  protected readonly chipClass: Signal<string> = computed(() => {
    const target = this.target();
    // The viewport scoped everything inside it; its parent may not be scoped.
    const scope = target
      ? target.scoped
        ? ''
        : `docx-editor ${this.dark() ? 'dark ' : ''}`
      : this.ancestorScope();
    const extra = this.className();
    return `${scope}docx-editor-shell__page-indicator-chip docx-editor__page-number${
      extra ? ` ${extra}` : ''
    }`;
  });

  /** @internal */
  protected readonly label: Signal<string> = computed(() => {
    const current = this.current();
    const total = this.total();
    return this.translate()('viewer.pageIndicator', { current, total })
      .replace(/\{current\}/g, String(current))
      .replace(/\{total\}/g, String(total));
  });

  constructor() {
    const injector = inject(Injector);
    const zone = inject(NgZone);
    const visible = this.visibleState;

    if (this.inside) {
      // Read the viewport's parent after the render that mounts it, never during it.
      effect(() => {
        const viewport = this.layout?.viewport() ?? null;
        afterNextRender(
          () => {
            const host = viewport?.parentElement ?? null;
            this.target.set(host ? { host, scoped: host.closest('.docx-editor') !== null } : null);
          },
          { injector }
        );
      });
    }

    // Inside the scroll container, an absolute readout scrolls away with the pages: move it out.
    let moved: HTMLElement | null = null;
    effect(() => {
      const chip = this.chip()?.nativeElement ?? null;
      const host = this.target()?.host ?? null;
      if (!chip || !host) return;
      if (chip.parentElement !== host) host.appendChild(chip);
      moved = chip;
    });
    // The host element leaves with its view; a moved readout does not.
    inject(DestroyRef).onDestroy(() => moved?.remove());

    effect((onCleanup) => {
      const editor = this.editor();
      const viewport = this.layout?.viewport() ?? null;
      const total = this.total();
      visible.set(false);
      if (!editor || !viewport || total <= 1) return;
      untracked(() => this.current.set(editor.getCurrentPage('viewport')));
      const win = hostWindowOf(viewport);
      let hideTimer: number | null = null;
      const onScroll = () => {
        this.current.set(editor.getCurrentPage('viewport'));
        visible.set(true);
        if (hideTimer !== null) win.clearTimeout(hideTimer);
        hideTimer = win.setTimeout(() => visible.set(false), HIDE_DELAY_MS);
      };
      zone.runOutsideAngular(() =>
        viewport.addEventListener('scroll', onScroll, { passive: true })
      );
      onCleanup(() => {
        viewport.removeEventListener('scroll', onScroll);
        if (hideTimer !== null) win.clearTimeout(hideTimer);
      });
    });
  }
}
