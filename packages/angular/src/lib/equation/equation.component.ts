import {
  ChangeDetectionStrategy,
  Component,
  ElementRef,
  Injector,
  NgZone,
  afterNextRender,
  computed,
  effect,
  inject,
  signal,
  untracked,
  viewChild,
  type Signal,
} from '@angular/core';
import type { DocxEditorInstance, EquationActivation } from '@docx-editor.dev/core/editor';
import { hostDocumentOf, listenForOutsidePress } from '@docx-editor.dev/core/editor';
import { localizeDisabledReason } from '@docx-editor.dev/core/i18n';
import { injectDocxEditor } from '../context';
import { injectEditorState } from '../editor-state';
import { injectTranslation } from '../i18n';

/** The open popup: the equation, the engine mount it belongs to, the draft, and a refusal. */
interface EquationPopupState {
  readonly activation: EquationActivation;
  readonly mountGeneration: number;
  readonly draft: string;
  readonly error: boolean;
}

/** What the reader can do with the open equation, and why not. */
interface EquationAvailability {
  readonly replaceEnabled: boolean;
  readonly removeEnabled: boolean;
  readonly reason: string | null;
}

const UNAVAILABLE: EquationAvailability = {
  replaceEnabled: false,
  removeEnabled: false,
  reason: null,
};

/** Keep button presses from moving the document caret. Fields keep their normal focus. */
function guardMousedown(event: MouseEvent): void {
  const tag = (event.target as HTMLElement | null)?.tagName;
  if (tag === 'INPUT' || tag === 'SELECT' || tag === 'TEXTAREA') return;
  event.preventDefault();
}

let nextId = 0;

/**
 * The equation popup: a press on an Office Math equation opens it with the equation's linear
 * form, such as `x^{2}`. Apply replaces the equation with the edited text, and Delete removes
 * it. Enter applies, Escape closes, and a press outside closes without moving the focus.
 *
 * Put it inside `<docx-editor-viewport>`, or name it as the `equation` entry of the popup
 * registry. While it exists, it registers the equation UI with the engine. The packaged
 * `<docx-editor>` shows it unless the `equation` entry of `DOCX_EDITOR_POPUPS` is `false`.
 *
 * @example
 * ```html
 * <docx-editor-viewport>
 *   <docx-editor-content />
 *   <docx-editor-equation />
 * </docx-editor-viewport>
 * ```
 *
 * @public
 */
@Component({
  selector: 'docx-editor-equation',
  changeDetection: ChangeDetectionStrategy.OnPush,
  host: { style: 'display: contents' },
  template: `
    @if (state(); as current) {
      <div
        #panel
        class="docx-equation-popup"
        data-testid="equation-popup"
        role="dialog"
        aria-modal="false"
        [attr.aria-label]="label('equationPopup.title')"
        [style.left]="placement()?.left ?? null"
        [style.top]="placement()?.top ?? null"
        (mousedown)="guard($event)"
      >
        <label class="docx-editor-sr-only" [attr.for]="inputId">
          {{ label('equationPopup.inputLabel') }}
        </label>
        <input
          #field
          [id]="inputId"
          class="docx-equation-popup__input"
          data-testid="equation-popup-input"
          [value]="current.draft"
          [placeholder]="label('equationPopup.placeholder')"
          spellcheck="false"
          [attr.aria-describedby]="describedBy()"
          (input)="onInput($event)"
          (keydown)="onKeydown($event)"
        />
        @if (current.error) {
          <div
            [id]="errorId"
            class="docx-equation-popup__error"
            data-testid="equation-popup-error"
            role="alert"
          >
            {{ label('equationPopup.refused') }}
          </div>
        }
        @if (availability().reason; as reason) {
          <div
            [id]="reasonId"
            class="docx-equation-popup__error"
            data-testid="equation-popup-disabled-reason"
            role="status"
          >
            {{ reason }}
          </div>
        }
        <div class="docx-equation-popup__actions">
          <button
            type="button"
            class="docx-equation-popup__apply"
            data-testid="equation-popup-apply"
            [disabled]="!availability().replaceEnabled"
            [attr.title]="availability().reason"
            (mousedown)="guard($event)"
            (click)="apply(field.value)"
          >
            {{ label('equationPopup.apply') }}
          </button>
          <button
            type="button"
            class="docx-equation-popup__delete"
            data-testid="equation-popup-delete"
            [disabled]="!availability().removeEnabled"
            [attr.title]="availability().reason"
            (mousedown)="guard($event)"
            (click)="remove()"
          >
            {{ label('equationPopup.delete') }}
          </button>
        </div>
      </div>
    }
  `,
})
export class DocxEditorEquationComponent {
  /** The open popup, or `null`. */
  private readonly current = signal<EquationPopupState | null>(null);
  /** @internal */
  protected readonly state: Signal<{ readonly draft: string; readonly error: boolean } | null> =
    this.current;
  /** @internal */
  protected readonly placement = signal<{ left: string; top: string } | null>(null);
  /** @internal */
  protected readonly inputId: string = `docx-equation-${++nextId}-input`;
  /** @internal */
  protected readonly errorId: string = `docx-equation-${nextId}-error`;
  /** @internal */
  protected readonly reasonId: string = `docx-equation-${nextId}-reason`;

  private readonly translation = injectTranslation();
  private readonly editor = injectDocxEditor();
  private readonly zone = inject(NgZone);
  private readonly injector = inject(Injector);
  private readonly host = inject(ElementRef<HTMLElement>);
  private readonly panel = viewChild<ElementRef<HTMLElement>>('panel');
  private readonly field = viewChild<ElementRef<HTMLInputElement>>('field');
  /** A new value after each engine change, so the availability and staleness reads run again. */
  private readonly revision = injectEditorState((snapshot) => snapshot);
  private releasePin: (() => void) | null = null;

  /** @internal */
  protected readonly availability: Signal<{
    readonly replaceEnabled: boolean;
    readonly removeEnabled: boolean;
    readonly reason: string | null;
  }> = computed<EquationAvailability>(() => {
    this.revision();
    const editor = this.editor();
    const id = this.current()?.activation.equation.id;
    const equations = editor?.surface?.equations;
    if (!equations || id === undefined) return UNAVAILABLE;
    const replace = equations.can(id, 'replace');
    const remove = equations.can(id, 'remove');
    const refusal = !replace.ok ? replace.reason : !remove.ok ? remove.reason : null;
    return {
      replaceEnabled: replace.ok,
      removeEnabled: remove.ok,
      reason: refusal ? localizeDisabledReason(refusal, this.translation.t()) : null,
    };
  });

  /** @internal */
  protected readonly describedBy: Signal<string | null> = computed(() => {
    const ids = [
      this.current()?.error ? this.errorId : null,
      this.availability().reason ? this.reasonId : null,
    ].filter((id) => id !== null);
    return ids.length > 0 ? ids.join(' ') : null;
  });

  constructor() {
    // Register the equation UI with each engine of the root.
    effect((onCleanup) => {
      const editor = this.editor();
      if (!editor) return;
      const off = untracked(() =>
        editor.setEquationChrome({
          onPopover: (activation) => this.zone.run(() => this.open(editor, activation)),
        })
      );
      onCleanup(() => {
        off();
        this.close();
      });
    });
    // A reload of the document or an edit that removes the equation closes the popup.
    effect(() => {
      this.revision();
      const current = this.current();
      const editor = this.editor();
      if (!current || !editor?.surface) return;
      const stale =
        editor.mountGeneration !== current.mountGeneration ||
        !editor.surface.equations.equationById(current.activation.equation.id);
      if (stale) untracked(() => this.close());
    });
    // Escape and a press outside close the open popup.
    const open = computed(() => this.current() !== null);
    effect((onCleanup) => {
      if (!open()) return;
      const doc = hostDocumentOf(this.host.nativeElement);
      const onKeydown = (event: KeyboardEvent): void => {
        if (event.key !== 'Escape') return;
        event.preventDefault();
        this.zone.run(() => this.close(true));
      };
      doc.addEventListener('keydown', onKeydown);
      const stopPress = listenForOutsidePress({
        popup: doc,
        contains: (node) => this.panel()?.nativeElement.contains(node) === true,
        close: () => this.zone.run(() => this.close()),
      });
      onCleanup(() => {
        doc.removeEventListener('keydown', onKeydown);
        stopPress();
      });
    });
    // A new activation places the panel under the equation and selects the draft.
    const activation = computed(() => this.current()?.activation ?? null);
    effect(() => {
      const current = activation();
      if (!current) {
        untracked(() => this.placement.set(null));
        return;
      }
      afterNextRender(
        () => {
          this.place(current);
          const field = this.field()?.nativeElement;
          field?.focus({ preventScroll: true });
          field?.select();
        },
        { injector: this.injector }
      );
    });
  }

  /** @internal */
  protected label(key: string): string {
    const t = this.translation.t();
    return t(key as Parameters<typeof t>[0]);
  }

  /** @internal */
  protected guard(event: MouseEvent): void {
    guardMousedown(event);
  }

  /** @internal */
  protected onInput(event: Event): void {
    const current = this.current();
    if (!current) return;
    this.current.set({ ...current, draft: (event.target as HTMLInputElement).value, error: false });
  }

  /** @internal */
  protected onKeydown(event: KeyboardEvent): void {
    if (event.key !== 'Enter' || event.isComposing) return;
    event.preventDefault();
    this.apply((event.currentTarget as HTMLInputElement).value);
  }

  /**
   * Replace the open equation with `linear`, or with the draft. A refusal keeps the popup open
   * and shows the error.
   *
   * @internal
   */
  protected apply(linear?: string): boolean {
    const current = this.current();
    const equations = this.editor()?.surface?.equations;
    if (!current || !equations || !this.availability().replaceEnabled) return false;
    const applied = equations.applyEquation(
      current.activation.equation.id,
      linear ?? current.draft
    );
    if (applied) this.close(true);
    else this.current.set({ ...current, error: true });
    return applied;
  }

  /** Remove the open equation. @internal */
  protected remove(): boolean {
    const current = this.current();
    const equations = this.editor()?.surface?.equations;
    if (!current || !equations || !this.availability().removeEnabled) return false;
    const removed = equations.removeEquation(current.activation.equation.id);
    if (removed) this.close(true);
    else this.current.set({ ...current, error: true });
    return removed;
  }

  private open(editor: DocxEditorInstance, activation: EquationActivation): void {
    this.releasePin?.();
    const surface = editor.surface;
    if (surface) {
      const pin = surface.retainSelection();
      this.releasePin = () => surface.releaseSelection(pin);
    } else {
      this.releasePin = null;
    }
    this.current.set({
      activation,
      mountGeneration: editor.mountGeneration,
      draft: activation.equation.linear,
      error: false,
    });
  }

  private close(restoreFocus = false): void {
    const editor = untracked(this.editor);
    this.releasePin?.();
    this.releasePin = null;
    this.current.set(null);
    if (restoreFocus && editor) queueMicrotask(() => editor.focus());
  }

  /** Put the panel under the equation, inside its positioned container. */
  private place(activation: EquationActivation): void {
    const panel = this.panel()?.nativeElement;
    const container = panel?.offsetParent as HTMLElement | null | undefined;
    if (!panel || !container) {
      this.placement.set(null);
      return;
    }
    const box = container.getBoundingClientRect();
    const left = activation.rect.left - box.left - container.clientLeft + container.scrollLeft;
    const top = activation.rect.bottom - box.top - container.clientTop + container.scrollTop;
    const maxLeft = Math.max(0, container.scrollWidth - panel.offsetWidth);
    const px = (value: number) => `${Math.round(value * 100) / 100}px`;
    this.placement.set({ left: px(Math.max(0, Math.min(left, maxLeft))), top: px(top) });
  }
}
