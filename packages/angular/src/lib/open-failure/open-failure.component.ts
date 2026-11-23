import { NgTemplateOutlet } from '@angular/common';
import {
  ChangeDetectionStrategy,
  Component,
  Directive,
  ElementRef,
  Injectable,
  Injector,
  TemplateRef,
  afterEveryRender,
  booleanAttribute,
  computed,
  isDevMode,
  contentChild,
  inject,
  input,
  output,
  signal,
  viewChild,
  type InputSignal,
  type InputSignalWithTransform,
  type OutputEmitterRef,
  type Signal,
} from '@angular/core';
import type { DocumentOpenFailure } from '@docx-editor.dev/core/contracts/editor';
import type { TFunction } from '@docx-editor.dev/core/i18n';
import { DocxNativeDialogComponent } from '../dialog/native-dialog.component';
import { injectTranslation } from '../i18n';
import { injectOpenFailure, type OpenFailureState } from './open-failure';

/**
 * What the `docxOpenFailureActions` and `docxOpenFailureContent` templates receive.
 *
 * @public
 */
export interface DocxEditorOpenFailureContext {
  /** The refused open: its stable `code` and its `reason`. */
  readonly failure: DocumentOpenFailure;
  /** The packaged, translated message for the failure. */
  readonly message: string;
  /** Close the dialog. The `dismiss` output emits, as for **Close**. */
  dismiss(): void;
}

/**
 * The template context of the open-failure templates: the members of
 * {@link DocxEditorOpenFailureContext}, and the same object as `$implicit`.
 *
 * @public
 */
export interface DocxOpenFailureTemplateContext extends DocxEditorOpenFailureContext {
  /** The whole context, for `let-context`. */
  readonly $implicit: DocxEditorOpenFailureContext;
}

/**
 * A message for the open-failure dialog: text, a function of the failure, or a template. It
 * renders in a `div`, so block content is valid.
 *
 * @public
 */
export type DocxEditorOpenFailureMessage =
  string | ((failure: DocumentOpenFailure) => string) | TemplateRef<DocxOpenFailureTemplateContext>;

const warnedActions = new Set<'both' | 'disabled'>();

/**
 * Warns once, in development, when a `docxOpenFailureActions` template inside `<docx-editor>`
 * cannot do what it says: it replaces `actions` of the `openFailure` input, and
 * `[openFailure]="false"` renders no dialog for it.
 *
 * @internal
 */
export function warnOpenFailureActions(options: { readonly actions?: unknown } | null): void {
  if (!isDevMode()) return;
  const kind = options === null ? 'disabled' : options.actions ? 'both' : null;
  if (kind === null || warnedActions.has(kind)) return;
  warnedActions.add(kind);
  console.warn(
    kind === 'both'
      ? '[docx-editor] The docxOpenFailureActions template replaces openFailure.actions. ' +
          'Pass only one.'
      : '[docx-editor] The docxOpenFailureActions template is ignored with ' +
          '[openFailure]="false", which renders no dialog.'
  );
}

/** The dismiss of the dialog on screen, for `docxOpenFailureAction`. */
@Injectable()
class OpenFailureDismiss {
  handler: (() => void) | null = null;
}

/**
 * Your own buttons in the open-failure dialog, before **Close**. Put it inside
 * `<docx-editor-open-failure>`.
 *
 * @example
 * ```html
 * <docx-editor-open-failure>
 *   <ng-template docxOpenFailureActions let-failure="failure">
 *     <a docxOpenFailureAction [href]="'/support?code=' + failure.code">Get help</a>
 *   </ng-template>
 * </docx-editor-open-failure>
 * ```
 *
 * @public
 */
@Directive({ selector: 'ng-template[docxOpenFailureActions]' })
export class DocxOpenFailureActionsDirective {
  /** The actions template. */
  readonly template: TemplateRef<DocxOpenFailureTemplateContext> = inject(TemplateRef);

  /** Types the template context. */
  static ngTemplateContextGuard(
    _directive: DocxOpenFailureActionsDirective,
    context: unknown
  ): context is DocxOpenFailureTemplateContext {
    return true;
  }
}

/**
 * Your own dialog content, in place of the packaged header, message, and buttons. Put it
 * inside `<docx-editor-open-failure>`.
 *
 * @public
 */
@Directive({ selector: 'ng-template[docxOpenFailureContent]' })
export class DocxOpenFailureContentDirective {
  /** The content template. */
  readonly template: TemplateRef<DocxOpenFailureTemplateContext> = inject(TemplateRef);

  /** Types the template context. */
  static ngTemplateContextGuard(
    _directive: DocxOpenFailureContentDirective,
    context: unknown
  ): context is DocxOpenFailureTemplateContext {
    return true;
  }
}

/**
 * Styles an element as a button of the open-failure dialog, as the packaged **Close**. Put it
 * on a `button` or on a link in the `docxOpenFailureActions` or `docxOpenFailureContent`
 * template. On a `button` without a `type`, it sets `type="button"`.
 *
 * @example
 * ```html
 * <button docxOpenFailureAction variant="primary" dismiss (click)="report(failure.code)">
 *   Report
 * </button>
 * ```
 *
 * @public
 */
@Directive({
  selector: '[docxOpenFailureAction]',
  host: {
    class: 'docx-dialog__button',
    '[class.docx-dialog__button--primary]': "variant() === 'primary'",
    '(click)': 'onClick($event)',
  },
})
export class DocxOpenFailureActionDirective {
  /** `primary` is filled, `secondary` is outlined. Defaults to `secondary`. */
  readonly variant: InputSignal<'primary' | 'secondary'> = input<'primary' | 'secondary'>(
    'secondary'
  );
  /** Close the dialog after the click, unless a click handler called `preventDefault()`. */
  readonly dismiss: InputSignalWithTransform<boolean, unknown> = input(false, {
    transform: booleanAttribute,
  });

  private readonly owner = inject(OpenFailureDismiss, { optional: true });

  constructor() {
    const element = inject<ElementRef<HTMLElement>>(ElementRef).nativeElement;
    if (element.tagName === 'BUTTON' && !element.hasAttribute('type')) {
      element.setAttribute('type', 'button');
    }
  }

  /** @internal */
  protected onClick(event: MouseEvent): void {
    if (!this.dismiss()) return;
    // After the other click listeners, so that a `preventDefault()` there keeps it open.
    queueMicrotask(() => {
      if (!event.defaultPrevented) this.owner?.handler?.();
    });
  }
}

let nextMessageId = 0;

/**
 * A dialog that explains why a file did not open. It shows nothing until the editor refuses a
 * document, and shows again for each later refusal. `<docx-editor>` renders it. Put it inside
 * a `docxEditorRoot` to compose it yourself.
 *
 * A `docxOpenFailureActions` template adds your own buttons before **Close**. A
 * `docxOpenFailureContent` template replaces the whole content. Both receive `failure`,
 * `message`, and `dismiss`. The packaged message is generic and names no contact. For a toast
 * or a banner in place of a dialog, use `injectOpenFailure`.
 *
 * @example
 * ```html
 * <docx-editor-open-failure (dismiss)="onClosed($event)">
 *   <ng-template docxOpenFailureActions let-failure="failure" let-dismiss="dismiss">
 *     <button docxOpenFailureAction variant="primary" (click)="report(failure.code); dismiss()">
 *       Report
 *     </button>
 *   </ng-template>
 * </docx-editor-open-failure>
 * ```
 *
 * @public
 */
@Component({
  selector: 'docx-editor-open-failure',
  imports: [DocxNativeDialogComponent, DocxOpenFailureActionDirective, NgTemplateOutlet],
  changeDetection: ChangeDetectionStrategy.OnPush,
  providers: [OpenFailureDismiss],
  host: { style: 'display: contents' },
  template: `
    @if (context(); as ctx) {
      <docx-native-dialog
        kind="openFailure"
        role="alertdialog"
        [label]="heading()"
        [className]="className()"
        [styles]="styles()"
        [describedBy]="contentTemplate() ? undefined : messageId"
        [dismissOutside]="false"
        (dismiss)="ctx.dismiss()"
      >
        @if (contentTemplate(); as content) {
          <ng-container
            [ngTemplateOutlet]="content"
            [ngTemplateOutletContext]="templateContext()"
            [ngTemplateOutletInjector]="injector"
          />
        } @else {
          <header class="docx-dialog__header">
            <h2 class="docx-dialog__title">{{ heading() }}</h2>
          </header>
          <div class="docx-dialog__body">
            <div [id]="messageId" class="docx-dialog__message">
              @if (messageTemplate(); as template) {
                <ng-container
                  [ngTemplateOutlet]="template"
                  [ngTemplateOutletContext]="templateContext()"
                  [ngTemplateOutletInjector]="injector"
                />
              } @else {
                {{ messageText() }}
              }
            </div>
            @if (showCode()) {
              <p class="docx-dialog__code">{{ codeText() }}</p>
            }
          </div>
          @if (actionsTemplate() || showClose()) {
            <footer #footer class="docx-dialog__footer" [hidden]="!hasExtra() && !showClose()">
              @if (actionsTemplate(); as actions) {
                <ng-container
                  [ngTemplateOutlet]="actions"
                  [ngTemplateOutletContext]="templateContext()"
                  [ngTemplateOutletInjector]="injector"
                />
              }
              @if (showClose()) {
                <!-- Filled while it is the only button; outlined beside the host's own, so the
                     host's action reads as the main one. -->
                <button
                  docxOpenFailureAction
                  data-docx-open-failure-close=""
                  dismiss
                  [variant]="hasExtra() ? 'secondary' : 'primary'"
                >
                  {{ closeLabel() ?? label()('common.close') }}
                </button>
              }
            </footer>
          }
        }
      </docx-native-dialog>
    }
  `,
})
export class DocxEditorOpenFailureComponent {
  /**
   * The dialog title. Defaults to the translated `openFailure.title`. It also names the dialog
   * for screen readers, also when your own content replaces the packaged one.
   */
  readonly title: InputSignal<string | undefined> = input<string | undefined>(undefined);
  /** Your own message in place of the packaged one. */
  readonly message: InputSignal<DocxEditorOpenFailureMessage | undefined> = input<
    DocxEditorOpenFailureMessage | undefined
  >(undefined);
  /** Show the stable error code below the message. Defaults to `true`. */
  readonly showCode: InputSignalWithTransform<boolean, unknown> = input(true, {
    transform: booleanAttribute,
  });
  /** The label of the **Close** button. Defaults to the translated `common.close`. */
  readonly closeLabel: InputSignal<string | undefined> = input<string | undefined>(undefined);
  /**
   * Show the packaged **Close** button. Defaults to `true`. Turn it off only when your actions
   * give a way out. Escape still closes the dialog.
   */
  readonly showClose: InputSignalWithTransform<boolean, unknown> = input(true, {
    transform: booleanAttribute,
  });
  /** Your own buttons before **Close**. A `docxOpenFailureActions` template wins. */
  readonly actions: InputSignal<TemplateRef<DocxOpenFailureTemplateContext> | undefined> = input<
    TemplateRef<DocxOpenFailureTemplateContext> | undefined
  >(undefined);
  /** Your own dialog content. A `docxOpenFailureContent` template wins. */
  readonly content: InputSignal<TemplateRef<DocxOpenFailureTemplateContext> | undefined> = input<
    TemplateRef<DocxOpenFailureTemplateContext> | undefined
  >(undefined);
  /** Classes for the dialog element, after the packaged `docx-dialog` class. */
  readonly className: InputSignal<string | undefined> = input<string | undefined>(undefined);
  /** Inline styles for the dialog element. */
  readonly styles: InputSignal<Readonly<Record<string, string>> | undefined> = input<
    Readonly<Record<string, string>> | undefined
  >(undefined);
  /** Your own labels. Defaults to the active translations. */
  readonly t: InputSignal<TFunction | undefined> = input<TFunction | undefined>(undefined);

  /** Emits the refused open when the user closes the dialog, by any route. */
  readonly dismiss: OutputEmitterRef<DocumentOpenFailure> = output<DocumentOpenFailure>();

  /** @internal */
  protected readonly messageId: string = `docx-open-failure-${nextMessageId++}-message`;
  /** @internal */
  protected readonly injector: Injector = inject(Injector);

  private readonly ambient: Signal<TFunction> = injectTranslation().t;
  private readonly state: OpenFailureState = injectOpenFailure({ t: this.t });
  private readonly actionsChild = contentChild(DocxOpenFailureActionsDirective);
  private readonly contentChildTemplate = contentChild(DocxOpenFailureContentDirective);
  private readonly footer = viewChild<ElementRef<HTMLElement>>('footer');
  private readonly extra = signal(false);

  /** @internal */
  protected readonly context: Signal<DocxEditorOpenFailureContext | null> = computed(() => {
    const failure = this.state.failure();
    const message = this.state.message();
    if (!failure || message === null) return null;
    return {
      failure,
      message,
      dismiss: () => {
        this.state.dismiss(failure);
        this.dismiss.emit(failure);
      },
    };
  });

  /** @internal */
  protected readonly templateContext: Signal<DocxOpenFailureTemplateContext | null> = computed(
    () => {
      const ctx = this.context();
      return ctx ? { ...ctx, $implicit: ctx } : null;
    }
  );

  /** @internal */
  protected readonly label: Signal<TFunction> = computed(() => this.t() ?? this.ambient());

  /** @internal */
  protected readonly heading: Signal<string> = computed(
    () => this.title() ?? this.label()('openFailure.title')
  );

  /** @internal */
  protected readonly contentTemplate: Signal<
    TemplateRef<DocxOpenFailureTemplateContext> | undefined
  > = computed(() => this.contentChildTemplate()?.template ?? this.content());

  /** @internal */
  protected readonly actionsTemplate: Signal<
    TemplateRef<DocxOpenFailureTemplateContext> | undefined
  > = computed(() => this.actionsChild()?.template ?? this.actions());

  /** @internal */
  protected readonly messageTemplate: Signal<
    TemplateRef<DocxOpenFailureTemplateContext> | undefined
  > = computed(() => {
    const message = this.message();
    return message instanceof TemplateRef ? message : undefined;
  });

  /** @internal */
  protected readonly messageText: Signal<string> = computed(() => {
    const ctx = this.context();
    const message = this.message();
    if (!ctx) return '';
    if (typeof message === 'function') return message(ctx.failure);
    return typeof message === 'string' ? message : ctx.message;
  });

  /** @internal */
  protected readonly codeText: Signal<string> = computed(() => {
    const code = this.context()?.failure.code ?? '';
    // Interpolated here too: a host translator that ignores the parameters must not show a
    // literal placeholder.
    return this.label()('openFailure.code', { code }).replace('{code}', code);
  });

  /**
   * True when the actions template rendered something.
   *
   * @internal
   */
  protected readonly hasExtra: Signal<boolean> = this.extra.asReadonly();

  constructor() {
    inject(OpenFailureDismiss, { self: true }).handler = () => this.context()?.dismiss();
    afterEveryRender(() => {
      const footer = this.footer()?.nativeElement;
      const extra =
        footer !== undefined &&
        [...footer.childNodes].some((node) =>
          node.nodeType === 1
            ? !(node as Element).hasAttribute('data-docx-open-failure-close')
            : node.nodeType === 3 && (node.textContent ?? '').trim() !== ''
        );
      if (extra !== this.extra()) this.extra.set(extra);
    });
  }
}
