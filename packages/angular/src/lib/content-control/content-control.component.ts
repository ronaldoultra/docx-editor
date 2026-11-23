import { NgTemplateOutlet } from '@angular/common';
import {
  ChangeDetectionStrategy,
  Component,
  Directive,
  ElementRef,
  TemplateRef,
  booleanAttribute,
  computed,
  contentChildren,
  effect,
  inject,
  input,
  untracked,
  viewChild,
  type Signal,
} from '@angular/core';
import { hostDocumentOf, listenForOutsidePress } from '@docx-editor.dev/core/editor';
import type { TFunction, TranslationKey } from '@docx-editor.dev/core/i18n';
import { injectTranslation } from '../i18n';
import { DocxPartRegistry, DocxPartSlotDirective } from '../parts/part-slot';
import {
  injectContentControl,
  type ContentControlChrome,
  type ContentControlInspectorState,
} from './content-control-state';

/** The names of the parts of `<docx-editor-content-control>`. @public */
export type ContentControlPartName = 'header' | 'fields' | 'remove';

const CLOSE_ICON =
  'm256-200-56-56 224-224-224-224 56-56 224 224 224-224 56 56-224 224 224 224-56 56-224-224-224 224Z';
const REMOVE_ICON =
  'M280-120q-33 0-56.5-23.5T200-200v-520h-40v-80h200v-40h240v40h200v80h-40v520q0 33-23.5 56.5T680-120H280Zm400-600H280v520h400v-520ZM360-280h80v-360h-80v360Zm160 0h80v-360h-80v360ZM280-720v520-520Z';

/** Keep the caret: a mousedown that reaches the pages moves it. Form fields keep theirs. */
function guardMousedown(event: MouseEvent): void {
  const tag = (event.target as HTMLElement | null)?.tagName;
  if (tag === 'INPUT' || tag === 'SELECT' || tag === 'TEXTAREA') return;
  event.preventDefault();
}

function typeLabelKey(type: ContentControlInspectorState['controlType']): TranslationKey {
  switch (type) {
    case 'plainText':
    case 'checkbox':
    case 'dropdown':
    case 'comboBox':
    case 'date':
    case 'picture':
    case 'buildingBlockGallery':
    case 'repeatingSection':
      return `contentControl.types.${type}`;
    default:
      return 'contentControl.types.richText';
  }
}

function lockLabelKey(control: ContentControlInspectorState): TranslationKey {
  if (control.effectiveLock === 'sdtContentLocked') return 'contentControl.lock.sdtContentLocked';
  if (control.effectiveLock === 'contentLocked' || control.locked) {
    return 'contentControl.lock.contentLocked';
  }
  if (control.effectiveLock === 'sdtLocked' || control.removalLocked) {
    return 'contentControl.lock.sdtLocked';
  }
  return 'contentControl.lock.unlocked';
}

/**
 * Replace or restyle one part of `<docx-editor-content-control>`. The part names are `header`,
 * `fields`, and `remove`. The template replaces the content of the part's element: the title
 * of the header, the rows of the fields, or the icon of Remove. With `asChild`, the template
 * replaces the element: put `docxContentControlClose` or `docxContentControlRemove` on your
 * element to wire it.
 *
 * @example
 * ```html
 * <docx-editor-content-control>
 *   <ng-template docxContentControlPart="header">Field</ng-template>
 * </docx-editor-content-control>
 * ```
 *
 * @public
 */
@Directive({ selector: 'ng-template[docxContentControlPart]' })
export class DocxContentControlPartDirective {
  /** The name of the part. */
  readonly docxContentControlPart = input.required<ContentControlPartName>();
  /** Classes to add to the part's element. */
  readonly className = input<string | undefined>(undefined);
  /** Inline styles to add to the part's element. */
  readonly styles = input<Readonly<Record<string, string>> | undefined>(undefined);
  /** Attributes for the part's element. The part's own wiring wins a collision. */
  readonly attributes = input<Readonly<Record<string, string>> | undefined>(undefined);
  /** Remove the part. */
  readonly hidden = input(false, { transform: booleanAttribute });
  /** Render the template in the place of the part's element. */
  readonly asChild = input(false, { transform: booleanAttribute });
  /** Keep the packaged content and apply only the presentation inputs. */
  readonly keepContent = input(false, { transform: booleanAttribute });

  /** The template. */
  readonly template: TemplateRef<unknown> = inject(TemplateRef);
}

/** Wire an element as the action that closes the inspector. @public */
@Directive({
  selector: '[docxContentControlClose]',
  host: {
    'data-testid': 'content-control-inspector-close',
    '[attr.aria-label]': 'text()',
    '[attr.title]': 'text()',
    '(mousedown)': 'guard($event)',
    '(click)': 'chrome.closeInspector()',
  },
})
export class DocxContentControlCloseDirective {
  /** @internal */
  protected readonly chrome: ContentControlChrome = injectContentControl();
  private readonly translation = injectTranslation();
  /** @internal */
  protected readonly text: Signal<string> = computed(() => this.translation.t()('common.close'));
  /** @internal */
  protected guard(event: MouseEvent): void {
    guardMousedown(event);
  }
}

/**
 * Wire an element as the action that removes the control at the caret and keeps its content.
 * The inspector closes after a removal.
 *
 * @public
 */
@Directive({
  selector: '[docxContentControlRemove]',
  host: {
    'data-testid': 'content-control-inspector-remove',
    'data-slot': 'contentControl.remove',
    '[attr.disabled]': 'chrome.canRemove() ? null : ""',
    '[attr.data-disabled]': 'chrome.canRemove() ? null : ""',
    '[attr.aria-label]': 'text()',
    '[attr.title]': 'chrome.removeDisabledReason() ?? text()',
    '(mousedown)': 'guard($event)',
    '(click)': 'press()',
  },
})
export class DocxContentControlRemoveDirective {
  /** @internal */
  protected readonly chrome: ContentControlChrome = injectContentControl();
  private readonly translation = injectTranslation();
  /** @internal */
  protected readonly text: Signal<string> = computed(() =>
    this.translation.t()('contentControl.remove')
  );
  /** @internal */
  protected guard(event: MouseEvent): void {
    guardMousedown(event);
  }
  /** @internal */
  protected press(): void {
    if (this.chrome.remove().ok) this.chrome.closeInspector();
  }
}

let nextId = 0;

/**
 * The content control inspector: a panel with the alias, tag, type, lock, placeholder, and
 * binding of the control at the caret, and a Remove action. The `contentControl.inspector`
 * toolbar button opens it. Escape and a press outside close it, and it closes when the caret
 * leaves the control.
 *
 * `<docx-editor>` renders it as the `contentControl` popup. Replace or restyle a part with
 * `docxContentControlPart` templates; other content renders after the parts. With
 * `[preset]="false"`, only your content renders.
 *
 * @example
 * ```html
 * <docx-editor-content-control className="brand-inspector" />
 * ```
 *
 * @public
 */
@Component({
  selector: 'docx-editor-content-control',
  imports: [
    NgTemplateOutlet,
    DocxPartSlotDirective,
    DocxContentControlCloseDirective,
    DocxContentControlRemoveDirective,
  ],
  providers: [DocxPartRegistry],
  changeDetection: ChangeDetectionStrategy.OnPush,
  host: { style: 'display: contents' },
  template: `
    <ng-template #projected><ng-content /></ng-template>
    @if (!hidden() && chrome.inspectorOpen()) {
      @if (chrome.control(); as control) {
        <div
          #panel
          role="dialog"
          aria-modal="false"
          [attr.aria-labelledby]="titleId"
          data-testid="content-control-inspector"
          [attr.data-control-id]="control.id"
          [attr.data-control-type]="control.controlType"
          [attr.data-locked]="control.locked ? '' : null"
          [attr.data-bound]="control.bound ? '' : null"
          [attr.data-placeholder]="control.placeholder ? '' : null"
          class="docx-content-control-inspector"
          [class]="className() ?? ''"
          style="position: absolute; z-index: 20; min-width: 240px; max-width: 320px; top: 12px; right: 12px; padding: 12px; border-radius: 8px; border: 1px solid var(--doc-border); background-color: var(--doc-surface); box-shadow: 0 4px 16px var(--doc-shadow); color: var(--doc-text); font-size: 13px; display: flex; flex-direction: column; gap: 10px"
          (mousedown)="onPanelMousedown($event)"
        >
          <span [id]="titleId" class="docx-editor-sr-only">{{
            t()('contentControl.inspectorPanel.title')
          }}</span>
          @if (preset()) {
            <div
              *docxPartSlot="'header'; let content"
              data-testid="content-control-inspector-header"
              style="display: flex; align-items: center; justify-content: space-between; gap: 8px; font-weight: 600"
            >
              <span
                ><ng-container [ngTemplateOutlet]="content" />{{
                  content ? '' : t()('contentControl.inspectorPanel.title')
                }}</span
              >
              <button
                type="button"
                docxContentControlClose
                style="display: inline-flex; align-items: center; padding: 4px; border: none; border-radius: 4px; background: transparent; color: var(--doc-text); font: inherit; cursor: pointer"
              >
                <svg
                  viewBox="0 -960 960 960"
                  width="16"
                  height="16"
                  aria-hidden="true"
                  focusable="false"
                >
                  <path [attr.d]="closeIcon" fill="currentColor" />
                </svg>
              </button>
            </div>
            <div
              *docxPartSlot="'fields'; let content"
              data-testid="content-control-inspector-fields"
              style="display: flex; flex-direction: column; gap: 8px"
            >
              @if (content) {
                <ng-container [ngTemplateOutlet]="content" />
              } @else {
                @for (field of fields(); track field.testId) {
                  <div
                    [attr.data-testid]="field.testId"
                    style="display: flex; justify-content: space-between; gap: 12px; align-items: baseline"
                  >
                    <span style="color: var(--doc-text-muted); flex-shrink: 0">{{
                      field.label
                    }}</span>
                    <span style="text-align: right; word-break: break-word">{{ field.value }}</span>
                  </div>
                }
                @if (control.bound) {
                  <p
                    data-testid="content-control-inspector-bound-note"
                    style="margin: 0; color: var(--doc-text-muted); font-size: 12px"
                  >
                    {{ t()('contentControl.inspectorPanel.boundNote') }}
                  </p>
                }
                @if (control.locked) {
                  <p
                    data-testid="content-control-inspector-locked-note"
                    style="margin: 0; color: var(--doc-text-muted); font-size: 12px"
                    aria-live="polite"
                  >
                    {{ t()('contentControl.inspectorPanel.lockedNote') }}
                  </p>
                }
              }
            </div>
            <div style="display: flex; gap: 8px; margin-top: 4px">
              <button
                *docxPartSlot="'remove'; let content"
                type="button"
                class="docx-content-control-inspector__remove"
                docxContentControlRemove
                style="display: inline-flex; align-items: center; gap: 6px; padding: 4px 10px; border-radius: 4px; border: 1px solid var(--doc-border); background-color: var(--doc-bg); color: var(--doc-text); font: inherit; cursor: pointer"
              >
                @if (content) {
                  <ng-container [ngTemplateOutlet]="content" />
                } @else {
                  <svg
                    viewBox="0 -960 960 960"
                    width="16"
                    height="16"
                    aria-hidden="true"
                    focusable="false"
                  >
                    <path [attr.d]="removeIcon" fill="currentColor" />
                  </svg>
                }
                <span>{{ t()('contentControl.remove') }}</span>
              </button>
            </div>
          }
          <ng-container [ngTemplateOutlet]="projected" />
        </div>
      }
    }
  `,
})
export class DocxEditorContentControlComponent {
  /** Classes to add to the panel element. */
  readonly className = input<string | undefined>(undefined);
  /** Remove the panel. */
  readonly hidden = input(false, { transform: booleanAttribute });
  /** Render the packaged parts. `false` renders only your content inside the panel. */
  readonly preset = input(true, { transform: booleanAttribute });

  /** The content control chrome of the root. */
  readonly chrome: ContentControlChrome = injectContentControl();

  /** @internal */
  protected readonly titleId: string = `docx-content-control-${++nextId}-title`;
  /** @internal */
  protected readonly closeIcon: string = CLOSE_ICON;
  /** @internal */
  protected readonly removeIcon: string = REMOVE_ICON;
  private readonly translation = injectTranslation();
  /** @internal */
  protected readonly t: Signal<TFunction> = this.translation.t;
  /** The labeled rows of the control at the caret. @internal */
  protected readonly fields: Signal<
    readonly { readonly testId: string; readonly label: string; readonly value: string }[]
  > = computed(() => {
    const control = this.chrome.control();
    if (!control) return [];
    const t = this.t();
    const empty = t('contentControl.inspectorPanel.empty');
    const yes = t('contentControl.inspectorPanel.yes');
    const no = t('contentControl.inspectorPanel.no');
    return [
      { testId: 'alias', label: 'alias', value: control.alias ?? empty },
      { testId: 'tag', label: 'tag', value: control.tag ?? empty },
      { testId: 'type', label: 'type', value: t(typeLabelKey(control.controlType)) },
      { testId: 'lock', label: 'lock', value: t(lockLabelKey(control)) },
      { testId: 'placeholder', label: 'placeholder', value: control.placeholder ? yes : no },
      { testId: 'bound', label: 'bound', value: control.bound ? yes : no },
    ].map((field) => ({
      testId: `content-control-inspector-${field.testId}`,
      label: t(`contentControl.inspectorPanel.${field.label}` as TranslationKey),
      value: field.value,
    }));
  });

  private readonly panel = viewChild<ElementRef<HTMLElement>>('panel');
  private readonly parts = contentChildren(DocxContentControlPartDirective);

  constructor() {
    inject(DocxPartRegistry, { self: true }).connectParts(this.parts, (part) =>
      part.docxContentControlPart()
    );
    effect((onCleanup) => {
      if (!this.chrome.inspectorOpen()) return;
      const doc = hostDocumentOf(untracked(this.panel)?.nativeElement ?? null);
      const onKeyDown = (event: KeyboardEvent): void => {
        if (event.key !== 'Escape') return;
        event.preventDefault();
        this.chrome.closeInspector();
      };
      doc.addEventListener('keydown', onKeyDown);
      // The panel can render after this effect runs, so membership reads it at press time.
      const stopPress = listenForOutsidePress({
        popup: doc,
        contains: (node) => this.panel()?.nativeElement.contains(node) === true,
        close: () => this.chrome.closeInspector(),
      });
      onCleanup(() => {
        doc.removeEventListener('keydown', onKeyDown);
        stopPress();
      });
    });
    effect(() => {
      if (this.chrome.inspectorOpen() && !this.chrome.control()) {
        untracked(() => this.chrome.closeInspector());
      }
    });
  }

  /** @internal */
  protected onPanelMousedown(event: MouseEvent): void {
    guardMousedown(event);
    event.stopPropagation();
  }
}
