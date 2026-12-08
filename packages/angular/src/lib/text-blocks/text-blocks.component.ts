import {
  CdkDrag,
  CdkDragPreview,
  CdkDropList,
  type CdkDragEnd,
  type CdkDragMove,
} from '@angular/cdk/drag-drop';
import { NgTemplateOutlet } from '@angular/common';
import {
  ChangeDetectionStrategy,
  Component,
  DestroyRef,
  Directive,
  ElementRef,
  NgZone,
  TemplateRef,
  booleanAttribute,
  computed,
  contentChild,
  effect,
  inject,
  input,
  linkedSignal,
  numberAttribute,
  output,
  signal,
  untracked,
  type Signal,
} from '@angular/core';
import { hostWindowOf, type DocxEditorInstance } from '@docx-editor.dev/core/editor';
import { injectScopeClassName } from '../color-mode';
import { injectDocxEditor } from '../context';
import { injectEditorHostDocument, injectEditorState } from '../editor-state';
import { injectChromeDir, type DocxEditorDirection } from '../i18n';
import { CLOSE_PATH, SEARCH_PATH } from '../navigation/navigation-icons';
import { publishViewportSize } from '../navigation/navigation-keys';
import { injectNavigationLayout } from '../navigation/navigation-layout';
import type { DocxEditorTranslate } from '../root.directive';
import {
  DEFAULT_SNAP_OPTIONS,
  snapOption,
  type DocxEditorResolvedSnapOptions,
  type DocxEditorSnapOptions,
} from '../snap/snap-options';
import { planBoxDrop } from '../snap/box-drop-plan';
import { injectSnapState } from '../snap/snap-state';
import { injectFormControlLabel } from '../text-form-field/form-control-label';
import { DocxChromeIconComponent } from '../toolbar/chrome-icon.component';
import type { DocxTextBlockBoxStyle } from './text-block-box-style';
import { DocxTextBlockBoxStyleControlsComponent } from './text-block-box-style-controls.component';
import { DocxTextBlockCreateFormComponent } from './text-block-create-form.component';
import { DocxEditorTextBlockDropOverlayComponent } from './text-block-drop-overlay.component';
import {
  evaluateTextBlockDropTarget,
  insertDocxTextBlock,
  insertDocxTextBlockAtPoint,
  textBlockHasContent,
  type DocxTextBlock,
  type DocxTextBlockDropTarget,
  type DocxTextBlockInsertEvent,
  type DocxTextBlockInsertMode,
} from './text-block-insert';
import { TEXT_BLOCKS_STYLES } from './text-blocks.styles';

/** The default width of the text-blocks panel, in px. @public */
export const TEXT_BLOCKS_PANE_WIDTH = 300;

/** Three lines with a short last line: the pane icon. */
const TEXT_BLOCKS_PATH = 'M120-240v-80h480v80H120Zm0-200v-80h720v80H120Zm0-200v-80h720v80H120Z';

/**
 * Options for the text-blocks pane in `<docx-editor>`, mirroring `DocxEditorNavigationOptions`.
 * @public
 */
export interface DocxEditorTextBlocksOptions {
  /** The host-supplied cards to display in the pane. */
  readonly blocks: readonly DocxTextBlock[];
  /** Custom pane title. Defaults to translated `textBlocks.title`. */
  readonly title?: string;
  /** Custom label translator. Falls back to the root translator and active catalog. */
  readonly t?: DocxEditorTranslate;
  /** Show the toggle button when closed. Defaults to `true`. */
  readonly toggle?: boolean;
  /** Show the search/filter input above the cards. Defaults to `true`. */
  readonly searchable?: boolean;
  /** Which edge of the viewport the pane docks to. Defaults to `'end'`. */
  readonly side?: 'start' | 'end';
  /** Width of the pane in px. Defaults to `300`. */
  readonly paneWidth?: number;
  /** Initial open state for an uncontrolled pane. Defaults to `false`. */
  readonly defaultOpen?: boolean;
  /** Controlled open state. */
  readonly open?: boolean;
  /** Receives `true` when the pane asks to open and `false` when it asks to close. */
  readonly onOpenChange?: (open: boolean) => void;
  /** Receives each completed or refused card insertion. */
  readonly onInsert?: (event: DocxTextBlockInsertEvent) => void;
  /** Show the switch between plain text and text box insertion. Defaults to `true`. */
  readonly insertModeToggle?: boolean;
  /** Initial insertion mode of an uncontrolled pane. Defaults to `'text'`. */
  readonly defaultInsertMode?: DocxTextBlockInsertMode;
  /** Controlled insertion mode. */
  readonly insertMode?: DocxTextBlockInsertMode;
  /** Receives the mode that the user picks in the pane switch. */
  readonly onInsertModeChange?: (mode: DocxTextBlockInsertMode) => void;
  /**
   * Default fill and outline of the text box that `'textbox'` mode inserts. The `boxStyle` of a
   * block is over it, field by field.
   */
  readonly textBoxStyle?: DocxTextBlockBoxStyle;
  /** Show the fill and outline controls in text box mode. Defaults to `false`. */
  readonly textBoxStyleControls?: boolean;
  /**
   * Snapping of a drop in `'textbox'` mode. No value uses the `snap` input of the editor.
   * `false` turns it off, and an object sets the fields that it has over the defaults.
   */
  readonly snap?: boolean | DocxEditorSnapOptions;
  /** Receives the pane default style that the user sets with the controls. */
  readonly onTextBoxStyleChange?: (style: DocxTextBlockBoxStyle) => void;
  /**
   * Show the form that creates a block from a typed text or from the selection. Defaults to
   * `false`. The pane keeps each new block and shows it after `blocks`.
   */
  readonly creatable?: boolean;
  /** Receives each block that the user creates in the pane, for the host to store. */
  readonly onBlockCreate?: (block: DocxTextBlock) => void;
}

/**
 * The `textBlocks` input of `<docx-editor>`: an array shows the pane with its defaults, an
 * object sets every option, and `false`, `null`, or `undefined` removes the pane.
 * @internal
 */
export function textBlocksOption(
  value: readonly DocxTextBlock[] | DocxEditorTextBlocksOptions | false | null | undefined
): DocxEditorTextBlocksOptions | null {
  if (!value) return null;
  return Array.isArray(value)
    ? { blocks: value as readonly DocxTextBlock[] }
    : (value as DocxEditorTextBlocksOptions);
}

/** The template context of a custom card. @public */
export interface DocxTextBlockCardContext {
  /** The block of this card. */
  readonly $implicit: DocxTextBlock;
  /** The same block, for `let-block="block"`. */
  readonly block: DocxTextBlock;
}

/**
 * A custom card template for `<docx-editor-text-blocks>`. The pane keeps drag-and-drop,
 * click and keyboard insertion, and the invalid-target feedback around it.
 *
 * @example
 * ```html
 * <docx-editor-text-blocks [blocks]="blocks">
 *   <ng-template docxTextBlockCard let-block>
 *     <strong>{{ block.name }}</strong>
 *   </ng-template>
 * </docx-editor-text-blocks>
 * ```
 *
 * @public
 */
@Directive({ selector: 'ng-template[docxTextBlockCard]' })
export class DocxTextBlockCardDirective {
  /** The card template. */
  readonly template: TemplateRef<DocxTextBlockCardContext> = inject(TemplateRef);

  /** Type the template context for strict templates. */
  static ngTemplateContextGuard(
    _directive: DocxTextBlockCardDirective,
    context: unknown
  ): context is DocxTextBlockCardContext {
    return true;
  }
}

function matches(block: DocxTextBlock, query: string): boolean {
  if (!query) return true;
  return [block.name, block.description, block.category, block.text].some(
    (field) => field !== undefined && field.toLocaleLowerCase().includes(query)
  );
}

function sameTarget(a: DocxTextBlockDropTarget | null, b: DocxTextBlockDropTarget | null): boolean {
  if (a === null || b === null) return a === b;
  if (a.valid || b.valid) return a.valid === b.valid;
  const ra = a.invalidRect;
  const rb = b.invalidRect;
  return (
    a.reason === b.reason &&
    ra?.left === rb?.left &&
    ra?.top === rb?.top &&
    ra?.width === rb?.width &&
    ra?.height === rb?.height
  );
}

/**
 * The text-blocks pane: host-supplied cards that the user drags onto a page, or clicks to
 * insert at the caret. Put it in the viewport, beside `<docx-editor-content>`. It docks to the
 * inline-end edge by default and covers the pages while it is open.
 *
 * While a card is dragged, the pane checks the target under the pointer without moving the
 * caret. An invalid target shows its reason on the drag preview and an outline over the
 * refused region. A drop on an invalid target changes nothing.
 *
 * The pane keeps its own open state. Bind `[(open)]` to control it.
 *
 * @example
 * ```html
 * <docx-editor-viewport>
 *   <docx-editor-content />
 *   <docx-editor-text-blocks [blocks]="blocks" [(open)]="open" (insert)="onInsert($event)" />
 * </docx-editor-viewport>
 * ```
 *
 * @public
 */
@Component({
  selector: 'docx-editor-text-blocks',
  changeDetection: ChangeDetectionStrategy.OnPush,
  imports: [
    CdkDrag,
    CdkDragPreview,
    CdkDropList,
    DocxChromeIconComponent,
    DocxEditorTextBlockDropOverlayComponent,
    DocxTextBlockBoxStyleControlsComponent,
    DocxTextBlockCreateFormComponent,
    NgTemplateOutlet,
  ],
  styles: TEXT_BLOCKS_STYLES,
  host: {
    class: 'docx-text-blocks',
    'data-testid': 'docx-text-blocks',
    '[class.docx-editor]': "scope() !== ''",
    '[class.dark]': "scope().includes('dark')",
    '[attr.dir]': 'chromeDir() ?? null',
    '[attr.data-side]': 'side()',
    '[attr.data-open]': "isOpen() ? 'true' : 'false'",
    '[style.--docx-text-blocks-width]': "width() + 'px'",
  },
  template: `
    @if (toggle() && !isOpen()) {
      <button
        type="button"
        class="docx-pane-toggle docx-text-blocks__toggle"
        data-docx-text-blocks-toggle
        aria-expanded="false"
        [attr.aria-label]="label()('textBlocks.openPane')"
        [attr.title]="label()('textBlocks.openPane')"
        (mousedown)="$event.preventDefault()"
        (click)="setOpen(true)"
      >
        <svg [docxChromeIcon]="paneIcon" width="20" height="20"></svg>
      </button>
    }
    <aside
      class="docx-text-blocks__panel"
      role="region"
      [attr.aria-label]="label()('textBlocks.ariaLabel')"
      [attr.inert]="isOpen() ? null : ''"
    >
      <div class="docx-text-blocks__header">
        <span class="docx-text-blocks__title" [textContent]="heading()"></span>
        <button
          type="button"
          class="docx-text-blocks__icon-button"
          data-docx-text-blocks-close
          [attr.aria-label]="label()('textBlocks.closePane')"
          [attr.title]="label()('textBlocks.closePane')"
          (mousedown)="$event.preventDefault()"
          (click)="setOpen(false)"
        >
          <svg [docxChromeIcon]="closeIcon"></svg>
        </button>
      </div>
      @if (searchable()) {
        <label class="docx-text-blocks__search">
          <svg [docxChromeIcon]="searchIcon"></svg>
          <input
            type="search"
            data-docx-text-blocks-filter
            [attr.placeholder]="label()('textBlocks.filterPlaceholder')"
            [attr.aria-label]="label()('textBlocks.filterPlaceholder')"
            [value]="query()"
            (input)="query.set($any($event.target).value)"
          />
        </label>
      }
      @if (insertModeToggle()) {
        <div
          class="docx-text-blocks__mode"
          role="radiogroup"
          [attr.aria-label]="label()('textBlocks.insertMode.label')"
        >
          @for (option of insertModes; track option) {
            <button
              type="button"
              role="radio"
              class="docx-text-blocks__mode-option"
              [attr.data-docx-text-blocks-mode]="option"
              [attr.aria-checked]="activeInsertMode() === option"
              [textContent]="label()('textBlocks.insertMode.' + option)"
              (mousedown)="$event.preventDefault()"
              (click)="setInsertMode(option)"
            ></button>
          }
        </div>
      }
      @if (textBoxStyleControls() && activeInsertMode() === 'textbox') {
        <docx-editor-text-block-box-style-controls
          [value]="activeTextBoxStyle()"
          [label]="label()"
          (valueChange)="setTextBoxStyle($event)"
        />
      }
      <p class="docx-text-blocks__hint" [textContent]="label()('textBlocks.insertHint')"></p>
      <div
        class="docx-text-blocks__list"
        cdkDropList
        cdkDropListSortingDisabled
        [cdkDropListData]="visible()"
      >
        @for (block of visible(); track block.id) {
          <button
            type="button"
            class="docx-text-blocks__card"
            data-docx-text-block-card
            [attr.data-block-id]="block.id"
            [attr.aria-disabled]="canInsert() ? null : 'true'"
            cdkDrag
            cdkDragPreviewContainer="parent"
            [cdkDragData]="block"
            [cdkDragDisabled]="!canInsert()"
            (cdkDragStarted)="onDragStarted()"
            (cdkDragMoved)="onDragMoved($event)"
            (cdkDragEnded)="onDragEnded($event, block)"
            (mousedown)="$event.preventDefault()"
            (click)="onCardClick(block)"
          >
            @if (cardTemplate(); as custom) {
              <ng-container
                [ngTemplateOutlet]="custom.template"
                [ngTemplateOutletContext]="{ $implicit: block, block: block }"
              />
            } @else {
              <span class="docx-text-blocks__card-name" [textContent]="block.name"></span>
              <span class="docx-text-blocks__card-summary" [textContent]="summary(block)"></span>
              @if (block.category) {
                <span class="docx-text-blocks__card-category" [textContent]="block.category"></span>
              }
            }
            <div
              *cdkDragPreview
              class="docx-text-blocks__preview"
              data-docx-text-block-preview
              [attr.data-invalid]="invalidReason() ? '' : null"
            >
              <span class="docx-text-blocks__card-name" [textContent]="block.name"></span>
              @if (invalidReason(); as reason) {
                <span
                  class="docx-text-blocks__preview-reason"
                  [textContent]="label()('textBlocks.dropErrors.' + reason)"
                ></span>
              }
            </div>
          </button>
        } @empty {
          <p
            class="docx-text-blocks__empty"
            data-docx-text-blocks-empty
            [textContent]="emptyText()"
          ></p>
        }
      </div>
      @if (creatable()) {
        <docx-editor-text-block-create-form [label]="label()" (create)="addCreated($event)" />
      }
    </aside>
    <docx-editor-text-block-drop-overlay
      [target]="dropTarget()"
      [point]="dragPoint()"
      [t]="label()"
    />
  `,
})
export class DocxEditorTextBlocksComponent {
  /** The host-supplied cards. */
  readonly blocks = input<readonly DocxTextBlock[]>([]);
  /** Custom pane title. Defaults to the translated `textBlocks.title`. */
  readonly title = input<string | undefined>(undefined);
  /** Custom label translator. Falls back to the root translator and active catalog. */
  readonly t = input<DocxEditorTranslate | undefined>(undefined);
  /** Show the toggle button while the pane is closed. Defaults to `true`. */
  readonly toggle = input(true, { transform: booleanAttribute });
  /** Show the filter input above the cards. Defaults to `true`. */
  readonly searchable = input(true, { transform: booleanAttribute });
  /** Which inline edge of the viewport the pane docks to. Defaults to `'end'`. */
  readonly side = input<'start' | 'end'>('end');
  /** The width of the panel, in px. Defaults to `TEXT_BLOCKS_PANE_WIDTH`. */
  readonly paneWidth = input<number | undefined, unknown>(undefined, {
    transform: (value: unknown) =>
      value === undefined || value === null ? undefined : numberAttribute(value),
  });
  /** The open state of an uncontrolled pane at the start. A change applies at once. */
  readonly defaultOpen = input<boolean | undefined>(undefined);
  /** The open state. Bind it to control the pane: a request then only emits `openChange`. */
  readonly open = input<boolean | undefined>(undefined);
  /** The pane asks to open (`true`) or to close (`false`). */
  readonly openChange = output<boolean>();
  /** Emits after a card is inserted or refused. */
  readonly insert = output<DocxTextBlockInsertEvent>();
  /** Show the switch between plain text and text box insertion. Defaults to `true`. */
  readonly insertModeToggle = input(true, { transform: booleanAttribute });
  /** The insertion mode of an uncontrolled pane at the start. A change applies at once. */
  readonly defaultInsertMode = input<DocxTextBlockInsertMode | undefined>(undefined);
  /** The insertion mode. Bind it to control the pane: a pick then only emits `insertModeChange`. */
  readonly insertMode = input<DocxTextBlockInsertMode | undefined>(undefined);
  /** The user picks an insertion mode in the pane switch. */
  readonly insertModeChange = output<DocxTextBlockInsertMode>();
  /**
   * Default fill and outline of the text box that `'textbox'` mode inserts. The `boxStyle` of a
   * block is over it, field by field. `'text'` mode ignores it.
   */
  readonly textBoxStyle = input<DocxTextBlockBoxStyle | undefined>(undefined);
  /** Show the fill and outline controls in text box mode. Defaults to `false`. */
  readonly textBoxStyleControls = input(false, { transform: booleanAttribute });
  /** The user sets the pane default style with the controls. */
  readonly textBoxStyleChange = output<DocxTextBlockBoxStyle>();
  /**
   * Show the form that creates a block from a typed text or from the selection. Defaults to
   * `false`. The pane keeps each new block and shows it after `blocks`. A block of `blocks` with
   * the same `id` replaces it, so the host can store the block and pass it back.
   */
  readonly creatable = input(false, { transform: booleanAttribute });
  /** The user creates a block in the pane. */
  readonly blockCreate = output<DocxTextBlock>();
  /**
   * Snapping of a drop in `'textbox'` mode. No value uses the `snap` input of the root. `false`
   * turns it off, and an object sets the fields that it has over the defaults.
   */
  readonly snap = input<boolean | DocxEditorSnapOptions | undefined>(undefined);

  private readonly element: HTMLElement = inject(ElementRef).nativeElement;
  private readonly zone = inject(NgZone);
  private readonly editor = injectDocxEditor();
  private readonly hostDocument = injectEditorHostDocument();
  private readonly rootLabel = injectFormControlLabel();
  private readonly snapState = injectSnapState();

  /** The snap options of a drop: the `snap` input, or the options of the root. @internal */
  protected readonly snapOptions: Signal<DocxEditorResolvedSnapOptions | null> = computed(() => {
    const own = this.snap();
    if (own !== undefined) return snapOption(own);
    return this.snapState ? this.snapState.options() : DEFAULT_SNAP_OPTIONS;
  });

  /** @internal */
  protected readonly scope: Signal<'' | 'docx-editor ' | 'docx-editor dark '> =
    injectScopeClassName();
  /** @internal */
  protected readonly chromeDir: Signal<DocxEditorDirection | undefined> = injectChromeDir();
  /** @internal */
  protected readonly paneIcon: readonly string[] = [TEXT_BLOCKS_PATH];
  /** @internal */
  protected readonly insertModes: readonly DocxTextBlockInsertMode[] = ['text', 'textbox'];
  /** @internal */
  protected readonly closeIcon: readonly string[] = [CLOSE_PATH];
  /** @internal */
  protected readonly searchIcon: readonly string[] = [SEARCH_PATH];
  /** @internal */
  protected readonly cardTemplate: Signal<DocxTextBlockCardDirective | undefined> = contentChild(
    DocxTextBlockCardDirective
  );

  /** The pane's `t`, else the root's `translate`, else the catalog. @internal */
  protected readonly label: Signal<DocxEditorTranslate> = computed(
    () => this.t() ?? this.rootLabel()
  );
  /** @internal */
  protected readonly heading: Signal<string> = computed(
    () => this.title() ?? this.label()('textBlocks.title')
  );
  /** @internal */
  protected readonly width: Signal<number> = computed(
    () => this.paneWidth() ?? TEXT_BLOCKS_PANE_WIDTH
  );
  /** The filter text. @internal */
  protected readonly query = signal('');
  /** The blocks that the user created in the pane. */
  private readonly created = signal<readonly DocxTextBlock[]>([]);
  /** `blocks`, then each created block whose `id` is not in `blocks`. */
  readonly allBlocks: Signal<readonly DocxTextBlock[]> = computed(() => {
    const blocks = this.blocks();
    const ids = new Set(blocks.map((block) => block.id));
    const extra = this.created().filter((block) => !ids.has(block.id));
    return extra.length === 0 ? blocks : [...blocks, ...extra];
  });
  /** The cards that pass the filter. @internal */
  protected readonly visible: Signal<readonly DocxTextBlock[]> = computed(() => {
    const query = this.query().trim().toLocaleLowerCase();
    return this.allBlocks().filter((block) => matches(block, query));
  });
  /** @internal */
  protected readonly emptyText: Signal<string> = computed(() =>
    this.label()(this.allBlocks().length === 0 ? 'textBlocks.empty' : 'textBlocks.noMatches')
  );
  /** True while the document takes edits. @internal */
  protected readonly canInsert: Signal<boolean> = injectEditorState(
    (snapshot) => snapshot.editable
  );

  private readonly ownOpen = signal(untracked(this.defaultOpen) ?? false);
  /** True while the pane is open. */
  readonly isOpen: Signal<boolean> = computed(() => this.open() ?? this.ownOpen());

  private readonly ownInsertMode = signal<DocxTextBlockInsertMode>(
    untracked(this.defaultInsertMode) ?? 'text'
  );
  /** How a card enters the document: plain text, or a text box with the text. */
  readonly activeInsertMode: Signal<DocxTextBlockInsertMode> = computed(
    () => this.insertMode() ?? this.ownInsertMode()
  );

  /**
   * The pane default style: `textBoxStyle`, or the last pick in the controls. A new
   * `textBoxStyle` replaces the pick.
   */
  private readonly ownTextBoxStyle = linkedSignal<DocxTextBlockBoxStyle | undefined>(() =>
    this.textBoxStyle()
  );
  readonly activeTextBoxStyle: Signal<DocxTextBlockBoxStyle | undefined> =
    this.ownTextBoxStyle.asReadonly();

  /** The latest drop target while a card is dragged. @internal */
  protected readonly dropTarget = signal<DocxTextBlockDropTarget | null>(null);
  /** The pointer while a card is dragged. @internal */
  protected readonly dragPoint = signal<Readonly<{ x: number; y: number }> | null>(null);
  /** The reason of an invalid target, for the drag preview. @internal */
  protected readonly invalidReason: Signal<string | null> = computed(() => {
    const target = this.dropTarget();
    return target && !target.valid ? target.reason : null;
  });

  private frame: number | null = null;
  private pending: {
    x: number;
    y: number;
    readonly block: DocxTextBlock | null;
    readonly alt: boolean;
  } | null = null;
  /** True from a drag start until the click that may follow its release. */
  private dragged = false;

  constructor() {
    inject(DestroyRef).onDestroy(() => {
      this.cancelFrame();
      this.snapState?.clear();
    });
    effect(() => {
      const next = this.defaultOpen();
      if (next !== undefined) untracked(() => this.ownOpen.set(next));
    });
    effect(() => {
      const next = this.defaultInsertMode();
      if (next !== undefined) untracked(() => this.ownInsertMode.set(next));
    });

    // The pane is sticky in the scroll container, so it reads the container size.
    const layout = injectNavigationLayout();
    effect((onCleanup) => {
      const viewport = layout?.viewport() ?? null;
      if (!viewport) return;
      onCleanup(untracked(() => publishViewportSize(this.element, viewport)));
    });
  }

  /** Open or close the pane. A controlled pane only emits `openChange`. */
  setOpen(next: boolean): void {
    if (untracked(this.open) === undefined) this.ownOpen.set(next);
    this.openChange.emit(next);
  }

  /** Set the pane default style of new text boxes, and emit `textBoxStyleChange`. */
  setTextBoxStyle(next: DocxTextBlockBoxStyle): void {
    this.ownTextBoxStyle.set(next);
    this.textBoxStyleChange.emit(next);
  }

  /** Pick the insertion mode. A controlled pane only emits `insertModeChange`. */
  setInsertMode(next: DocxTextBlockInsertMode): void {
    if (untracked(this.insertMode) === undefined) this.ownInsertMode.set(next);
    this.insertModeChange.emit(next);
  }

  /** Keep a block that the user created, and emit `blockCreate`. @internal */
  protected addCreated(block: DocxTextBlock): void {
    this.created.update((blocks) => [...blocks, block]);
    this.blockCreate.emit(block);
  }

  /** @internal */
  protected summary(block: DocxTextBlock): string {
    if (block.description) return block.description;
    const firstLine = block.text.split('\n', 1)[0] ?? '';
    return block.text.includes('\n') ? `${firstLine}…` : firstLine;
  }

  /** @internal */
  protected onCardClick(block: DocxTextBlock): void {
    // A release after a drag can still send a click. The drop already ran.
    if (this.dragged) {
      this.dragged = false;
      return;
    }
    const editor = this.editor();
    if (!editor) return;
    const mode = this.activeInsertMode();
    const result = insertDocxTextBlock(editor, block, mode, this.activeTextBoxStyle());
    this.emit({ block, mode, result });
  }

  /** @internal */
  protected onDragStarted(): void {
    this.dragged = true;
  }

  /** @internal */
  protected onDragMoved(event: CdkDragMove<DocxTextBlock>): void {
    const { x, y } = event.pointerPosition;
    this.pending = { x, y, block: event.source?.data ?? null, alt: altKeyOf(event.event) };
    // The pages scroll while the pointer stays near their top or bottom edge.
    const editor = untracked(this.editor);
    if (editor) this.zone.runOutsideAngular(() => editor.dragAutoScroll(x, y));
    if (this.frame !== null) return;
    const view = hostWindowOf(this.element);
    this.zone.runOutsideAngular(() => {
      this.frame = view.requestAnimationFrame(() => {
        this.frame = null;
        this.evaluatePending();
      });
    });
  }

  /** @internal */
  protected onDragEnded(event: CdkDragEnd<DocxTextBlock>, block: DocxTextBlock): void {
    this.cancelFrame();
    this.snapState?.clear();
    this.dropTarget.set(null);
    this.dragPoint.set(null);
    const view = hostWindowOf(this.element);
    // Let the click that may follow this release see the flag, then clear it.
    view.setTimeout(() => (this.dragged = false), 0);
    const editor = this.editor();
    if (!editor) return;
    editor.stopDragAutoScroll();
    const point = { x: event.dropPoint.x, y: event.dropPoint.y };
    const mode = this.activeInsertMode();
    // A box goes where its ghost was: the snapped place, anchored to the margin.
    const plan =
      mode === 'textbox'
        ? planBoxDrop(
            editor,
            this.snapState,
            this.snapOptions(),
            textBlockHasContent(block),
            point.x,
            point.y,
            altKeyOf(event.event)
          )
        : null;
    const result = insertDocxTextBlockAtPoint(
      editor,
      block,
      point.x,
      point.y,
      this.hostDocument(),
      mode,
      this.activeTextBoxStyle(),
      plan?.position
    );
    this.emit({ block, mode, result, point });
  }

  private evaluatePending(): void {
    const pending = this.pending;
    const editor = untracked(this.editor);
    if (!pending || !editor) return;
    const next = evaluateTextBlockDropTarget(
      editor,
      pending.x,
      pending.y,
      untracked(this.hostDocument),
      untracked(this.activeInsertMode)
    );
    this.showGhost(editor, pending, next.valid);
    const changed = !sameTarget(untracked(this.dropTarget), next);
    const invalid = !next.valid;
    // The badge follows the pointer only while the target is invalid.
    if (!changed && !invalid) return;
    this.zone.run(() => {
      if (changed) this.dropTarget.set(next);
      this.dragPoint.set(invalid ? { x: pending.x, y: pending.y } : null);
    });
  }

  /** In `'textbox'` mode over a valid target, show the snapped planned box and its guides. */
  private showGhost(
    editor: DocxEditorInstance,
    pending: {
      readonly x: number;
      readonly y: number;
      readonly block: DocxTextBlock | null;
      readonly alt: boolean;
    },
    valid: boolean
  ): void {
    const state = this.snapState;
    if (!state) return;
    const plan =
      valid && pending.block && untracked(this.activeInsertMode) === 'textbox'
        ? planBoxDrop(
            editor,
            state,
            untracked(this.snapOptions),
            textBlockHasContent(pending.block),
            pending.x,
            pending.y,
            pending.alt
          )
        : null;
    if (plan) state.show(plan.pageIndex, plan.guides, plan.box);
    else state.clear();
  }

  private cancelFrame(): void {
    if (this.frame !== null) hostWindowOf(this.element).cancelAnimationFrame(this.frame);
    this.frame = null;
    this.pending = null;
  }

  private emit(event: DocxTextBlockInsertEvent): void {
    this.insert.emit(event);
  }
}

/** True when Alt is held during a drag event. */
function altKeyOf(event: MouseEvent | TouchEvent | undefined): boolean {
  return event?.altKey === true;
}
