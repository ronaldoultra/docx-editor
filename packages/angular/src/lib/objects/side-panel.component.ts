// The side panel: one packaged host for the pane requests, a panel beside the pages that holds
// the Chart pane or the Format shape pane. Any other UI can answer the same requests
// (`injectPaneRequest`). The host shows or hides the panel by rendering it, and opens it when
// the chrome asks: Insert > Chart opens it without the focus, and Edit chart and Format shape
// move the focus into their pane, which takes the request itself. The selection picks the pane
// (`selectionPane`): a chart shows the Chart pane, a shape the Format shape pane, and otherwise
// the pane that was asked for last stays. The Vue twin is
// `packages/vue/src/editor/panes/SidePanel.tsx`; both render the same markup.

import {
  ChangeDetectionStrategy,
  Component,
  ElementRef,
  Injector,
  NgZone,
  afterNextRender,
  booleanAttribute,
  computed,
  effect,
  inject,
  input,
  linkedSignal,
  output,
  untracked,
  viewChild,
  type Signal,
} from '@angular/core';
import {
  focusChartPane,
  listenPaneRequests,
  paneTitleKey,
  selectionPane,
  takePaneRequest,
  type EditorPaneId,
  type PaneRequest,
  type PaneRequestListenerOptions,
} from '@docx-editor.dev/core/editor';
import type { TFunction } from '@docx-editor.dev/core/i18n';
import { injectDocxEditor } from '../context';
import { injectEditorState } from '../editor-state';
import { injectTranslation } from '../i18n';
import { CLOSE_PATH } from '../navigation/navigation-icons';
import { DocxChromeIconComponent } from '../toolbar/chrome-icon.component';
import {
  DocxEditorChartPaneComponent,
  DocxEditorShapePaneComponent,
} from './object-panes.component';

/** The panes the side panel shows. */
const SIDE_PANEL_PANES = { panes: ['chart', 'shape'] } as const;

/** The packaged panes, which take their own focus requests. */
const PACKAGED_PANES = '[docxeditorchartpane], [docxeditorshapepane]';

/**
 * Call `listener` for each request for a pane in `options.panes`: Insert > Chart and Edit chart
 * ask for `'chart'`, and Format shape asks for `'shape'`. The default is `['chart']`. A request
 * says what the user asked to see, not where. Answer it with any UI, such as a popover, a
 * drawer, a dialog, or the side panel, and render `docx-editor-pane-sections` or single parts
 * in it. Listening for a pane makes its chrome available, so list only the panes the host
 * shows. The listener runs in the Angular zone and moves to a new engine with the root. Call it
 * in an injection context.
 *
 * @example
 * ```ts
 * readonly open = signal(false);
 * constructor() {
 *   injectPaneRequest(() => this.open.set(true), { panes: ['chart'] });
 * }
 * ```
 *
 * @public
 */
export function injectPaneRequest(
  listener: (request: PaneRequest) => void,
  options?: PaneRequestListenerOptions
): void {
  const editor = injectDocxEditor();
  const zone = inject(NgZone);
  effect((onCleanup) => {
    const instance = editor();
    if (!instance) return;
    const stop = untracked(() =>
      zone.runOutsideAngular(() =>
        listenPaneRequests(instance, (request) => zone.run(() => listener(request)), options)
      )
    );
    onCleanup(stop);
  });
}

/** The inputs of the side panel. @public */
export interface DocxEditorSidePanelProps {
  /** Shows a close button, and Escape closes the panel; both emit `closeRequest`. */
  closable?: boolean;
}

/**
 * The side panel that holds the Chart pane or the Format shape pane. Content replaces the
 * packaged panes. When Edit chart or Format shape asks for the focus, the panel moves it to the
 * first field of that content.
 *
 * @example
 * ```html
 * @if (panelOpen()) {
 *   <aside docxEditorSidePanel closable (closeRequest)="panelOpen.set(false)"></aside>
 * }
 * ```
 *
 * @public
 */
@Component({
  selector: 'aside[docxEditorSidePanel]',
  changeDetection: ChangeDetectionStrategy.OnPush,
  imports: [DocxChromeIconComponent, DocxEditorChartPaneComponent, DocxEditorShapePaneComponent],
  host: {
    class: 'docx-side-panel',
    '[attr.aria-label]': 'title()',
    '[attr.data-pane]': 'pane()',
    '(keydown)': 'onKeydown($event)',
  },
  template: `<div class="docx-side-panel__head">
      <h2 class="docx-side-panel__title">{{ title() }}</h2>
      @if (closable()) {
        <button
          type="button"
          class="docx-side-panel__close"
          [attr.aria-label]="closeLabel()"
          [attr.title]="closeLabel()"
          (click)="closePanel()"
        >
          <svg [docxChromeIcon]="closePaths"></svg>
        </button>
      }
    </div>
    <div #body class="docx-side-panel__body">
      <ng-content>
        @if (pane() === 'shape') {
          <div docxEditorShapePane></div>
        } @else {
          <div docxEditorChartPane></div>
        }
      </ng-content>
    </div>`,
})
export class DocxEditorSidePanelComponent {
  /** Shows a close button, and Escape closes the panel; both emit `closeRequest`. */
  readonly closable = input(false, { transform: booleanAttribute });
  /** The user asks to close the panel. The host stops rendering it. */
  readonly closeRequest = output<void>();

  private readonly editor = injectDocxEditor();
  private readonly t: Signal<TFunction> = injectTranslation().t;
  private readonly body = viewChild.required<ElementRef<HTMLElement>>('body');
  private readonly selected = injectEditorState(selectionPane);
  /**
   * The pane that was asked for or selected last, for a selection that picks none, so a text
   * click after a shape keeps the Format shape pane.
   */
  private readonly requested = linkedSignal<EditorPaneId | null, EditorPaneId>({
    source: this.selected,
    computation: (pane, previous) => pane ?? previous?.value ?? 'chart',
  });

  /** @internal */
  protected readonly closePaths: readonly string[] = [CLOSE_PATH];
  /** @internal */
  protected readonly pane = computed(() => this.selected() ?? this.requested());
  /** @internal */
  protected readonly title = computed(() => this.t()(paneTitleKey(this.pane())));
  /** @internal */
  protected readonly closeLabel = computed(() =>
    this.t()(this.pane() === 'shape' ? 'shape.pane.close' : 'chart.pane.close')
  );

  constructor() {
    const injector = inject(Injector);
    // Host content takes no focus requests itself, so the panel takes them for it.
    const focusContent = (instance: Parameters<typeof takePaneRequest>[0]): void => {
      if (this.body().nativeElement.querySelector(PACKAGED_PANES)) return;
      if (takePaneRequest(instance)?.focus) focusChartPane(this.body().nativeElement);
    };
    effect((onCleanup) => {
      const instance = this.editor();
      if (!instance) return;
      const first = afterNextRender(() => focusContent(instance), { injector });
      onCleanup(() => first.destroy());
    });
    injectPaneRequest((request) => {
      this.requested.set(request.pane);
      const instance = untracked(this.editor);
      if (instance) afterNextRender(() => focusContent(instance), { injector });
    }, SIDE_PANEL_PANES);
  }

  /** Closing hands the keyboard back to the document; the drawing stays selected. @internal */
  protected closePanel(): void {
    this.closeRequest.emit();
    untracked(this.editor)?.focus();
  }

  /** @internal */
  protected onKeydown(event: KeyboardEvent): void {
    if (event.key !== 'Escape' || !this.closable() || event.defaultPrevented) return;
    event.preventDefault();
    this.closePanel();
  }
}
