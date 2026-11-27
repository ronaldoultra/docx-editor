import {
  ChangeDetectionStrategy,
  Component,
  ElementRef,
  NgZone,
  afterRenderEffect,
  computed,
  effect,
  inject,
  input,
  signal,
  untracked,
  viewChild,
  type Signal,
} from '@angular/core';
import {
  beginInlineImageDrag,
  canMoveInlineImage,
  captureImageMutationPreconditions,
  computeImageResizeResult,
  computeMovedImagePosition,
  createImageOverlayScrollPort,
  cssPixelsToLayoutPoints,
  drawingFramePressTarget,
  finalizeImageOverlayInteraction,
  historyShortcutOf,
  hostWindowOf,
  IMAGE_OVERLAY_NUDGE_PT,
  IMAGE_OVERLAY_NUDGE_SHIFT_PT,
  isElementNode,
  isStaleImageInteractionCommit,
  leaveGroupMember,
  openChartPaneFor,
  overlayFrameCssBox,
  overlayFrameToSheetCssPixels,
  overlayHostOrigin,
  passDrawingFramePress,
  resizePreservesAspect,
  selectedDrawingOverlayTargetOf,
  textboxFrameReason,
  type DocxEditorInstance,
  type DrawingFramePress,
  type DrawingPositionInput,
  type ImageInteractionSession,
  type ImageOverlayScrollPort,
  type ImageResizeHandle,
  type SelectedDrawingOverlayTarget,
} from '@docx-editor.dev/core/editor';
import { injectDocxEditor, injectDocxEditorContext } from '../context';
import { injectTranslation } from '../i18n';
import { injectSnapState } from '../snap/snap-state';
import { guardToolbarMousedown } from '../toolbar/toolbar-registry';
import { snapImageDrag, type ImageDragDelta } from './image-drag-snap';

const HANDLES: readonly ImageResizeHandle[] = ['nw', 'n', 'ne', 'e', 'se', 's', 'sw', 'w'];
const HANDLE_AT: Record<ImageResizeHandle, readonly [number, number]> = {
  nw: [0, 0],
  n: [0.5, 0],
  ne: [1, 0],
  e: [1, 0.5],
  se: [1, 1],
  s: [0.5, 1],
  sw: [0, 1],
  w: [0, 0.5],
};
const AUTO_SCROLL_EDGE_PX = 40;
const AUTO_SCROLL_MAX_PT = 12;

interface PreviewState {
  readonly session: ImageInteractionSession;
  readonly bounds: SelectedDrawingOverlayTarget;
  readonly accumulatedScrollPt: number;
  /** The snapped move delta of the last preview, with the scroll in `deltaYPt`. */
  readonly snapped?: ImageDragDelta;
}

/** What the template draws for the selected drawing. */
interface OverlayView {
  readonly id: string;
  readonly frame: Readonly<Record<string, string>>;
  readonly movable: boolean;
  readonly textbox: boolean;
  readonly turned: boolean;
  readonly frameLabel: string | null;
  readonly groupLabel: string;
  readonly handles: readonly {
    readonly handle: ImageResizeHandle;
    readonly label: string;
    readonly style: Readonly<Record<string, string>>;
  }[];
}

function cursorForHandle(handle: ImageResizeHandle): string {
  if (handle === 'nw' || handle === 'se') return 'nwse-resize';
  if (handle === 'ne' || handle === 'sw') return 'nesw-resize';
  return handle === 'n' || handle === 's' ? 'ns-resize' : 'ew-resize';
}

function handleFromDelta(dx: number, dy: number): ImageResizeHandle {
  const x = dx > 0 ? 'e' : dx < 0 ? 'w' : '';
  const y = dy > 0 ? 's' : dy < 0 ? 'n' : '';
  return (y + x || 'n') as ImageResizeHandle;
}

/** The `setImageProperties` fields of a resize result. */
function resizeCommand(widthEmu: number, heightEmu: number, position: DrawingPositionInput | null) {
  return {
    type: 'setImageProperties' as const,
    widthEmu,
    heightEmu,
    ...(position?.mode === 'simple'
      ? { horizontalEmu: position.horizontalEmu, verticalEmu: position.verticalEmu }
      : {}),
    ...(position?.mode === 'frame'
      ? {
          ...(position.horizontalEmu !== undefined
            ? { horizontalEmu: position.horizontalEmu }
            : {}),
          ...(position.verticalEmu !== undefined ? { verticalEmu: position.verticalEmu } : {}),
        }
      : {}),
  };
}

/**
 * The selection ring and the eight resize handles of the selected drawing, with the geometry
 * from the layout. The ring takes the focus, so it forwards the history keys, Delete, and the
 * arrow keys: an arrow moves an anchored drawing, and Alt with an arrow resizes it.
 *
 * @internal
 */
@Component({
  selector: 'docx-image-selection-overlay',
  changeDetection: ChangeDetectionStrategy.OnPush,
  host: { style: 'display: contents' },
  template: `@if (view(); as v) {
    <div
      #overlay
      class="docx-image-selection-overlay"
      tabindex="0"
      [attr.data-drawing-node-id]="v.id"
      (keydown)="onKeyDown($event)"
    >
      <div
        role="group"
        [class]="
          'docx-image-selection-overlay__frame' +
          (v.movable ? ' docx-editor-one-surface__overlay-control' : '')
        "
        [attr.data-textbox]="v.textbox ? 'true' : null"
        [attr.data-turned]="v.turned ? 'true' : null"
        [attr.title]="v.frameLabel"
        [attr.aria-description]="v.frameLabel"
        [attr.aria-label]="v.groupLabel"
        [style]="v.frame"
        (dblclick)="onDoubleClick($event)"
        (pointerdown)="onFramePointerDown($event)"
      ></div>
      @for (handle of v.handles; track handle.handle) {
        <button
          type="button"
          class="docx-image-selection-overlay__handle"
          tabindex="0"
          [attr.aria-label]="handle.label"
          [style]="handle.style"
          (pointerdown)="onHandlePointerDown($event, handle.handle)"
        ></button>
      }
    </div>
  }`,
})
export class DocxImageSelectionOverlayComponent {
  /** The surface element that the engine paints into. */
  readonly container = input.required<HTMLElement>();
  /** The overlay's containing block: the content mount. */
  readonly portal = input.required<HTMLElement>();
  /** The scroller port for a drag near an edge. Defaults to the editor's scroll container. */
  readonly scrollPort = input<ImageOverlayScrollPort | undefined>(undefined);

  private readonly editor = injectDocxEditor();
  private readonly context = injectDocxEditorContext();
  private readonly zone = inject(NgZone);
  private readonly t = injectTranslation().t;
  private readonly snapState = injectSnapState();
  private readonly overlay = viewChild<ElementRef<HTMLDivElement>>('overlay');
  private readonly target = signal<SelectedDrawingOverlayTarget | null>(null);
  private readonly preview = signal<PreviewState | null>(null);
  private readonly origin = signal(
    { left: 0, top: 0 },
    {
      equal: (a, b) => a.left === b.left && a.top === b.top,
    }
  );
  private pointerStart: { readonly x: number; readonly y: number } | null = null;
  private captured: { element: HTMLElement; pointerId: number } | null = null;
  private focusRequestedFor: string | null = null;
  private ownScrollPort: ImageOverlayScrollPort | null = null;

  /** @internal */
  protected readonly view: Signal<OverlayView | null> = computed(() => {
    const editor = this.editor();
    const current = this.preview()?.bounds ?? this.target();
    const origin = this.origin();
    this.context?.revision();
    if (!editor?.surface || !current) return null;
    return untracked(() => this.describe(editor, current, origin));
  });

  constructor() {
    this.syncTarget();
    this.bindContainerPress();
    this.bindOrigin();
    this.bindDrag();
    effect(() => {
      const override = this.scrollPort();
      const container = this.container();
      const editor = this.editor();
      untracked(() => {
        this.ownScrollPort = null;
        if (override || !editor?.surface) return;
        const scroller = container.closest<HTMLElement>('.docx-editor__scroll-container');
        if (!scroller) return;
        this.ownScrollPort = createImageOverlayScrollPort(
          scroller,
          editor.surface.overlayCoordinates().paintScale
        );
      });
    });
    // A press on a drawing asks for the focus: it moves to the ring once the ring renders.
    afterRenderEffect(() => {
      const target = this.target();
      const overlay = this.overlay()?.nativeElement;
      if (!target || !overlay || this.focusRequestedFor !== target.id) return;
      this.focusRequestedFor = null;
      overlay.focus({ preventScroll: true });
    });
  }

  private describe(
    editor: DocxEditorInstance,
    current: SelectedDrawingOverlayTarget,
    origin: { readonly left: number; readonly top: number }
  ): OverlayView {
    const surface = editor.surface!;
    const coordinates = surface.overlayCoordinates();
    const sheet = overlayFrameToSheetCssPixels(
      surface.publishedLayout(),
      {
        pageIndex: current.pageIndex,
        x: current.x,
        y: current.y,
        width: current.width,
        height: current.height,
      },
      coordinates
    );
    // Sheet space is relative to the surface; the overlay's containing block is not the surface.
    const rect = {
      left: sheet.left + origin.left,
      top: sheet.top + origin.top,
      width: sheet.width,
      height: sheet.height,
    };
    // A turned shape's ring is its unturned extent, turned. A drag preview keeps the turn.
    const frame = overlayFrameCssBox(rect, untracked(this.target)?.turn, coordinates.paintScale);
    const move = current.kind === 'anchored' && current.canMove;
    const inlineMove = current.kind === 'inline' && canMoveInlineImage(editor, current.id);
    const reason = textboxFrameReason(current, surface.editingMode());
    const t = untracked(this.t);
    return {
      id: current.id,
      frame: {
        left: `${frame.left}px`,
        top: `${frame.top}px`,
        width: `${frame.width}px`,
        height: `${frame.height}px`,
        cursor: move || inlineMove ? 'move' : 'default',
        ...(frame.transform ? { transform: frame.transform } : {}),
      },
      movable: move || inlineMove,
      textbox: current.textbox === true,
      turned: !!frame.transform,
      frameLabel: reason ? t(reason as Parameters<typeof t>[0]) : null,
      groupLabel: t(current.shape ? 'imageOverlay.selectionShape' : 'imageOverlay.selection'),
      handles: current.canResize
        ? HANDLES.map((handle) => {
            const [x, y] = HANDLE_AT[handle];
            return {
              handle,
              label: t(`imageOverlay.handle.${handle}`),
              style: {
                left: `calc(${rect.left}px + ${rect.width}px * ${x} - 5px)`,
                top: `calc(${rect.top}px + ${rect.height}px * ${y} - 5px)`,
                cursor: cursorForHandle(handle),
              },
            };
          })
        : [],
    };
  }

  /** The target follows the engine's selection and each commit. */
  private syncTarget(): void {
    effect((onCleanup) => {
      const editor = this.editor();
      if (!editor) {
        this.target.set(null);
        return;
      }
      untracked(() =>
        this.zone.runOutsideAngular(() => {
          const sync = () => this.target.set(selectedDrawingOverlayTargetOf(editor.surface));
          sync();
          const offs = [
            editor.on('change', () => queueMicrotask(sync)),
            editor.on('selectionChange', () => {
              sync();
              // Content above the pages can move the origin without a resize.
              if (untracked(this.target)) this.refreshOrigin();
            }),
          ];
          onCleanup(() => offs.forEach((off) => off()));
        })
      );
    });
  }

  /** A press on the pages decides whether the ring takes the focus when it renders. */
  private bindContainerPress(): void {
    effect((onCleanup) => {
      const container = this.container();
      const press = (event: PointerEvent) => this.onContainerPointerDown(event);
      this.zone.runOutsideAngular(() =>
        container.addEventListener('pointerdown', press, { capture: true })
      );
      onCleanup(() => container.removeEventListener('pointerdown', press, { capture: true }));
    });
  }

  private onContainerPointerDown(event: PointerEvent): void {
    const element = isElementNode(event.target) ? event.target : null;
    if (element?.closest('.docx-drawing-textbox-content')) {
      this.focusRequestedFor = null;
      return;
    }
    const editor = untracked(this.editor);
    // A drawing behind the text paints under it, so the hit names what the press reaches.
    const drawingId =
      element
        ?.closest<HTMLElement>('[data-drawing-node-id]')
        ?.getAttribute('data-drawing-node-id') ??
      editor?.surface?.pointAt(event.clientX, event.clientY)?.hit.drawing?.drawingNodeId;
    const onFrame = !!editor && !!drawingId && drawingId === untracked(this.target)?.id;
    const press: DrawingFramePress = onFrame ? drawingFramePressTarget(editor, event) : 'frame';
    this.focusRequestedFor =
      press === 'text' ? null : press === 'frame' ? (drawingId ?? null) : press.drawingNodeId;
    if (onFrame && press === 'frame') {
      queueMicrotask(() => untracked(this.overlay)?.nativeElement.focus({ preventScroll: true }));
    }
  }

  private refreshOrigin(): void {
    this.origin.set(overlayHostOrigin(untracked(this.container)));
  }

  /** The origin depends on both boxes: a page-size change moves the surface's margin. */
  private bindOrigin(): void {
    effect((onCleanup) => {
      const portal = this.portal();
      const container = this.container();
      this.target();
      untracked(() => {
        this.refreshOrigin();
        const view = hostWindowOf(container);
        if (typeof view.ResizeObserver !== 'function') return;
        const observer = this.zone.runOutsideAngular(
          () => new view.ResizeObserver(() => this.refreshOrigin())
        );
        observer.observe(portal);
        observer.observe(container);
        onCleanup(() => observer.disconnect());
      });
    });
  }

  private clearPreview(): void {
    this.preview.set(null);
    this.snapState?.clear();
    this.pointerStart = null;
    const captured = this.captured;
    this.captured = null;
    try {
      captured?.element.releasePointerCapture(captured.pointerId);
    } catch {
      // Already released.
    }
  }

  private begin(
    mode: 'move' | 'resize',
    handle: ImageResizeHandle | null,
    active: SelectedDrawingOverlayTarget,
    event: PointerEvent
  ): void {
    const editor = untracked(this.editor);
    const surface = editor?.surface;
    if (!editor || !surface) return;
    // Flush first, so a pass on the scheduler's timer cannot publish during the drag and fail
    // the commit's staleness check. The preconditions come after the flush.
    const scope = surface.activeScope();
    if (scope.kind === 'frame' && !surface.selectDrawing(active.id, scope.hostParagraphId)) return;
    const layout = surface.layout();
    const preconditions = captureImageMutationPreconditions(editor);
    if (!preconditions) return;
    const element = event.currentTarget as HTMLElement;
    this.pointerStart = { x: event.clientX, y: event.clientY };
    this.captured = { element, pointerId: event.pointerId };
    try {
      element.setPointerCapture(event.pointerId);
    } catch {
      // Capture is best effort.
    }
    this.preview.set({
      session: Object.freeze({
        drawingNodeId: active.id,
        startBounds: Object.freeze({
          x: active.x,
          y: active.y,
          width: active.width,
          height: active.height,
        }),
        startWidthEmu: active.widthEmu,
        startHeightEmu: active.heightEmu,
        startPosition: active.position,
        anchorFrameOrigin: active.anchorFrameOrigin,
        transform: active.transform,
        mode,
        handle,
        preconditions,
        layoutRevision: layout.revision,
        packageRevision: surface.session.packageRevision(),
        kind: active.kind,
      }),
      bounds: active,
      accumulatedScrollPt: 0,
    });
    untracked(this.overlay)?.nativeElement.focus({ preventScroll: true });
  }

  private commit(
    session: ImageInteractionSession,
    widthEmu: number,
    heightEmu: number,
    position: DrawingPositionInput | null
  ): void {
    const editor = untracked(this.editor);
    if (editor && !isStaleImageInteractionCommit(editor, session)) {
      if (session.mode === 'resize') editor.exec(resizeCommand(widthEmu, heightEmu, position));
      else if (position) editor.exec({ type: 'setImagePosition', ...position });
    }
    this.clearPreview();
  }

  /** While a drag runs, the window of the editor follows the pointer. */
  private bindDrag(): void {
    const dragging = computed(() => this.preview() !== null);
    effect((onCleanup) => {
      const editor = this.editor();
      const container = this.container();
      if (!dragging() || !editor?.surface) return;
      untracked(() => {
        const scale = editor.surface!.overlayCoordinates().paintScale;
        const move = (event: PointerEvent) => this.onDragMove(event, container, scale);
        const finish = (event: PointerEvent) => this.onDragEnd(event, scale);
        const view = hostWindowOf(container);
        this.zone.runOutsideAngular(() => {
          view.addEventListener('pointermove', move);
          view.addEventListener('pointerup', finish);
          view.addEventListener('pointercancel', finish);
        });
        onCleanup(() => {
          view.removeEventListener('pointermove', move);
          view.removeEventListener('pointerup', finish);
          view.removeEventListener('pointercancel', finish);
        });
      });
    });
  }

  private onDragMove(event: PointerEvent, container: HTMLElement, scale: number): void {
    const current = untracked(this.preview);
    const start = this.pointerStart;
    if (!current || !start) return;
    const deltaX = cssPixelsToLayoutPoints(event.clientX - start.x, scale);
    const deltaY = cssPixelsToLayoutPoints(event.clientY - start.y, scale);
    if (current.session.mode === 'move') {
      let scrollDelta = 0;
      const port = untracked(this.scrollPort) ?? this.ownScrollPort;
      const scroller = container.closest<HTMLElement>('.docx-editor__scroll-container');
      if (port && scroller) {
        const box = scroller.getBoundingClientRect();
        if (event.clientY > box.bottom - AUTO_SCROLL_EDGE_PX) scrollDelta = AUTO_SCROLL_MAX_PT;
        else if (event.clientY < box.top + AUTO_SCROLL_EDGE_PX) scrollDelta = -AUTO_SCROLL_MAX_PT;
        if (scrollDelta !== 0) scrollDelta = port.scrollBy(scrollDelta);
      }
      const accumulatedScrollPt = current.accumulatedScrollPt + scrollDelta;
      const editor = untracked(this.editor);
      const raw = { deltaXPt: deltaX, deltaYPt: deltaY + accumulatedScrollPt };
      const snapped = editor
        ? snapImageDrag(
            editor,
            this.snapState,
            current.session,
            current.bounds.pageIndex,
            raw,
            event.altKey
          )
        : { ...raw, pageIndex: current.bounds.pageIndex, guides: [] };
      this.snapState?.show(snapped.pageIndex, snapped.guides);
      this.preview.set({
        ...current,
        accumulatedScrollPt,
        snapped: { deltaXPt: snapped.deltaXPt, deltaYPt: snapped.deltaYPt },
        bounds: Object.freeze({
          ...current.bounds,
          x: current.session.startBounds.x + snapped.deltaXPt,
          y: current.session.startBounds.y + snapped.deltaYPt,
        }),
      });
      return;
    }
    const handle = current.session.handle;
    if (!handle) return;
    const resized = computeImageResizeResult({
      handle,
      startWidthEmu: current.session.startWidthEmu,
      startHeightEmu: current.session.startHeightEmu,
      startBounds: current.session.startBounds,
      startPosition: current.session.startPosition,
      anchorFrameOrigin: current.session.anchorFrameOrigin,
      deltaXPt: deltaX,
      deltaYPt: deltaY,
      transform: current.session.transform,
      preserveAspect: resizePreservesAspect(
        handle,
        current.bounds.aspectLocked,
        event.shiftKey,
        current.bounds.textbox
      ),
      kind: current.session.kind,
    });
    this.preview.set({
      ...current,
      bounds: Object.freeze({
        ...current.bounds,
        ...resized.previewBounds,
        widthEmu: resized.widthEmu,
        heightEmu: resized.heightEmu,
      }),
    });
  }

  private onDragEnd(event: PointerEvent, scale: number): void {
    const current = untracked(this.preview);
    if (!current) return;
    if (event.type !== 'pointerup') {
      this.clearPreview();
      return;
    }
    const start = this.pointerStart ?? { x: event.clientX, y: event.clientY };
    // A move commits the box of the last preview, snapped; the scroll is added back below.
    const snapped = current.session.mode === 'move' ? current.snapped : undefined;
    const finalized = finalizeImageOverlayInteraction({
      session: current.session,
      deltaXPt: snapped
        ? snapped.deltaXPt
        : cssPixelsToLayoutPoints(event.clientX - start.x, scale),
      deltaYPt: snapped
        ? snapped.deltaYPt - current.accumulatedScrollPt
        : cssPixelsToLayoutPoints(event.clientY - start.y, scale),
      accumulatedScrollPt: current.accumulatedScrollPt,
      aspectLocked: current.bounds.aspectLocked,
      textbox: current.bounds.textbox,
      shiftKey: event.shiftKey,
      anchorFrameOrigin: current.session.anchorFrameOrigin,
    });
    this.commit(current.session, finalized.widthEmu, finalized.heightEmu, finalized.position);
  }

  /** @internal */
  protected onKeyDown(event: KeyboardEvent): void {
    this.zone.runOutsideAngular(() => this.handleKey(event));
  }

  private handleKey(event: KeyboardEvent): void {
    const editor = untracked(this.editor);
    if (!editor) return;
    const preview = untracked(this.preview);
    const active = preview?.bounds ?? selectedDrawingOverlayTargetOf(editor.surface);
    if (!active) return;
    const stop = () => {
      event.preventDefault();
      event.stopPropagation();
    };
    if (preview) {
      if (event.key === 'Escape') {
        stop();
        this.clearPreview();
      }
      return;
    }
    // Escape on a shape in a group selects the group again.
    if (event.key === 'Escape' && leaveGroupMember(editor)) return stop();
    // The focus is on the ring, not on the pages, so the ring forwards the history keys.
    const history = historyShortcutOf(event);
    if (history) {
      stop();
      editor.exec({ type: history });
      return;
    }
    if (event.key === 'Delete' || event.key === 'Backspace') {
      stop();
      // The caret that the drawing leaves keeps the keyboard, for undo.
      if (editor.exec({ type: 'deleteImage' }).ok) editor.focus();
      return;
    }
    if (!['ArrowUp', 'ArrowDown', 'ArrowLeft', 'ArrowRight'].includes(event.key)) return;
    stop();
    const step = event.shiftKey ? IMAGE_OVERLAY_NUDGE_SHIFT_PT : IMAGE_OVERLAY_NUDGE_PT;
    const dx = event.key === 'ArrowLeft' ? -step : event.key === 'ArrowRight' ? step : 0;
    const dy = event.key === 'ArrowUp' ? -step : event.key === 'ArrowDown' ? step : 0;
    if (event.altKey) {
      if (!active.canResize) return;
      const handle = handleFromDelta(dx, dy);
      const resized = computeImageResizeResult({
        handle,
        startWidthEmu: active.widthEmu,
        startHeightEmu: active.heightEmu,
        startBounds: { x: active.x, y: active.y, width: active.width, height: active.height },
        startPosition: active.position,
        anchorFrameOrigin: active.anchorFrameOrigin,
        deltaXPt: dx,
        deltaYPt: dy,
        transform: active.transform,
        preserveAspect: resizePreservesAspect(
          handle,
          active.aspectLocked,
          event.shiftKey,
          active.textbox
        ),
        kind: active.kind,
      });
      editor.exec(resizeCommand(resized.widthEmu, resized.heightEmu, resized.position));
      return;
    }
    if (active.kind !== 'anchored' || !active.canMove || !active.position) return;
    editor.exec({
      type: 'setImagePosition',
      ...computeMovedImagePosition(active.position, dx, dy),
    });
  }

  /** A double press on a chart opens the chart pane, as Edit chart does. @internal */
  protected onDoubleClick(event: MouseEvent): void {
    const editor = untracked(this.editor);
    const id = untracked(this.view)?.id;
    if (editor && id && openChartPaneFor(editor, id)) event.preventDefault();
  }

  /** @internal */
  protected onFramePointerDown(event: PointerEvent): void {
    this.zone.runOutsideAngular(() => {
      const editor = untracked(this.editor);
      const current = untracked(this.preview)?.bounds ?? untracked(this.target);
      if (!editor || !current) return;
      // Over text in front of a drawing behind it, the text takes the press.
      const passed = passDrawingFramePress(editor, event);
      if (passed !== 'frame') {
        this.focusRequestedFor = passed === 'text' ? null : passed.drawingNodeId;
        return;
      }
      const inlineMove = current.kind === 'inline' && canMoveInlineImage(editor, current.id);
      if (inlineMove && beginInlineImageDrag(editor, event, current.id)) return;
      guardToolbarMousedown(event);
      const move = current.kind === 'anchored' && current.canMove;
      if (!move || !current.position || event.button !== 0) return;
      event.preventDefault();
      event.stopPropagation();
      this.begin('move', null, current, event);
    });
  }

  /** @internal */
  protected onHandlePointerDown(event: PointerEvent, handle: ImageResizeHandle): void {
    this.zone.runOutsideAngular(() => {
      guardToolbarMousedown(event);
      const current = untracked(this.preview)?.bounds ?? untracked(this.target);
      if (!current || event.button !== 0) return;
      event.preventDefault();
      event.stopPropagation();
      this.begin('resize', handle, current, event);
    });
  }
}
