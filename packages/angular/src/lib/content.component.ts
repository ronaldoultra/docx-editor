import { isPlatformBrowser } from '@angular/common';
import {
  ChangeDetectionStrategy,
  Component,
  DestroyRef,
  ElementRef,
  NgZone,
  PLATFORM_ID,
  ViewEncapsulation,
  computed,
  effect,
  inject,
  untracked,
  viewChild,
  type Signal,
} from '@angular/core';
import {
  clipboardPasteLandsContent,
  editorDropHandled,
  openChartPaneAt,
  type DocxEditorInstance,
} from '@docx-editor.dev/core/editor';
import { injectDocxEditorContext } from './context';
import { injectImageInsert } from './images/image-insert';
import { DocxImageInsertOutletComponent } from './images/image-insert-outlet.component';
import { DocxImageSelectionOverlayComponent } from './images/image-selection-overlay.component';
import { DocxSnapGuidesComponent } from './snap/snap-guides.component';
import { injectChromeDir, type DocxEditorDirection } from './i18n';
import { DocxConfiguredDialogsComponent } from './dialog/configured-dialogs.component';
import { DocxConfiguredPopupsComponent } from './popups/configured-popups.component';
import { UnsupportedElementRegistry } from './unsupported/unsupported-element-registry';

/**
 * The element that the engine paints the pages into. The painted pages are the editable
 * surface. Put it inside `<docx-editor-viewport>`, under an element with `docxEditorRoot`.
 *
 * When Angular destroys the content component and the root stays, the engine detaches. It keeps
 * its document, undo history, and selection, and a new content component attaches it again.
 *
 * @public
 */
@Component({
  selector: 'docx-editor-content',
  imports: [
    DocxConfiguredPopupsComponent,
    DocxConfiguredDialogsComponent,
    DocxImageInsertOutletComponent,
    DocxImageSelectionOverlayComponent,
    DocxSnapGuidesComponent,
  ],
  changeDetection: ChangeDetectionStrategy.OnPush,
  encapsulation: ViewEncapsulation.None,
  host: { class: 'docx-content-mount' },
  template: `
    <div
      #surface
      class="docx-paginated-surface"
      (paste)="onPaste($event)"
      (drop)="onDrop($event)"
      (dblclick)="onDoubleClick($event)"
    ></div>
    <div class="docx-dialog-mount" [attr.dir]="chromeDir()"></div>
    <docx-configured-popups />
    <docx-configured-dialogs />
    <docx-image-insert-outlet />
    @if (editor()) {
      <docx-image-selection-overlay [container]="surface" [portal]="host" />
      <docx-snap-guides [container]="surface" />
    }
  `,
})
export class DocxEditorContentComponent {
  private readonly zone = inject(NgZone);
  private readonly isBrowser = isPlatformBrowser(inject(PLATFORM_ID));
  private readonly imageInsert = injectImageInsert();
  private readonly context = injectDocxEditorContext();
  /** @internal */
  protected readonly editor: Signal<DocxEditorInstance | null> = computed(
    () => this.context?.editor() ?? null
  );
  private readonly surface = viewChild.required<ElementRef<HTMLDivElement>>('surface');
  /** The overlay's containing block. @internal */
  protected readonly host: HTMLElement = inject(ElementRef).nativeElement;
  private attached: DocxEditorInstance | null = null;
  private readonly unsupported = inject(UnsupportedElementRegistry, { optional: true });

  /** @internal */
  protected readonly chromeDir: Signal<DocxEditorDirection | undefined> = injectChromeDir();

  constructor() {
    effect(() => {
      const editor = this.context?.editor() ?? null;
      const element = this.surface().nativeElement;
      if (!this.isBrowser) return;
      untracked(() => this.zone.runOutsideAngular(() => this.attach(editor, element)));
    });
    effect(() => {
      const element = this.surface().nativeElement;
      untracked(() => this.unsupported?.setContainer(element));
    });
    inject(DestroyRef).onDestroy(() => {
      this.unsupported?.setContainer(null);
      this.zone.runOutsideAngular(() => this.detach());
    });
  }

  /** A pasted picture file goes through the picture insert. @internal */
  protected onPaste(event: ClipboardEvent): void {
    const insert = this.imageInsert;
    const items = event.clipboardData;
    if (!insert || !items || !untracked(insert.isEnabled) || !hasImageFile(items)) return;
    // The engine lands the content of a paste that has more than a picture: Word on macOS puts
    // a rendered PNG beside copied text.
    if (clipboardPasteLandsContent(items)) return;
    event.preventDefault();
    void insert.insertFromDataTransfer(items);
  }

  /** @internal */
  protected onDrop(event: DragEvent): void {
    // A file dropped on the pages must not make the browser open it in place of the app.
    event.preventDefault();
    if (editorDropHandled(event) || !this.imageInsert) return;
    const transfer = event.dataTransfer;
    const editor = this.context?.editor();
    if (!transfer || !editor || !hasImageFile(transfer)) return;
    const at = editor.positionAtPoint(event.clientX, event.clientY);
    if (!at) return;
    const insert = this.imageInsert;
    this.zone.runOutsideAngular(() => {
      if (!editor.exec({ type: 'setSelection', range: { anchor: at, head: at } }).ok) return;
      editor.focus();
      void insert.insertFromDataTransfer(transfer, at);
    });
  }

  /** @internal */
  protected onDoubleClick(event: MouseEvent): void {
    // A double press on a chart opens the chart pane, as the Edit chart command does.
    const editor = this.context?.editor();
    if (editor && openChartPaneAt(editor, event)) event.preventDefault();
  }

  private attach(editor: DocxEditorInstance | null, element: HTMLDivElement): void {
    if (editor === this.attached) return;
    this.detach();
    if (!editor) return;
    this.attached = editor;
    try {
      editor.attach(element);
    } catch (error) {
      // A document that fails to open is a refusal on the snapshot, not a crash of the host.
      // Other errors are defects, so they continue to the caller.
      if (editor.snapshot().openFailure?.code !== 'open.failed') throw error;
      console.error('[docx-editor] The document failed to open.', error);
    }
    this.context?.setContentElement(element);
  }

  private detach(): void {
    const editor = this.attached;
    if (!editor) return;
    this.attached = null;
    // A destroyed engine has nothing to detach.
    if (untracked(() => this.context?.editor()) === editor) editor.detach();
    if (untracked(() => this.context?.contentElement()) === this.surface().nativeElement) {
      this.context?.setContentElement(null);
    }
  }
}

function hasImageFile(transfer: DataTransfer): boolean {
  return [...transfer.items].some((item) => item.kind === 'file' && item.type.startsWith('image/'));
}
