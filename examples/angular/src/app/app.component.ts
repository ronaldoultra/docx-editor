import { ChangeDetectionStrategy, Component, computed, signal, viewChild } from '@angular/core';
import {
  DocxEditorComponent,
  DocxEditorContentControlWidgetComponent,
  DocxEditorInvalidTextFormFieldDialogComponent,
  type DocumentChange,
  type DocxBrand,
  type DocxEditorColorMode,
  type DocxEditorMenuOptions,
  type DocxEditorPopups,
  type DocxEditorSnapOptions,
  type DocxTextBlock,
  type DocxTextBlockInsertEvent,
} from '@docx-editor.dev/angular';
import {
  blankDocumentBytes,
  type ResolvedRevisionMarkup,
  type RevisionMarkupMark,
  type RevisionMarkupOptions,
} from '@docx-editor.dev/core/editor';
import { packagedFonts } from '@docx-editor.dev/core/fonts';
import { SAMPLE_BRANDS, loadSampleBrands } from './brands/sample-brands';
import { ComposedEditorComponent } from './composed/composed-editor.component';
import { ReportDesignerPageComponent } from './report/report-designer-page.component';
import { ReportWorkerProbeComponent } from './report/report-worker-probe.component';
import { SalesReportComponent } from './report/sales-report.component';
import { SAMPLE_KEYWORDS } from './keywords/sample-keywords';
import { EXAMPLE_REVIEW_MODULE } from './review-module';
import { EXAMPLE_SNAP } from './text-blocks/example-snap';
import { SAMPLE_TEXT_BLOCKS } from './text-blocks/sample-text-blocks';

const DOCX_MIME = 'application/vnd.openxmlformats-officedocument.wordprocessingml.document';

/**
 * `packaged` shows `<docx-editor>`. `composed` shows the composition API. `report` shows the
 * "Sales by date" report example. `designer` shows the report template designer.
 */
type Variant = 'packaged' | 'composed' | 'report' | 'designer';

function startVariant(): Variant {
  const query = new URLSearchParams(location.search);
  if (query.has('report')) return 'report';
  if (query.has('designer')) return 'designer';
  return query.has('composed') ? 'composed' : 'packaged';
}

@Component({
  selector: 'app-root',
  imports: [
    DocxEditorComponent,
    ComposedEditorComponent,
    ReportDesignerPageComponent,
    ReportWorkerProbeComponent,
    SalesReportComponent,
  ],
  changeDetection: ChangeDetectionStrategy.OnPush,
  template: `
    <div class="toolbar">
      <button type="button" (click)="newDocument()">Novo documento</button>
      <input
        type="file"
        accept=".docx,${DOCX_MIME}"
        aria-label="Abrir arquivo .docx"
        (change)="open($event)"
      />
      <label>
        Variante
        <select data-testid="variant" (change)="setVariant($event)">
          <option value="packaged" [selected]="variant() === 'packaged'">
            Componente &lt;docx-editor&gt;
          </option>
          <option value="composed" [selected]="variant() === 'composed'">API de composição</option>
          <option value="report" [selected]="variant() === 'report'">Relatório de vendas</option>
          <option value="designer" [selected]="variant() === 'designer'">
            Designer de relatório
          </option>
        </select>
      </label>
      <button type="button" [disabled]="!fileEditor() || saving()" (click)="save()">Salvar</button>
      <button type="button" [disabled]="!fileEditor()" (click)="close()">Fechar</button>
      <span class="status" data-testid="status">{{ status() }}</span>
      <app-report-worker-probe />
    </div>
    @if (variant() === 'packaged') {
      <div class="options">
        <label>
          Cliente
          <select data-testid="client" (change)="setClient($event)">
            <option value="" [selected]="client() === null">Nenhum</option>
            @for (brand of brands(); track brand.id) {
              <option [value]="brand.id" [selected]="client() === brand.id">
                {{ brand.name }}
              </option>
            }
          </select>
        </label>
        <label>
          Autor
          <input type="text" [value]="author()" (change)="author.set(text($event))" />
        </label>
        <label>
          Marca de inserção
          <select data-testid="packaged-insertion-mark" (change)="setInsertionMark(pick($event))">
            <option value="underline" [selected]="insertionMark() === 'underline'">
              Sublinhado
            </option>
            <option value="bold" [selected]="insertionMark() === 'bold'">Negrito</option>
            <option value="doubleUnderline" [selected]="insertionMark() === 'doubleUnderline'">
              Sublinhado duplo
            </option>
          </select>
        </label>
        <label>
          Tema
          <select data-testid="packaged-theme" (change)="colorMode.set(pick($event))">
            <option value="dark" [selected]="colorMode() === 'dark'">Escuro</option>
            <option value="light" [selected]="colorMode() === 'light'">Claro</option>
            <option value="system" [selected]="colorMode() === 'system'">Sistema</option>
          </select>
        </label>
      </div>
    }
    @if (variant() === 'report') {
      <app-sales-report />
    } @else if (variant() === 'designer') {
      <app-report-designer-page [(colorMode)]="colorMode" />
    } @else if (bytes(); as document) {
      @if (variant() === 'packaged') {
        <docx-editor
          [document]="document"
          [author]="author() || undefined"
          [colorMode]="colorMode()"
          [fonts]="fonts"
          [menu]="menuOptions"
          [modules]="modules"
          [popups]="popups"
          [keywords]="keywords"
          [brand]="{ brands: brands(), active: client(), picker: true }"
          (brandActiveChange)="client.set($event)"
          [snap]="snap"
          [revisionMarkup]="revisionMarkup()"
          [reviewDisplayMode]="'all-markup'"
          [textBlocks]="{
            blocks: textBlocks,
            textBoxStyleControls: true,
            creatable: true,
          }"
          [title]="fileName()"
          (titleChange)="onTitleChange($event)"
          (revisionMarkupChange)="onRevisionMarkupChange($event)"
          (change)="onChange($event)"
          (openFailure)="lastSource.set('falha ao abrir')"
        />
      } @else {
        <app-composed-editor
          [document]="document"
          [textBlocks]="textBlocks"
          (ready)="ready.set(true)"
          (change)="onChange($event)"
        />
      }
    } @else {
      <div class="empty">Escolha um arquivo .docx ou clique em Novo documento.</div>
    }
  `,
})
export class AppComponent {
  protected readonly bytes = signal<ArrayBuffer | null>(null);
  protected readonly fileName = signal('documento.docx');
  protected readonly variant = signal<Variant>(startVariant());
  /** True when an editor shows the open file. The report pages have their own downloads. */
  protected readonly fileEditor = computed(
    () => !!this.bytes() && this.variant() !== 'report' && this.variant() !== 'designer'
  );
  protected readonly author = signal('Exemplo Angular');
  protected readonly colorMode = signal<DocxEditorColorMode>('dark');
  /** Packaged metric-compatible substitutes for Word's default font families. */
  protected readonly fonts = packagedFonts();
  /** Construction-time input: one array for the life of the app, so the engine stays. */
  protected readonly modules = [EXAMPLE_REVIEW_MODULE];
  /** Enables the packaged Angular content-control widgets and invalid form-field dialog. */
  protected readonly popups: DocxEditorPopups = {
    contentControlWidget: DocxEditorContentControlWidgetComponent,
    contentControlCheckbox: DocxEditorContentControlWidgetComponent,
    contentControlPicture: DocxEditorContentControlWidgetComponent,
    invalidTextFormField: DocxEditorInvalidTextFormFieldDialogComponent,
  };
  protected readonly menuOptions: DocxEditorMenuOptions = {
    onOpenFile: (file) => {
      this.fileName.set(file.name);
      this.changes.set(0);
    },
  };
  protected readonly insertionMark = signal<RevisionMarkupMark>('underline');
  /** Kept in sync with both the dropdown and the Track changes options dialog. */
  protected readonly revisionMarkup = signal<RevisionMarkupOptions>({
    insertions: { mark: 'underline' },
  });
  /** The client standards. The logos load at start; until then the brands have no logo. */
  protected readonly brands = signal<readonly DocxBrand[]>(SAMPLE_BRANDS);
  /**
   * The id of the selected client standard, or `null`. **Novo documento** opens with it, and a
   * change applies it to the open document as one undo step.
   */
  protected readonly client = signal<string | null>(null);
  protected readonly saving = signal(false);
  protected readonly changes = signal(0);
  protected readonly lastSource = signal('');
  protected readonly ready = signal(false);
  /** Snapping with a 12-column grid and a 12 pt gutter, to build a page from blocks. */
  protected readonly snap: DocxEditorSnapOptions = EXAMPLE_SNAP;
  /** The keywords pane, filled from a sample service record. Insert > Keywords opens it. */
  protected readonly keywords = SAMPLE_KEYWORDS;
  /**
   * The blocks that the host loads. A real host reads them from its back end. The pane keeps the
   * blocks that the user creates in it, and `textBlockCreate` gives each one to the host.
   */
  protected readonly textBlocks: readonly DocxTextBlock[] = SAMPLE_TEXT_BLOCKS;

  private readonly packaged = viewChild(DocxEditorComponent);
  private readonly composed = viewChild(ComposedEditorComponent);
  private readonly zone = 'Zone' in globalThis ? 'com zone.js' : 'sem zone.js';

  protected readonly status = computed(() => {
    const parts = [this.zone, `${this.changes()} alterações`];
    if (this.lastSource()) parts.push(`última: ${this.lastSource()}`);
    if (this.variant() === 'composed' && this.ready()) parts.push('pronto');
    return parts.join(' · ');
  });

  constructor() {
    void loadSampleBrands().then((brands) => this.brands.set(brands));
  }

  protected setClient(event: Event) {
    this.client.set((event.target as HTMLSelectElement).value || null);
  }

  /** Opens a fresh blank DOCX so every editor feature works without uploading a file first. */
  protected newDocument() {
    this.fileName.set('documento.docx');
    this.changes.set(0);
    const created = blankDocumentBytes();
    const copy = new Uint8Array(created.byteLength);
    copy.set(created);
    this.bytes.set(copy.buffer);
  }

  protected async open(event: Event) {
    const input = event.target as HTMLInputElement;
    const file = input.files?.[0];
    if (!file) return;
    this.fileName.set(file.name);
    this.changes.set(0);
    this.bytes.set(await file.arrayBuffer());
    input.value = '';
  }

  /** Removes the editor from the page, which destroys the component and its engine. */
  protected close() {
    this.bytes.set(null);
    this.reset();
  }

  /** The other variant creates a new engine for the same file. */
  protected setVariant(event: Event) {
    this.variant.set((event.target as HTMLSelectElement).value as Variant);
    this.reset();
  }

  protected setInsertionMark(mark: RevisionMarkupMark) {
    this.insertionMark.set(mark);
    this.revisionMarkup.update((current) => ({
      ...current,
      insertions: { ...current.insertions, mark },
    }));
  }

  protected onRevisionMarkupChange(resolved: ResolvedRevisionMarkup) {
    this.revisionMarkup.set(resolved);
    this.insertionMark.set(resolved.insertions.mark);
  }

  protected onTitleChange(next: string | undefined) {
    if (next !== undefined) this.fileName.set(next);
  }

  protected pick<T extends string>(event: Event): T {
    return (event.target as HTMLSelectElement).value as T;
  }

  protected text(event: Event): string {
    return (event.target as HTMLInputElement).value;
  }

  protected onChange(change: DocumentChange) {
    this.changes.update((count) => count + 1);
    this.lastSource.set(change.source ?? 'edição');
  }

  protected async save() {
    if (!this.fileEditor()) return;
    const editor = this.variant() === 'packaged' ? this.packaged() : this.composed();
    if (!editor) return;
    this.saving.set(true);
    try {
      const buffer = await editor.save();
      const url = URL.createObjectURL(new Blob([buffer], { type: DOCX_MIME }));
      const link = document.createElement('a');
      link.href = url;
      const name = this.fileName().trim() || 'documento.docx';
      link.download = name.toLowerCase().endsWith('.docx') ? name : `${name}.docx`;
      document.body.append(link);
      link.click();
      link.remove();
      setTimeout(() => URL.revokeObjectURL(url), 1000);
    } finally {
      this.saving.set(false);
    }
  }

  private reset() {
    this.changes.set(0);
    this.lastSource.set('');
    this.ready.set(false);
  }
}
