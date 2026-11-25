import { ChangeDetectionStrategy, Component, computed, signal, viewChild } from '@angular/core';
import {
  DocxEditorComponent,
  DocxEditorContentControlWidgetComponent,
  DocxEditorInvalidTextFormFieldDialogComponent,
  type DocumentChange,
  type DocxEditorColorMode,
  type DocxEditorMenuOptions,
  type DocxEditorPopups,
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
import { ptBR, type Translations } from '@docx-editor.dev/core/i18n';
import { ComposedEditorComponent } from './composed/composed-editor.component';
import { EXAMPLE_REVIEW_MODULE } from './review-module';
import { SAMPLE_TEXT_BLOCKS, SAMPLE_TEXT_BOX_STYLE } from './text-blocks/sample-text-blocks';

const DOCX_MIME = 'application/vnd.openxmlformats-officedocument.wordprocessingml.document';

/** `packaged` shows `<docx-editor>`. `composed` shows the composition API. */
type Variant = 'packaged' | 'composed';

@Component({
  selector: 'app-root',
  imports: [DocxEditorComponent, ComposedEditorComponent],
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
        </select>
      </label>
      <button type="button" [disabled]="!bytes() || saving()" (click)="save()">Salvar</button>
      <button type="button" [disabled]="!bytes()" (click)="close()">Fechar</button>
      <span class="status" data-testid="status">{{ status() }}</span>
    </div>
    @if (variant() === 'packaged') {
      <div class="options">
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
      <div class="options" data-testid="text-block-host">
        <label>
          Nome do bloco
          <input
            type="text"
            data-testid="text-block-name"
            [value]="blockName()"
            (input)="blockName.set(text($event))"
          />
        </label>
        <label>
          Texto
          <input
            type="text"
            data-testid="text-block-text"
            placeholder="Use \\n para quebrar linhas"
            [value]="blockText()"
            (input)="blockText.set(text($event))"
          />
        </label>
        <button
          type="button"
          [disabled]="!blockName().trim() || !blockText().trim()"
          (click)="addBlock()"
        >
          Adicionar bloco
        </button>
        <button
          type="button"
          data-testid="text-block-capture"
          [disabled]="!bytes()"
          (mousedown)="$event.preventDefault()"
          (click)="captureSelection()"
        >
          Criar bloco da seleção
        </button>
        <span class="status" data-testid="text-block-status">{{ blockStatus() }}</span>
      </div>
    }
    @if (bytes(); as document) {
      @if (variant() === 'packaged') {
        <docx-editor
          [document]="document"
          [author]="author() || undefined"
          [colorMode]="colorMode()"
          [fonts]="fonts"
          [i18n]="catalog"
          [locale]="'pt-BR'"
          [menu]="menuOptions"
          [modules]="modules"
          [popups]="popups"
          [revisionMarkup]="revisionMarkup()"
          [reviewDisplayMode]="'all-markup'"
          [textBlocks]="{ blocks: textBlocks(), defaultOpen: true, textBoxStyle: textBoxStyle }"
          [title]="fileName()"
          (titleChange)="onTitleChange($event)"
          (revisionMarkupChange)="onRevisionMarkupChange($event)"
          (change)="onChange($event)"
          (openFailure)="lastSource.set('falha ao abrir')"
          (textBlockInsert)="onTextBlockInsert($event)"
        />
      } @else {
        <app-composed-editor
          [document]="document"
          [textBlocks]="textBlocks()"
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
  protected readonly variant = signal<Variant>(
    new URLSearchParams(location.search).has('composed') ? 'composed' : 'packaged'
  );
  protected readonly author = signal('Exemplo Angular');
  protected readonly colorMode = signal<DocxEditorColorMode>('dark');
  protected readonly catalog: Translations = ptBR;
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
  protected readonly saving = signal(false);
  protected readonly changes = signal(0);
  protected readonly lastSource = signal('');
  protected readonly ready = signal(false);
  /** The host owns its blocks. A new array updates the cards and keeps the engine. */
  protected readonly textBlocks = signal<readonly DocxTextBlock[]>(SAMPLE_TEXT_BLOCKS);
  /** The default fill and outline of a text box from the text-blocks pane. */
  protected readonly textBoxStyle = SAMPLE_TEXT_BOX_STYLE;
  protected readonly blockName = signal('');
  protected readonly blockText = signal('');
  protected readonly blockStatus = signal('');
  private nextBlockId = 1;

  private readonly packaged = viewChild(DocxEditorComponent);
  private readonly composed = viewChild(ComposedEditorComponent);
  private readonly zone = 'Zone' in globalThis ? 'com zone.js' : 'sem zone.js';

  protected readonly status = computed(() => {
    const parts = [this.zone, `${this.changes()} alterações`];
    if (this.lastSource()) parts.push(`última: ${this.lastSource()}`);
    if (this.variant() === 'composed' && this.ready()) parts.push('pronto');
    return parts.join(' · ');
  });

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

  /** Adds a block from the host form. A literal `\n` in the text starts a new paragraph. */
  protected addBlock() {
    const name = this.blockName().trim();
    const text = this.blockText().replaceAll('\\n', '\n').trim();
    if (!name || !text) return;
    this.textBlocks.update((blocks) => [
      ...blocks,
      { id: `host-${this.nextBlockId++}`, name, text, category: 'Meus blocos' },
    ]);
    this.blockName.set('');
    this.blockText.set('');
    this.blockStatus.set(`bloco adicionado: ${name}`);
  }

  /** Stores the selected text of the document as a new host block. */
  protected captureSelection() {
    const name = this.blockName().trim() || `Seleção ${this.nextBlockId}`;
    const block = this.packaged()?.captureTextBlockFromSelection(name, { category: 'Meus blocos' });
    if (!block) {
      this.blockStatus.set('selecione um texto no documento');
      return;
    }
    this.textBlocks.update((blocks) => [...blocks, { ...block, id: `host-${this.nextBlockId++}` }]);
    this.blockName.set('');
    this.blockStatus.set(`bloco adicionado: ${block.name}`);
  }

  protected onTextBlockInsert(event: DocxTextBlockInsertEvent) {
    this.blockStatus.set(
      event.result.ok
        ? `bloco inserido: ${event.block.name}`
        : `bloco recusado: ${event.block.name} (${event.result.reason ?? 'sem motivo'})`
    );
  }

  protected onChange(change: DocumentChange) {
    this.changes.update((count) => count + 1);
    this.lastSource.set(change.source ?? 'edição');
  }

  protected async save() {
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
