import {
  ChangeDetectionStrategy,
  Component,
  NgZone,
  computed,
  effect,
  inject,
  input,
  signal,
  untracked,
} from '@angular/core';
import {
  findDocxKeywords,
  insertDocxKeyword,
  replaceDocxKeywords,
  type DocxKeywordMatch,
} from '@docx-editor.dev/angular';
import type { HighlightRange } from '@docx-editor.dev/core/contracts/editor';
import type { DocxEditorInstance } from '@docx-editor.dev/core/editor';

/** The highlight set of the panel. */
const HIGHLIGHT_SET = 'keywordsPanel';

/** Sample keys for the quick-insert buttons. */
const SAMPLE_KEYS = ['person', 'company', 'date'] as const;

interface KeywordRow {
  readonly key: string;
  readonly matches: readonly DocxKeywordMatch[];
}

/** One range that covers the whole placeholder, for `selectMatch`. */
function wholeRange(match: DocxKeywordMatch): HighlightRange | null {
  const first = match.ranges[0];
  const last = match.ranges[match.ranges.length - 1];
  if (!first || !last) return null;
  if (match.ranges.length === 1) return first;
  return {
    blockId: first.blockId,
    start: first.start,
    length: last.start + last.length - first.start,
  };
}

/**
 * The "Palavras-chave" panel: lists the placeholders of the open document, such as
 * `{{ person }}`, takes a value for each key, and replaces them in one undo step.
 */
@Component({
  selector: 'app-keywords-panel',
  changeDetection: ChangeDetectionStrategy.OnPush,
  styles: `
    :host {
      display: flex;
      flex-direction: column;
      gap: 12px;
      width: 280px;
      flex: 0 0 auto;
      padding: 12px;
      overflow-y: auto;
      border-left: 1px solid #d0d0d0;
      background: #f6f6f6;
      font-size: 13px;
    }
    h2 {
      margin: 0;
      font-size: 15px;
    }
    h3 {
      margin: 0 0 6px;
      font-size: 13px;
    }
    .row {
      display: grid;
      grid-template-columns: 1fr auto;
      gap: 4px 6px;
      margin-bottom: 10px;
    }
    .row input {
      grid-column: 1 / -1;
    }
    code {
      font-size: 12px;
    }
    .buttons {
      display: flex;
      flex-wrap: wrap;
      gap: 6px;
    }
    .muted {
      color: #555;
    }
  `,
  template: `
    <h2>Palavras-chave</h2>

    <section>
      <h3>Inserir no cursor</h3>
      <div class="buttons">
        @for (key of sampleKeys; track key) {
          <button
            type="button"
            [disabled]="!editable()"
            (mousedown)="$event.preventDefault()"
            (click)="insert(key)"
          >
            {{ placeholder(key) }}
          </button>
        }
      </div>
    </section>

    <label>
      <input
        type="checkbox"
        data-testid="keywords-highlight"
        [checked]="highlight()"
        (change)="highlight.set(checked($event))"
      />
      Destacar no documento
    </label>

    <section data-testid="keywords-list">
      <h3>Encontradas no documento</h3>
      @for (row of rows(); track row.key) {
        <div class="row" [attr.data-keyword]="row.key">
          <code>{{ placeholder(row.key) }}</code>
          <span class="muted">{{ row.matches.length }}×</span>
          <input
            type="text"
            [attr.aria-label]="'Valor de ' + row.key"
            [value]="values().get(row.key) ?? ''"
            (input)="setValue(row.key, text($event))"
          />
          <button
            type="button"
            [attr.aria-label]="'Ir para ' + row.key"
            (mousedown)="$event.preventDefault()"
            (click)="jump(row)"
          >
            Ir para a próxima
          </button>
        </div>
      } @empty {
        <p class="muted">Nenhuma palavra-chave no documento.</p>
      }
    </section>

    <button type="button" [disabled]="!canReplace()" (click)="replace()">
      Substituir palavras-chave
    </button>
    @if (summary(); as text) {
      <p class="muted" data-testid="keywords-summary" role="status">{{ text }}</p>
    }
  `,
})
export class KeywordsPanelComponent {
  /** The engine of the editor beside the panel, or `null` before it exists. */
  readonly editor = input<DocxEditorInstance | null>(null);

  protected readonly sampleKeys = SAMPLE_KEYS;
  protected readonly highlight = signal(true);
  protected readonly values = signal<ReadonlyMap<string, string>>(new Map());
  protected readonly summary = signal('');
  protected readonly editable = signal(false);
  private readonly matches = signal<readonly DocxKeywordMatch[]>([]);
  private readonly zone = inject(NgZone);
  /** The index of the last match each key jumped to. */
  private readonly jumps = new Map<string, number>();

  protected readonly rows = computed<readonly KeywordRow[]>(() => {
    const byKey = new Map<string, DocxKeywordMatch[]>();
    for (const match of this.matches()) {
      const list = byKey.get(match.key);
      if (list) list.push(match);
      else byKey.set(match.key, [match]);
    }
    return [...byKey].map(([key, matches]) => ({ key, matches }));
  });

  protected readonly canReplace = computed(() => {
    const values = this.values();
    return this.editable() && this.rows().some((row) => (values.get(row.key) ?? '').length > 0);
  });

  constructor() {
    // Scan again after each change that the engine commits.
    effect((onCleanup) => {
      const editor = this.editor();
      untracked(() => {
        this.summary.set('');
        this.jumps.clear();
        if (!editor) {
          this.matches.set([]);
          this.editable.set(false);
          return;
        }
        this.scan(editor);
        const off = this.zone.runOutsideAngular(() => editor.on('change', () => this.scan(editor)));
        onCleanup(off);
      });
    });

    // Mark the placeholders while the checkbox is on.
    effect((onCleanup) => {
      const editor = this.editor();
      if (!editor) return;
      const ranges = this.highlight() ? this.matches().flatMap((match) => match.ranges) : [];
      untracked(() => {
        if (ranges.length > 0) editor.setHighlights(HIGHLIGHT_SET, ranges);
        else editor.clearHighlights(HIGHLIGHT_SET);
      });
      // Also runs on destroy, so the marks never outlive the panel.
      onCleanup(() => editor.clearHighlights(HIGHLIGHT_SET));
    });
  }

  protected placeholder(key: string): string {
    return `{{ ${key} }}`;
  }

  protected setValue(key: string, value: string): void {
    this.values.update((current) => new Map(current).set(key, value));
  }

  protected insert(key: string): void {
    const editor = this.editor();
    if (!editor) return;
    const inserted = this.zone.runOutsideAngular(() => insertDocxKeyword(editor, key));
    if (!inserted) this.summary.set('Não foi possível inserir: coloque o cursor no documento.');
  }

  /** Select the next occurrence of the key, and show its page. */
  protected jump(row: KeywordRow): void {
    const editor = this.editor();
    if (!editor || row.matches.length === 0) return;
    const index = ((this.jumps.get(row.key) ?? -1) + 1) % row.matches.length;
    this.jumps.set(row.key, index);
    const range = wholeRange(row.matches[index]!);
    if (range) this.zone.runOutsideAngular(() => editor.selectMatch(range));
  }

  protected replace(): void {
    const editor = this.editor();
    if (!editor) return;
    // Only filled values count: an empty field keeps its placeholder.
    const values = new Map([...this.values()].filter(([, value]) => value.length > 0));
    const outcome = this.zone.runOutsideAngular(() => replaceDocxKeywords(editor, values));
    const parts = [`${outcome.replaced} substituídas`];
    if (outcome.skipped > 0) parts.push(`${outcome.skipped} ignoradas`);
    if (outcome.missingKeys.length > 0) parts.push(`sem valor: ${outcome.missingKeys.join(', ')}`);
    this.summary.set(parts.join(' · '));
    this.scan(editor);
  }

  protected checked(event: Event): boolean {
    return (event.target as HTMLInputElement).checked;
  }

  protected text(event: Event): string {
    return (event.target as HTMLInputElement).value;
  }

  private scan(editor: DocxEditorInstance): void {
    const found = this.zone.runOutsideAngular(() => findDocxKeywords(editor));
    const editable = editor.snapshot().editable;
    this.zone.run(() => {
      this.matches.set(found);
      this.editable.set(editable);
    });
  }
}
