import { Injectable, InjectionToken, NgZone, inject } from '@angular/core';
import type {
  DocxEditorInstance,
  RevisionAuthorStyle,
  RevisionStyles,
} from '@docx-editor.dev/core/editor';

/**
 * The revision style declarations of one root (`docx-editor-author-style` and
 * `docx-editor-color-by-change-type`), and the scheme that they give the engine. Author
 * declarations keep their mount order: for one author, the last declaration wins.
 *
 * @internal
 */
@Injectable()
export class RevisionStyleRegistry {
  private readonly zone = inject(NgZone, { optional: true });
  private readonly schemes = new Set<symbol>();
  private readonly entries = new Map<symbol, { author: string; style: RevisionAuthorStyle }>();
  private readonly ranks = new Map<symbol, number>();
  private nextRank = 0;
  private editor: DocxEditorInstance | null = null;
  private overriding = false;
  private written: string | null = null;
  private scheduled = false;

  /** Add a declaration that colors the changes by their kind. */
  registerScheme(id: symbol): void {
    this.schemes.add(id);
    this.apply();
  }

  /** Add or replace the style of one author. A replaced style keeps its rank. */
  register(id: symbol, author: string, style: RevisionAuthorStyle): void {
    if (!this.ranks.has(id)) this.ranks.set(id, this.nextRank++);
    this.entries.set(id, { author, style });
    this.apply();
  }

  /** Remove a declaration. */
  unregister(id: symbol): void {
    const removed = this.schemes.delete(id) || this.entries.delete(id);
    if (removed) this.apply();
  }

  /** Give the scheme to this engine, now and after each change. `null` disconnects. */
  connect(editor: DocxEditorInstance | null): void {
    this.editor = editor;
    const seeded = this.current();
    this.overriding = editor !== null && seeded !== undefined;
    this.written = editor === null ? null : schemeKey(seeded);
    this.apply();
  }

  /** The scheme of the declarations, or `undefined` when there is no declaration. */
  current(): RevisionStyles | undefined {
    if (this.schemes.size === 0 && this.entries.size === 0) return undefined;
    if (this.entries.size === 0) return 'kind';
    const authors: Record<string, RevisionAuthorStyle> = Object.create(null);
    const ordered = [...this.entries].sort(
      (a, b) => (this.ranks.get(a[0]) ?? 0) - (this.ranks.get(b[0]) ?? 0)
    );
    for (const [, { author, style }] of ordered) authors[author] = style;
    return { authors, others: this.schemes.size > 0 ? 'kind' : 'author' };
  }

  // One write per microtask, so a template that mounts many declarations repaints once.
  private apply(): void {
    if (!this.editor || this.scheduled) return;
    this.scheduled = true;
    queueMicrotask(() => {
      this.scheduled = false;
      if (this.zone) this.zone.runOutsideAngular(() => this.flush());
      else this.flush();
    });
  }

  private flush(): void {
    const editor = this.editor;
    if (!editor) return;
    const styles = this.current();
    const key = schemeKey(styles);
    if (key === this.written) return;
    if (styles === undefined) {
      // The last declaration left: give the engine back its default scheme.
      if (this.overriding) {
        editor.setRevisionStyles('author');
        this.overriding = false;
        this.written = key;
      }
      return;
    }
    editor.setRevisionStyles(styles);
    this.overriding = true;
    this.written = key;
  }
}

/**
 * The registry of `<docx-editor>`, so the root inside it shares the registry with the
 * declarations in the element's content.
 *
 * @internal
 */
export const PACKAGED_REVISION_STYLE_REGISTRY = new InjectionToken<RevisionStyleRegistry>(
  'docx-packaged-revision-style-registry'
);

function schemeKey(styles: RevisionStyles | undefined): string {
  if (styles === undefined) return 'none';
  if (typeof styles === 'string') return styles;
  const authors = Object.entries(styles.authors)
    .map(([author, style]) => `${author}\u0000${JSON.stringify(style)}`)
    .sort();
  return `${styles.others ?? 'kind'}\u0001${authors.join('\u0001')}`;
}
