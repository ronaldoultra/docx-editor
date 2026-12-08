import {
  Directive,
  Injectable,
  TemplateRef,
  inject,
  input,
  signal,
  type Signal,
} from '@angular/core';

/**
 * The context of a `docxMenuRows` template. `$implicit` closes the open menu, so a row can call
 * it after its action.
 *
 * @public
 */
export interface DocxMenuRowsContext {
  /** Close the open menu. */
  readonly $implicit: () => void;
}

/**
 * More rows for one menu of the menu bar in `<docx-editor>`. Put the template inside the editor.
 * The rows come after the packaged rows of the menu that `docxMenuRows` names, such as
 * `'format'` or `'insert'`, and they also show in the "⋯" menu. The template gets a function
 * that closes the menu.
 *
 * @example
 * ```html
 * <docx-editor [document]="bytes()">
 *   <ng-template docxMenuRows="format" let-close>
 *     <button docxMenuRow="host.grid" [active]="grid()" (activate)="toggleGrid(); close()">
 *       Grid
 *     </button>
 *   </ng-template>
 * </docx-editor>
 * ```
 *
 * @public
 */
@Directive({ selector: 'ng-template[docxMenuRows]' })
export class DocxMenuRowsDirective {
  /** The id of the menu that gets the rows, such as `'format'`. */
  readonly docxMenuRows = input.required<string>();

  /** The rows. */
  readonly template: TemplateRef<DocxMenuRowsContext> = inject(TemplateRef);

  /** @internal */
  static ngTemplateContextGuard(
    _directive: DocxMenuRowsDirective,
    _context: unknown
  ): _context is DocxMenuRowsContext {
    return true;
  }
}

/**
 * The `docxMenuRows` templates of one `<docx-editor>`. The editor provides it, and each menu of
 * its bar reads the templates for its own id.
 *
 * @internal
 */
@Injectable()
export class DocxMenuHostRows {
  private readonly source = signal<Signal<readonly DocxMenuRowsDirective[]> | null>(null);

  /** Read the templates from the editor's content children. */
  connect(rows: Signal<readonly DocxMenuRowsDirective[]>): void {
    this.source.set(rows);
  }

  /** The templates for one menu id. */
  rowsFor(menu: string): readonly DocxMenuRowsDirective[] {
    const rows = this.source()?.() ?? [];
    return rows.filter((row) => row.docxMenuRows() === menu);
  }
}
