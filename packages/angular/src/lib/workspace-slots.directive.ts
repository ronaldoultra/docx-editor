import { Directive, TemplateRef, inject } from '@angular/core';

/**
 * A host pane before the pages inside `<docx-editor>`: at the start edge of the workspace, below
 * the toolbar. It shows only while `chrome` is `true`, and it follows the chrome direction, so in
 * a right-to-left interface it shows at the right. The pane renders with the injector of the
 * editor, so it can call `injectDocxEditor()` and the other `inject...()` functions.
 *
 * @example
 * ```html
 * <docx-editor [document]="bytes()">
 *   <ng-template docxWorkspaceStart><app-outline-pane /></ng-template>
 * </docx-editor>
 * ```
 *
 * @public
 */
@Directive({ selector: 'ng-template[docxWorkspaceStart]' })
export class DocxWorkspaceStartDirective {
  /** The projected template. */
  readonly template: TemplateRef<unknown> = inject(TemplateRef);
}

/**
 * A host pane after the pages inside `<docx-editor>`: at the end edge of the workspace, below
 * the toolbar. It shows only while `chrome` is `true`, and it follows the chrome direction, so in
 * a right-to-left interface it shows at the left. The pane renders with the injector of the
 * editor, so it can call `injectDocxEditor()` and the other `inject...()` functions.
 *
 * @example
 * ```html
 * <docx-editor [document]="bytes()">
 *   <ng-template docxWorkspaceEnd><app-properties-pane /></ng-template>
 * </docx-editor>
 * ```
 *
 * @public
 */
@Directive({ selector: 'ng-template[docxWorkspaceEnd]' })
export class DocxWorkspaceEndDirective {
  /** The projected template. */
  readonly template: TemplateRef<unknown> = inject(TemplateRef);
}
