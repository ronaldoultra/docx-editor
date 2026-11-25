import { Directive, TemplateRef, inject } from '@angular/core';

/**
 * Custom content before the document title and menu bar inside `<docx-editor>`. It shows only
 * while `chrome` is `true`.
 *
 * @example
 * ```html
 * <docx-editor [document]="bytes()">
 *   <ng-template docxTitleBarLeft><img src="logo.svg" alt="App" /></ng-template>
 * </docx-editor>
 * ```
 *
 * @public
 */
@Directive({ selector: 'ng-template[docxTitleBarLeft]' })
export class DocxTitleBarLeftDirective {
  /** The projected template. */
  readonly template: TemplateRef<unknown> = inject(TemplateRef);
}

/**
 * Custom content after the document title and menu bar inside `<docx-editor>`. It shows only
 * while `chrome` is `true`.
 *
 * @example
 * ```html
 * <docx-editor [document]="bytes()">
 *   <ng-template docxTitleBarRight><button type="button">Share</button></ng-template>
 * </docx-editor>
 * ```
 *
 * @public
 */
@Directive({ selector: 'ng-template[docxTitleBarRight]' })
export class DocxTitleBarRightDirective {
  /** The projected template. */
  readonly template: TemplateRef<unknown> = inject(TemplateRef);
}
