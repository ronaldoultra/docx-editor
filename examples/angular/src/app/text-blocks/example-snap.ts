import type { DocxEditorSnapOptions } from '@docx-editor.dev/angular';

/**
 * The snap options of the example: the defaults plus a 12-column grid with a 12 pt gutter, so
 * the user can build a page from text blocks.
 */
export const EXAMPLE_SNAP: DocxEditorSnapOptions = {
  columnGrid: { columns: 12, gutterPt: 12 },
};
