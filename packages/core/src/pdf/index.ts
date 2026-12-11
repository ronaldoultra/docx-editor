// `@docx-editor.dev/core/pdf`: DOCX to PDF with pdfkit, in browsers and in Node.js.
//
// No entry imports this lane statically. The editor loads it with `import()` the first time
// the user exports, so pdfkit stays out of the editor's own bundle.

export {
  exportPdf,
  PdfExportError,
  type ExportPdfOptions,
  type ExportPdfResult,
} from './export-pdf.ts';
export type { PdfFontFace } from './pdf-fonts.ts';
export type { PdfExportWarning } from './pdf-paint-context.ts';
