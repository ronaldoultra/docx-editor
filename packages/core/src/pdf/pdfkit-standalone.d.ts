/// <reference types="pdfkit" />
// pdfkit's self-contained build: one file with its Node polyfills, fontkit and the standard
// font data. The same API as `pdfkit`, which @types/pdfkit declares.

declare module 'pdfkit/js/pdfkit.standalone.js' {
  const PDFDocument: PDFKit.PDFDocument;
  export default PDFDocument;
}
