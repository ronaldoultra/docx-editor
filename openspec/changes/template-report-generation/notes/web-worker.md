# Web Worker

This file records the proof of task 5.1.

## Test

`examples/angular/e2e/report-worker.e2e.ts` clicks **PDF do relatório (worker)** in the Angular example. The page prepares the data of `sales-by-date.json` with `attachRows` and `groupRows`, and posts the template, the data, and the schema to a dedicated module worker (`examples/angular/src/app/report/report.worker.ts`). The worker calls `fillTemplate` and then `exportPdf`, and it transfers the DOCX and PDF bytes back.

The test checks these facts:

- The worker returns bytes that start with `%PDF-` and end with `%%EOF`.
- The page starts exactly one worker, and the worker has no `document` and no `window` global.
- The worker loads the packaged font faces from `/assets`, and the export reports no `standard-font-fallback` warning.
- The page paints animation frames while the worker runs. The longest gap between two frames is less than 500 ms.

## Build

The Angular builder bundles the worker from the `new Worker(new URL('./report.worker', import.meta.url), { type: 'module' })` expression. `angular.json` sets `webWorkerTsConfig` to `tsconfig.worker.json`, which uses the `WebWorker` library in place of `DOM`. The worker bundle is one file of about 4 MB, because it holds the template, layout, and PDF lanes and pdfkit.

## Findings

- `exportPdf` does not load HarfBuzz. It measures text with the fontkit faces that the PDF embeds (`pdf/pdf-measurer.ts`), so the worker requests no `harfbuzz.wasm`. The design risk "HarfBuzz or font loading fails inside a Web Worker" therefore applies only to font loading, and font loading works.
- The packaged face URLs come from `new URL('./assets/…', import.meta.url)`. The worker file is at the site root, as the page chunks are, so these URLs resolve to the `/assets` folder that `angular.json` copies.
- The fixture data gives a one-page report. The test does not use 5,000 products: on the main thread in Node.js, that size takes tens of seconds (see `performance.md`).

## Task 5.2: the PDF of a filled report

`packages/core/src/pdf/__tests__/export-pdf-report.test.ts` is the first PDF export test of `core`. It fills `template-sales-by-date.docx` with 6 dates of the fixture sales and checks these facts:

- `exportPdf` with a fixed measurer gives the same page count as the export session layout with the same measurer. The report has 3 pages.
- The layout of the filled report has no content control boundary and no `dx:` or `{{` text. The PDF painter draws only layout records, and it has no control chrome.
- With the packaged faces, the export reports no font warning. The template names `Calibri`, and its plan covers it.
- A template run in `Gotham` gets a substitute face and a `font-substituted` warning with `families: ['Gotham']`.

Before this task, `exportPdf` drew an unknown family with a substitute and reported nothing. The task adds the `font-substituted` code and the `families` field to `PdfExportWarning`. The painter reports a family only when it draws text in the substitute, so a layout probe does not count. Symbol-encoded families (`Symbol`, `Wingdings`) are not reported, because they draw their Unicode twins by design. The list holds at most 32 names of at most 64 characters, because the names come from the file.
