#!/usr/bin/env node
// Benchmark of live template validation (`report-template-designer` task 3.7, design D5).
//
// The script fills `template-sales-by-date.docx` with fictional sales and `markers: 'keep'`, so
// the filled report is a large template that still holds every `dx:` control. It opens the
// report in a tree session and times the designer facade on it, as the designer runs after an
// edit: one text edit, then `validateOpenTemplate` with the schema, then `templateMarkers`.
// With `--pdf`, it also exports the report once to count its pages.
//
// With `--budget`, it checks the cost limit of `report-designer-priorities` ("Validation cost"):
// it measures the two reference reports, 200 sales (15 pages) and 4,100 sales (300 pages), in
// place of `--sales`, and exits with code 1 when the median validation after an edit is above
// 50 ms or 100 ms.
//
// It reads `@docx-editor.dev/core` from `packages/core/dist`, so run `bun run build:packages`
// first. Run it with Node.js:
//
//   node scripts/benchmark-template-validation.mjs [--sales 4100] [--products 3] [--days 25]
//     [--runs 10] [--pdf] [--budget]

import { readFileSync } from 'node:fs';
import { performance } from 'node:perf_hooks';
import { parseArgs } from 'node:util';
import { flatSalesData, prepareSalesData } from './report-benchmark-data.mjs';

const ROOT = new URL('../', import.meta.url);
const FIXTURES = new URL('packages/core/src/template/__tests__/fixtures/', ROOT);

const { values: args } = parseArgs({
  options: {
    sales: { type: 'string', default: '4100' },
    products: { type: 'string', default: '3' },
    days: { type: 'string', default: '25' },
    runs: { type: 'string', default: '10' },
    pdf: { type: 'boolean', default: false },
    budget: { type: 'boolean', default: false },
  },
});

function positive(name) {
  const value = Number(args[name]);
  if (!Number.isSafeInteger(value) || value < 1)
    throw new Error(`--${name} must be a positive integer`);
  return value;
}

const SALES = positive('sales');
const PRODUCTS = positive('products');
const DAYS = positive('days');
const RUNS = positive('runs');

const dist = (entry) => new URL(`packages/core/dist/${entry}`, ROOT).href;
const templateLane = await import(dist('template.js'));
const { openTreeSession } = await import(dist('binding.js'));
const { createTemplateDesigner } = await import(dist('editor.js'));

const template = new Uint8Array(readFileSync(new URL('template-sales-by-date.docx', FIXTURES)));
const schema = JSON.parse(readFileSync(new URL('sales-by-date.schema.json', FIXTURES), 'utf8'));
const median = (values) => [...values].sort((a, b) => a - b)[Math.floor(values.length / 2)];
const max = (values) => Math.max(...values);

/** Fill the report with `sales` sales, open it, and time validation after each edit. */
async function measure(sales) {
  const data = prepareSalesData(
    templateLane,
    flatSalesData({ sales, products: PRODUCTS, days: DAYS })
  );

  console.log(
    `Node.js ${process.version}: ${sales} sales, ${PRODUCTS} products each, ${DAYS} dates, ${RUNS} run(s)`
  );

  let start = performance.now();
  const fill = await templateLane.fillTemplate(template, data, { schema, markers: 'keep' });
  if (!fill.ok) throw new Error(`fillTemplate refused: ${fill.code} ${fill.detail ?? ''}`);
  console.log(
    `fill (markers kept): ${((performance.now() - start) / 1000).toFixed(2)} s, ` +
      `DOCX ${(fill.bytes.byteLength / 1024).toFixed(0)} KiB`
  );

  if (args.pdf) {
    const { exportPdf } = await import(dist('pdf.js'));
    start = performance.now();
    const pdf = await exportPdf(fill.bytes);
    console.log(
      `pdf: ${pdf.pageCount} pages, ${((performance.now() - start) / 1000).toFixed(2)} s`
    );
  }

  const opened = openTreeSession(fill.bytes);
  if (!opened.ok) throw new Error(`open refused: ${opened.reason}`);
  const session = opened.session;
  const designer = await createTemplateDesigner(
    { surface: { session }, exec: () => ({ ok: false, code: 'unsupported', reason: 'none' }) },
    { validationDelayMs: 0 }
  );

  // The edit target: the first body paragraph, outside every list.
  const paragraphId = session.paragraphIds()[0];
  const edit = (run) => {
    const ops =
      run % 2 === 0
        ? [{ op: 'insertText', paragraphId, offset: 0, text: 'x' }]
        : [{ op: 'deleteText', paragraphId, start: 0, end: 1 }];
    const result = session.applyTreeOps(ops, null, null);
    if (result.rejected) throw new Error(`edit refused: ${result.reason}`);
  };

  const timed = async (run) => {
    const begin = performance.now();
    const value = await run();
    return { value, ms: performance.now() - begin };
  };

  // The first validation reads each part index once; the runs after an edit are the live case.
  const first = await timed(() => designer.validateOpenTemplate(schema));
  console.log(
    `first validation: ${first.ms.toFixed(1)} ms, ${first.value.problems.length} problem(s), ` +
      `${first.value.errorCount} error(s)`
  );

  const validations = [];
  const outlines = [];
  let markerCount = 0;
  for (let run = 0; run < RUNS; run += 1) {
    edit(run);
    validations.push((await timed(() => designer.validateOpenTemplate(schema))).ms);
    const outline = await timed(() => designer.templateMarkers());
    outlines.push(outline.ms);
    markerCount = outline.value.length;
  }

  console.log(`${markerCount} markers in the outline`);
  console.log(
    `validateOpenTemplate after an edit: median ${median(validations).toFixed(1)} ms, ` +
      `max ${max(validations).toFixed(1)} ms (includes one 0 ms timer)`
  );
  console.log(
    `templateMarkers after an edit: median ${median(outlines).toFixed(1)} ms, ` +
      `max ${max(outlines).toFixed(1)} ms`
  );
  return median(validations);
}

if (args.budget) {
  // The reference reports of the budget and their limits, in milliseconds.
  const budgets = [
    { sales: 200, pages: 15, limitMs: 50 },
    { sales: 4100, pages: 300, limitMs: 100 },
  ];
  let failed = false;
  for (const budget of budgets) {
    const ms = await measure(budget.sales);
    const pass = ms <= budget.limitMs;
    failed ||= !pass;
    console.log(
      `budget ${budget.pages} pages: median ${ms.toFixed(1)} ms, limit ${budget.limitMs} ms: ` +
        (pass ? 'pass' : 'FAIL')
    );
    console.log('');
  }
  if (failed) process.exitCode = 1;
} else {
  await measure(SALES);
}
