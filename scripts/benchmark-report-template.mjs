#!/usr/bin/env node
// Benchmark of a large report (`template-report-generation` task 4.1).
//
// The script builds 1000 fictional sales with 3 products each, prepares them with
// `attachRows` and `groupRows`, fills `template-sales-by-date.docx`, and exports the result
// with `exportPdf`. It prints the time of each phase.
//
// It reads `@docx-editor.dev/core` from `packages/core/dist`, so run
// `bun run build:packages` first. Run it with Node.js:
//
//   node scripts/benchmark-report-template.mjs [--sales 1000] [--products 3] [--days 25]
//     [--runs 1] [--out <directory>]

import { mkdirSync, readFileSync, writeFileSync } from 'node:fs';
import { join } from 'node:path';
import { performance } from 'node:perf_hooks';
import { parseArgs } from 'node:util';
import { flatSalesData, prepareSalesData } from './report-benchmark-data.mjs';

const ROOT = new URL('../', import.meta.url);
const FIXTURES = new URL('packages/core/src/template/__tests__/fixtures/', ROOT);

const { values: args } = parseArgs({
  options: {
    sales: { type: 'string', default: '1000' },
    products: { type: 'string', default: '3' },
    days: { type: 'string', default: '25' },
    runs: { type: 'string', default: '1' },
    out: { type: 'string' },
  },
});

function positive(name) {
  const value = Number(args[name]);
  if (!Number.isSafeInteger(value) || value < 1)
    throw new Error(`--${name} must be a positive integer`);
  return value;
}

const SALES = positive('sales');
const PRODUCTS_PER_SALE = positive('products');
const DAYS = positive('days');
const RUNS = positive('runs');

const templateLane = await import(new URL('packages/core/dist/template.js', ROOT).href);
const { fillTemplate } = templateLane;
const { exportPdf } = await import(new URL('packages/core/dist/pdf.js', ROOT).href);

function unwrap(result, phase) {
  if (!result.ok) throw new Error(`${phase} refused: ${result.code} ${result.detail ?? ''}`);
  return result;
}

async function timed(phase, times, run) {
  const start = performance.now();
  const value = await run();
  times[phase] = performance.now() - start;
  return value;
}

const template = new Uint8Array(readFileSync(new URL('template-sales-by-date.docx', FIXTURES)));
const schema = JSON.parse(readFileSync(new URL('sales-by-date.schema.json', FIXTURES), 'utf8'));
const flat = flatSalesData({ sales: SALES, products: PRODUCTS_PER_SALE, days: DAYS });

console.log(
  `Node.js ${process.version}: ${SALES} sales, ${PRODUCTS_PER_SALE} products each, ${DAYS} dates, ${RUNS} run(s)`
);

const phases = ['data', 'fill', 'pdf'];
const results = [];
for (let run = 1; run <= RUNS; run += 1) {
  const times = {};
  const data = await timed('data', times, () => prepareSalesData(templateLane, flat));
  const fill = await timed('fill', times, async () =>
    unwrap(await fillTemplate(template, data, { schema }), 'fillTemplate')
  );
  const pdf = await timed('pdf', times, () => exportPdf(fill.bytes));
  const total = phases.reduce((sum, phase) => sum + times[phase], 0);
  results.push({ times, total });
  console.log(
    `run ${run}: ${phases.map((phase) => `${phase} ${(times[phase] / 1000).toFixed(2)} s`).join(', ')}, ` +
      `total ${(total / 1000).toFixed(2)} s; DOCX ${(fill.bytes.byteLength / 1024).toFixed(0)} KiB, ` +
      `${fill.warnings.length} fill warning(s); PDF ${pdf.pageCount} pages, ` +
      `${(pdf.bytes.byteLength / 1024).toFixed(0)} KiB, ${pdf.warnings.length} PDF warning(s)`
  );
  if (args.out !== undefined && run === RUNS) {
    mkdirSync(args.out, { recursive: true });
    writeFileSync(join(args.out, 'sales-by-date-filled.docx'), fill.bytes);
    writeFileSync(join(args.out, 'sales-by-date-filled.pdf'), pdf.bytes);
  }
}

if (RUNS > 1) {
  const median = (values) => [...values].sort((a, b) => a - b)[Math.floor(values.length / 2)];
  console.log(
    `median: ${phases
      .map(
        (phase) => `${phase} ${(median(results.map((r) => r.times[phase])) / 1000).toFixed(2)} s`
      )
      .join(', ')}, total ${(median(results.map((r) => r.total)) / 1000).toFixed(2)} s`
  );
}
