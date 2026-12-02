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

const { attachRows, groupRows, fillTemplate } = await import(
  new URL('packages/core/dist/template.js', ROOT).href
);
const { exportPdf } = await import(new URL('packages/core/dist/pdf.js', ROOT).href);

const CUSTOMERS = [
  'Mercearia Boa Vista',
  'Ana Paula Ribeiro',
  'Padaria Sol Nascente',
  'João Pedro Martins',
  'Oficina Roda Viva',
  'Farmácia Vida Plena',
  'Marcos Antônio Souza',
  'Restaurante Sabor da Serra',
];
const SELLERS = ['Carlos Lima', 'Beatriz Nunes', 'Rafael Costa'];
const PAYMENT_FORMS = ['Dinheiro', 'Cartão de crédito', 'PIX'];
const PAYMENT_TERMS = ['À vista', '30 dias', '60 dias'];
const ITEMS = [
  ['1001', 'Café torrado 250 g', 8.66],
  ['1002', 'Açúcar cristal 1 kg', 4.89],
  ['1003', 'Arroz tipo 1 5 kg', 27.9],
  ['1004', 'Feijão carioca 1 kg', 7.45],
  ['1005', 'Óleo de soja 900 ml', 6.99],
  ['1006', 'Leite integral 1 l', 4.29],
  ['1007', 'Detergente líquido 500 ml com fragrância de limão e glicerina', 2.35],
];

const round2 = (value) => Math.round(value * 100) / 100;

/** Flat datasets, as an API returns them: sales sorted by date, products, and summaries. */
function flatData() {
  const vendas = [];
  const produtos = [];
  const forms = new Map();
  const terms = new Map();
  for (let index = 0; index < SALES; index += 1) {
    const id = 100_001 + index;
    const day = Math.floor((index * DAYS) / SALES) + 1;
    let quantity = 0;
    let total = 0;
    for (let line = 0; line < PRODUCTS_PER_SALE; line += 1) {
      const [code, description, price] = ITEMS[(index + line * 3) % ITEMS.length];
      const qty = ((index + line) % 4) + 1;
      const lineTotal = round2(qty * price);
      quantity += qty;
      total += lineTotal;
      produtos.push({
        VENDA_ID: id,
        CODIGO: code,
        DESCRICAO: description,
        QTD: qty,
        UNITARIO: price,
        TOTAL: lineTotal,
      });
    }
    total = round2(total);
    const form = PAYMENT_FORMS[index % PAYMENT_FORMS.length];
    const term = PAYMENT_TERMS[(index >> 1) % PAYMENT_TERMS.length];
    vendas.push({
      VENDA_ID: id,
      NUMERO: String(id).padStart(6, '0'),
      DTACOMP: `2026-11-${String(Math.min(day, 30)).padStart(2, '0')}`,
      CLIENTE: CUSTOMERS[index % CUSTOMERS.length],
      VENDEDOR: SELLERS[index % SELLERS.length],
      QTD: quantity,
      TOTAL: total,
      FORMA: form,
      PRAZO: term,
    });
    for (const [map, key] of [
      [forms, form],
      [terms, term],
    ]) {
      const entry = map.get(key) ?? { QTD: 0, TOTAL: 0 };
      entry.QTD += 1;
      entry.TOTAL = round2(entry.TOTAL + total);
      map.set(key, entry);
    }
  }
  return {
    company: 'Comercial Exemplo Ltda.',
    title: 'Vendas por data',
    period: { start: '2026-11-01', end: '2026-11-30' },
    vendas,
    produtos,
    formas: [...forms].map(([FORMA, entry]) => ({ FORMA, ...entry })),
    prazos: [...terms].map(([PRAZO, entry]) => ({ PRAZO, ...entry })),
  };
}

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
const flat = flatData();

console.log(
  `Node.js ${process.version}: ${SALES} sales, ${PRODUCTS_PER_SALE} products each, ${DAYS} dates, ${RUNS} run(s)`
);

const phases = ['data', 'fill', 'pdf'];
const results = [];
for (let run = 1; run <= RUNS; run += 1) {
  const times = {};
  const data = await timed('data', times, () => {
    const attached = unwrap(
      attachRows(flat.vendas, flat.produtos, { on: 'VENDA_ID', as: 'produtos' }),
      'attachRows'
    ).data;
    const grouped = unwrap(
      groupRows(attached, {
        groups: [{ by: 'DTACOMP', as: 'dias' }],
        items: 'vendas',
        sum: ['QTD', 'TOTAL'],
      }),
      'groupRows'
    ).data;
    const { vendas: _sales, produtos: _products, ...header } = flat;
    return { ...header, ...grouped };
  });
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
