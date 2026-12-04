// Build the extra sample templates of the report designer example. Run it from the
// repository root after `bun run build:packages`:
//
//   node scripts/create-report-samples.mjs
//
// For each sample in `scripts/report-samples/`, the script writes three files to
// `examples/angular/public/report/`:
//
// - `template-<name>.docx`, the template.
// - `<name>.schema.json`, the template schema.
// - `<name>.json`, the sample data, already nested for the template.
//
// The script nests the data with `groupRows` and `attachRows` from the built core template
// lane. Before it writes, it validates each template with its schema and fills it with its
// data. A validation problem, a fill rejection, or a fill warning stops the script.
// The output is deterministic, so a rerun changes no bytes unless a script changes.

import { mkdirSync, writeFileSync } from 'node:fs';
import { fileURLToPath } from 'node:url';
import { salesReportSample } from './report-samples/sales-report.mjs';
import { salesSimplifiedSample } from './report-samples/sales-simplified.mjs';

const ROOT = new URL('../', import.meta.url);
const OUT = new URL('examples/angular/public/report/', ROOT);
const SAMPLES = [salesReportSample, salesSimplifiedSample];

let templateLane;
try {
  templateLane = await import(new URL('packages/core/dist/template.js', ROOT).href);
} catch {
  console.error('Cannot load packages/core/dist/template.js. Run `bun run build:packages` first.');
  process.exit(1);
}
const { fillTemplate, validateTemplate } = templateLane;

mkdirSync(OUT, { recursive: true });

function write(name, content) {
  const url = new URL(name, OUT);
  writeFileSync(url, content);
  console.log(`wrote ${fileURLToPath(url)}`);
}

for (const sample of SAMPLES) {
  const template = sample.template();
  const schema = sample.schema();
  const data = sample.prepare(templateLane);

  const validation = validateTemplate(template, schema);
  if (validation.problems.length > 0) {
    console.error(`${sample.name}: template problems`, validation.problems);
    process.exit(1);
  }
  const filled = await fillTemplate(template, data, { schema });
  if (!filled.ok || filled.warnings.length > 0) {
    console.error(`${sample.name}: fill failed`, filled.ok ? filled.warnings : filled);
    process.exit(1);
  }
  console.log(`${sample.name}: ${validation.markers.length} markers, fill clean`);

  write(`template-${sample.name}.docx`, template);
  write(`${sample.name}.schema.json`, `${JSON.stringify(schema, null, 2)}\n`);
  write(`${sample.name}.json`, `${JSON.stringify(data, null, 2)}\n`);
}
