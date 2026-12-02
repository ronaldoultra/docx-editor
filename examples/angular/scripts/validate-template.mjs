#!/usr/bin/env node
// Validate a report template before it ships. Run it in CI:
//
//   node scripts/validate-template.mjs <template.docx> [schema.json]
//
// The script prints every problem that `validateTemplate` reports. It exits with 1 when a
// problem has the severity `error`, or when it cannot read a file, and with 0 otherwise.
// Warnings, such as `unused-field`, do not fail the build.

import { readFile } from 'node:fs/promises';
import { validateTemplate } from '@docx-editor.dev/core/template';

const [templatePath, schemaPath] = process.argv.slice(2);
if (!templatePath) {
  console.error('Usage: node scripts/validate-template.mjs <template.docx> [schema.json]');
  process.exit(1);
}

let template;
let schema;
try {
  template = new Uint8Array(await readFile(templatePath));
  schema = schemaPath ? JSON.parse(await readFile(schemaPath, 'utf8')) : undefined;
} catch (error) {
  console.error(`Cannot read the input: ${error instanceof Error ? error.message : error}`);
  process.exit(1);
}

const { markers, fonts, problems } = validateTemplate(template, schema);
for (const problem of problems) {
  const where = problem.path ?? problem.tag ?? problem.partName ?? '';
  const detail = problem.detail ? ` (${problem.detail})` : '';
  console.log(`${problem.severity} ${problem.code} ${where}${detail}`.trimEnd());
}
const errors = problems.filter((problem) => problem.severity === 'error').length;
console.log(
  `${templatePath}: ${markers.length} markers, fonts ${fonts.join(', ') || 'none'}, ` +
    `${errors} errors, ${problems.length - errors} warnings`
);
process.exit(errors > 0 ? 1 : 0);
