// `fillTemplate` for fields (`template-report-generation` task 3.2): one test per scenario of
// the requirements "Field values" and "Missing values", plus a field in every story.

import { describe, expect, test } from 'bun:test';
import { strFromU8, unzipSync } from 'fflate';
import { fillTemplate, type FillTemplateResult } from '../template-fill.ts';
import { cell, p, run, sdt, tbl, templateDocxBytes, tr } from './template-docx.ts';

type Filled = Extract<FillTemplateResult, { ok: true }>;

function filled(result: FillTemplateResult): Filled {
  if (!result.ok) throw new Error(`fill rejected: ${result.code} ${result.detail ?? ''}`);
  return result;
}

/** The XML of one part of a filled package. */
function partXml(bytes: Uint8Array, name = 'word/document.xml'): string {
  const file = unzipSync(bytes)[name];
  if (!file) throw new Error(`no part ${name}`);
  return strFromU8(file);
}

/** The text of every `w:t` in document order, with `w:br` as `\n` and `w:tab` as `\t`. */
function textOf(xml: string): string {
  let text = '';
  let index = 0;
  while (index < xml.length) {
    const open = xml.indexOf('<w:', index);
    if (open < 0) break;
    if (xml.startsWith('<w:br/>', open) || xml.startsWith('<w:br ', open)) text += '\n';
    else if (xml.startsWith('<w:tab/>', open)) text += '\t';
    else if (xml.startsWith('<w:t>', open) || xml.startsWith('<w:t ', open)) {
      const start = xml.indexOf('>', open) + 1;
      const end = xml.indexOf('</w:t>', start);
      text += xml.slice(start, end);
      index = end;
      continue;
    }
    index = open + 3;
  }
  return text;
}

const BOLD_RED = '<w:rPr><w:b/><w:color w:val="FF0000"/></w:rPr>';
const styledRun = (text: string) => `<w:r>${BOLD_RED}<w:t>${text}</w:t></w:r>`;
const PLACEHOLDER = '<w:showingPlcHdr/>';
const placeholderRun = (text: string) =>
  `<w:r><w:rPr><w:rStyle w:val="PlaceholderText"/></w:rPr><w:t>${text}</w:t></w:r>`;

const fill = (body: string, data: unknown, options = {}) =>
  fillTemplate(templateDocxBytes({ body }), data, options);

describe('fillTemplate: field values', () => {
  test('text field keeps its formatting', async () => {
    const body = p(sdt('dx:field:customer.name', styledRun('name'), '<w:text/>'));
    const result = filled(await fill(body, { customer: { name: 'Ana Souza' } }));
    const xml = partXml(result.bytes);
    expect(textOf(xml)).toBe('Ana Souza');
    expect(xml).toContain(`<w:r>${BOLD_RED}<w:t>Ana Souza</w:t></w:r>`);
    expect(result.warnings).toEqual([]);
  });

  test('multi-line text becomes two lines of one paragraph', async () => {
    const body = p(sdt('dx:field:customer.address', run('address')));
    const result = filled(await fill(body, { customer: { address: 'Rua A, 10\nSão Paulo' } }));
    const xml = partXml(result.bytes);
    expect(textOf(xml)).toBe('Rua A, 10\nSão Paulo');
    expect(xml.split(/<w:p[ >]/).length - 1).toBe(1);
  });

  test('a tab becomes w:tab and control characters go', async () => {
    const body = p(sdt('dx:field:a', run('a')));
    const result = filled(await fill(body, { a: 'x\ty\u0007z\r\nw' }));
    expect(textOf(partXml(result.bytes))).toBe('x\tyz\nw');
  });

  test('a block-level field in a table cell', async () => {
    const body = tbl(tr(cell(run('Total')), cell(sdt('dx:field:total', run('total')))));
    const result = filled(await fill(body, { total: 12 }));
    expect(textOf(partXml(result.bytes))).toBe('Total12');
  });

  test('a formatted value through the schema', async () => {
    const body = p(sdt('dx:field:order.total', run('total')));
    const schema = { version: 1, fields: { 'order.total': { type: 'currency', currency: 'BRL' } } };
    const result = filled(await fill(body, { order: { total: 1234.5 } }, { schema }));
    expect(textOf(partXml(result.bytes))).toBe('R$ 1.234,50');
  });

  test('a type mismatch empties the field and warns', async () => {
    const body = p(sdt('dx:field:order.total', run('total')));
    const schema = { version: 1, fields: { 'order.total': { type: 'currency', currency: 'BRL' } } };
    const result = filled(await fill(body, { order: { total: 'abc' } }, { schema }));
    expect(textOf(partXml(result.bytes))).toBe('');
    expect(result.warnings).toMatchObject([{ code: 'type-mismatch', path: 'order.total' }]);
  });
});

describe('fillTemplate: missing values', () => {
  const body = p(
    sdt('dx:field:customer.phone', placeholderRun('Click to enter text'), PLACEHOLDER)
  );

  test('missing value in normal mode', async () => {
    const result = filled(await fill(body, { customer: {} }));
    const xml = partXml(result.bytes);
    expect(textOf(xml)).toBe('');
    expect(xml).not.toContain('showingPlcHdr');
    expect(xml).not.toContain('PlaceholderText');
    expect(result.warnings).toEqual([
      { code: 'missing-value', path: 'customer.phone', partName: '/word/document.xml' },
    ]);
  });

  test('missing value in strict mode', async () => {
    const result = await fill(body, { customer: {} }, { strict: true });
    expect(result).toMatchObject({ ok: false, code: 'missing-value', path: 'customer.phone' });
    expect('bytes' in result).toBe(false);
  });

  test('an inherited toString is a missing value', async () => {
    const result = filled(
      await fill(p(sdt('dx:field:customer.toString', run('x'))), { customer: {} })
    );
    expect(result.warnings).toMatchObject([{ code: 'missing-value', path: 'customer.toString' }]);
  });

  test('a filled placeholder clears w:showingPlcHdr', async () => {
    const result = filled(await fill(body, { customer: { phone: '555-0100' } }));
    const xml = partXml(result.bytes);
    expect(textOf(xml)).toBe('555-0100');
    expect(xml).not.toContain('showingPlcHdr');
    expect(xml).not.toContain('PlaceholderText');
  });
});

describe('fillTemplate: stories and inputs', () => {
  test('a field in the header and the footer', async () => {
    const bytes = templateDocxBytes({
      body: p(run('Body')),
      headers: [p(sdt('dx:field:company.name', run('company')))],
      footers: [p(sdt('dx:field:company.name', run('company')))],
    });
    const result = filled(await fillTemplate(bytes, { company: { name: 'Acme' } }));
    expect(textOf(partXml(result.bytes, 'word/header1.xml'))).toBe('Acme');
    expect(textOf(partXml(result.bytes, 'word/footer1.xml'))).toBe('Acme');
  });

  test('the template bytes are unchanged', async () => {
    const bytes = templateDocxBytes({ body: p(sdt('dx:field:a', run('a'))) });
    const before = bytes.slice();
    filled(await fillTemplate(bytes, { a: 'x' }));
    expect(bytes).toEqual(before);
  });

  test('bytes that are not a DOCX', async () => {
    const result = await fillTemplate(new Uint8Array([1, 2, 3]), {});
    expect(result).toMatchObject({ ok: false, code: 'invalid-template' });
  });

  test('a template with an error problem', async () => {
    const result = await fill(p(sdt('dx:field:__proto__', run('x'))), {});
    expect(result).toMatchObject({ ok: false, code: 'invalid-template' });
  });

  test('a string over the limit', async () => {
    const result = await fill(p(sdt('dx:field:a', run('a'))), { a: 'x'.repeat(32_769) });
    expect(result).toMatchObject({ ok: false, code: 'limit-exceeded', path: 'a' });
  });
});
