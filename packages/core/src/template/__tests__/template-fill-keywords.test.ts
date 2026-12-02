// Keyword fill (`template-report-generation` task 3.3): one test per scenario of the
// requirement "Text keyword values", plus split runs, line breaks, and a keyword beside a
// field control.

import { describe, expect, test } from 'bun:test';
import { strFromU8, unzipSync } from 'fflate';
import { fillTemplate, type FillTemplateResult } from '../template-fill.ts';
import { p, run, sdt, templateDocxBytes } from './template-docx.ts';

type Filled = Extract<FillTemplateResult, { ok: true }>;

function filled(result: FillTemplateResult): Filled {
  if (!result.ok) throw new Error(`fill rejected: ${result.code} ${result.detail ?? ''}`);
  return result;
}

function documentXml(bytes: Uint8Array): string {
  const file = unzipSync(bytes)['word/document.xml'];
  if (!file) throw new Error('no document part');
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

const boldRun = (text: string) =>
  `<w:r><w:rPr><w:b/></w:rPr><w:t xml:space="preserve">${text}</w:t></w:r>`;

const fill = (body: string, data: unknown, options = {}) =>
  fillTemplate(templateDocxBytes({ body }), data, options);

describe('fillTemplate: text keywords', () => {
  test('keyword keeps its formatting', async () => {
    const body = p(run('Name: ') + boldRun('{{ customer.name }}') + run('.'));
    const result = filled(await fill(body, { customer: { name: 'Ana Souza' } }));
    const xml = documentXml(result.bytes);
    expect(textOf(xml)).toBe('Name: Ana Souza.');
    expect(xml).toMatch(/<w:b\/><\/w:rPr><w:t>Ana Souza<\/w:t>/);
    expect(result.warnings).toEqual([]);
  });

  test('a keyword split across runs takes the formatting of its first character', async () => {
    const body = p(boldRun('{{ cust') + run('omer.name }}'));
    const xml = documentXml(filled(await fill(body, { customer: { name: 'Ana' } })).bytes);
    expect(textOf(xml)).toBe('Ana');
    expect(xml).toMatch(/<w:b\/><\/w:rPr><w:t>Ana<\/w:t>/);
  });

  test('single pass', async () => {
    const body = p(run('{{ a }} and {{ b }}'));
    const result = filled(await fill(body, { a: '{{ b }}', b: 'x' }));
    expect(textOf(documentXml(result.bytes))).toBe('{{ b }} and x');
  });

  test('missing keyword value', async () => {
    const body = p(run('Phone: {{ customer.phone }}'));
    const result = filled(await fill(body, { customer: {} }));
    expect(textOf(documentXml(result.bytes))).toBe('Phone: ');
    expect(result.warnings).toEqual([
      { code: 'missing-value', path: 'customer.phone', partName: '/word/document.xml' },
    ]);
  });

  test('missing keyword value in strict mode', async () => {
    const result = await fill(p(run('{{ customer.phone }}')), { customer: {} }, { strict: true });
    expect(result).toMatchObject({ ok: false, code: 'missing-value', path: 'customer.phone' });
  });

  test('keywords turned off', async () => {
    const body = p(run('{{ customer.name }}'));
    const result = filled(await fill(body, { customer: { name: 'Ana' } }, { keywords: false }));
    expect(textOf(documentXml(result.bytes))).toBe('{{ customer.name }}');
  });

  test('a line break and a tab in a value', async () => {
    const result = filled(await fill(p(run('[{{ a }}]')), { a: 'x\ty\nz' }));
    expect(textOf(documentXml(result.bytes))).toBe('[x\ty\nz]');
  });

  test('a keyword and a field control in one paragraph', async () => {
    const body = p(run('{{ a }} / ') + sdt('dx:field:b', run('b')) + run(' / {{ c }}'));
    const result = filled(await fill(body, { a: 'A', b: '{{ c }}', c: 'C' }));
    expect(textOf(documentXml(result.bytes))).toBe('A / {{ c }} / C');
  });

  test('text between braces that is not a path stays', async () => {
    const body = p(run('{{ total + tax }} {{a}}'));
    const result = filled(await fill(body, { a: 1 }));
    expect(textOf(documentXml(result.bytes))).toBe('{{ total + tax }} 1');
  });
});
