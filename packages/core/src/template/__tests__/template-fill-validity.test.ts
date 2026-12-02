// Filled output stays valid (`template-report-generation` task 3.8): the reference fixture
// filled with the `groupRows` output of `sales-by-date.json` reopens with a stable fingerprint,
// and two fills give the same bytes.

import { describe, expect, test } from 'bun:test';
import { readFileSync } from 'node:fs';
import { diffSemanticDigests, semanticDigest } from '../../store/package/ooxml-digest.ts';
import {
  readOoxmlPackage,
  writeOoxmlPackage,
  type OoxmlPackage,
} from '../../store/package/ooxml-package.ts';
import { canonicalOoxmlFingerprint } from '../../store/package/ooxml-tree.ts';
import { attachRows, groupRows, type DataRecord, type DataResult } from '../template-data.ts';
import { fillTemplate } from '../template-fill.ts';
import { filled, partXml, rowTexts } from './template-fill-output.ts';

const FIXTURES = new URL('./fixtures/', import.meta.url);
const readFixture = (name: string) => readFileSync(new URL(name, FIXTURES));

function unwrap<T>(result: DataResult<T>): T {
  if (!result.ok) throw new Error(`refused: ${result.code} ${result.detail}`);
  return result.data;
}

/** The fixture data, prepared as the guide shows: products under sales, sales by date. */
function salesData(): DataRecord {
  const json = JSON.parse(readFixture('sales-by-date.json').toString('utf8')) as DataRecord;
  const sales = unwrap(attachRows(json.vendas, json.produtos, { on: 'VENDA_ID', as: 'produtos' }));
  const grouped = unwrap(
    groupRows(sales, {
      groups: [{ by: 'DTACOMP', as: 'dias' }],
      items: 'vendas',
      sum: ['QTD', 'TOTAL'],
    })
  );
  return {
    company: json.company,
    title: json.title,
    period: json.period,
    ...grouped,
    formas: json.formas,
    prazos: json.prazos,
  };
}

const fillFixture = async () =>
  filled(
    await fillTemplate(new Uint8Array(readFixture('template-sales-by-date.docx')), salesData(), {
      schema: JSON.parse(readFixture('sales-by-date.schema.json').toString('utf8')),
    })
  );

function open(bytes: Uint8Array): OoxmlPackage {
  const result = readOoxmlPackage(bytes);
  if (!result.ok) throw new Error(`package read failed: ${result.reason}`);
  return result.package;
}

/** The story parts of a package, by name: the main document, headers, and footers. */
function storyParts(pkg: OoxmlPackage) {
  return [...pkg.parts.values()].filter(
    (part) =>
      part.name === pkg.mainDocumentPart ||
      part.name.startsWith('/word/header') ||
      part.name.startsWith('/word/footer')
  );
}

describe('fillTemplate: filled output stays valid', () => {
  test('the filled fixture reopens with a stable fingerprint after a second save', async () => {
    const { bytes, warnings } = await fillFixture();
    expect(warnings).toEqual([]);

    const first = open(bytes);
    const second = open(writeOoxmlPackage(first));
    const firstParts = storyParts(first);
    expect(firstParts.length).toBeGreaterThan(1);
    for (const part of firstParts) {
      const reopened = second.parts.get(part.name);
      expect(reopened).toBeDefined();
      expect(canonicalOoxmlFingerprint(reopened!)).toBe(canonicalOoxmlFingerprint(part));
    }
    expect(
      diffSemanticDigests(semanticDigest(firstParts), semanticDigest(storyParts(second)))
    ).toEqual([]);
  });

  test('the filled fixture holds every date, sale, product, and summary row', async () => {
    const rows = rowTexts(partXml((await fillFixture()).bytes));
    expect(rows.filter((row) => row.startsWith('Data: '))).toEqual([
      'Data: 06/11/2026',
      'Data: 09/11/2026',
    ]);
    expect(rows.filter((row) => row.startsWith('Vendas no dia: '))).toHaveLength(2);
    expect(rows.filter((row) => row.startsWith('Total geral: 9 vendas'))).toHaveLength(1);
  });

  test('deterministic output', async () => {
    const first = await fillFixture();
    const second = await fillFixture();
    expect(second.bytes).toEqual(first.bytes);
  });
});
