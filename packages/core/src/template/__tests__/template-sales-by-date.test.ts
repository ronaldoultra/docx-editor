// The "Sales by date" reference fixture (`template-report-generation` task 2.3).
//
// The fixture and its data come from `scripts/create-template-fixtures.mjs`. These tests check
// that the engine reads the template as the script describes it: every `dx:` tag parses, each
// marker sits at the control level its kind needs, the tables stay typed, the bands nest as
// designed, and the package survives a save and reopen. The marker collector (task 2.4) has
// its own tests against the same fixture.

import { describe, expect, test } from 'bun:test';
import { readFileSync } from 'node:fs';
import { canonicalOoxmlFingerprint, type OoxmlNode } from '../../store/package/ooxml-tree.ts';
import { diffSemanticDigests, semanticDigest } from '../../store/package/ooxml-digest.ts';
import {
  readOoxmlPackage,
  writeOoxmlPackage,
  type OoxmlPackage,
} from '../../store/package/ooxml-package.ts';
import {
  contentControlLevelOf,
  contentControlPropertiesOf,
  contentControlsIn,
} from '../../store/package/content-control-nodes.ts';
import { parseTemplateTag } from '../template-tag.ts';

const FIXTURE = new URL('./fixtures/template-sales-by-date.docx', import.meta.url);
const DATA = new URL('./fixtures/sales-by-date.json', import.meta.url);
const DOCUMENT = '/word/document.xml';
const HEADER = '/word/header1.xml';
const FOOTER = '/word/footer1.xml';

function open(bytes: Uint8Array): OoxmlPackage {
  const result = readOoxmlPackage(bytes);
  if (!result.ok) throw new Error(`package read failed: ${result.reason}`);
  return result.package;
}

const pkg = open(new Uint8Array(readFileSync(FIXTURE)));

/** Every control in a part: its tag, its level, and the tags of its enclosing controls. */
function controlsOf(partName: string) {
  const part = pkg.parts.get(partName);
  if (!part) throw new Error(`no part ${partName}`);
  return contentControlsIn(part.root).map((entry) => ({
    tag: contentControlPropertiesOf(entry.node).tag ?? '',
    type: contentControlPropertiesOf(entry.node).type,
    level: contentControlLevelOf(entry.node),
    ancestors: entry.ancestors.map((node) => contentControlPropertiesOf(node).tag ?? ''),
  }));
}

function countKinds(node: OoxmlNode, kinds: Map<string, number>): void {
  if (node.kind === 'generic' && (node.localName === 'tbl' || node.localName === 'tr')) {
    kinds.set(`generic ${node.localName}`, (kinds.get(`generic ${node.localName}`) ?? 0) + 1);
  }
  if (node.kind === 'table' || node.kind === 'tableRow') {
    kinds.set(node.kind, (kinds.get(node.kind) ?? 0) + 1);
  }
  if ('children' in node && Array.isArray(node.children)) {
    for (const child of node.children as readonly OoxmlNode[]) countKinds(child, kinds);
  }
}

describe('template-sales-by-date.docx', () => {
  const body = controlsOf(DOCUMENT);
  const header = controlsOf(HEADER);

  test('every control carries a valid dx: tag', () => {
    for (const control of [...body, ...header]) {
      expect({ tag: control.tag, status: parseTemplateTag(control.tag).status }).toEqual({
        tag: control.tag,
        status: 'marker',
      });
    }
  });

  test('the page header holds the company, title, and period fields, and the issue time', () => {
    expect(header.map((control) => control.tag)).toEqual([
      'dx:field:company',
      'dx:field:title',
      'dx:field:period.start',
      'dx:field:period.end',
      'dx:sys:now',
    ]);
    for (const control of header) {
      expect(control.level).toBe('inline');
      expect(control.type).toBe('plainText');
    }
  });

  test('the page footer holds PAGE and NUMPAGES fields, and no control', () => {
    expect(controlsOf(FOOTER)).toEqual([]);
    const text = JSON.stringify(pkg.parts.get(FOOTER)!.root);
    expect(text).toContain(' PAGE ');
    expect(text).toContain(' NUMPAGES ');
  });

  test('lists and the no-data condition are row-level rich text controls', () => {
    const rowLevel = body.filter((control) => control.level === 'row');
    expect(rowLevel.map((control) => [control.tag, control.ancestors])).toEqual([
      ['dx:list:dias', []],
      ['dx:list:vendas', ['dx:list:dias']],
      ['dx:list:produtos', ['dx:list:dias', 'dx:list:vendas']],
      ['dx:unless:dias', []],
      ['dx:list:formas', []],
      ['dx:list:prazos', []],
    ]);
    // Word's Rich Text Content Control writes no type element, and the engine reports such a
    // control as `untyped`. The marker collector (task 2.4) accepts both forms as rich text.
    for (const control of rowLevel) expect(control.type).toBe('untyped');
  });

  test('fields are inline plain text controls in their bands', () => {
    const fields = body.filter((control) => control.tag.startsWith('dx:field:'));
    for (const control of fields) {
      expect(control.level).toBe('inline');
      expect(control.type).toBe('plainText');
    }
    const inside = (list: string) =>
      fields
        .filter((control) => control.ancestors.at(-1) === list)
        .map((control) => control.tag.slice('dx:field:'.length));
    expect(inside('dx:list:dias')).toEqual(['DTACOMP']);
    expect(inside('dx:list:vendas')).toEqual(['NUMERO', 'CLIENTE', 'VENDEDOR', 'QTD', 'TOTAL']);
    expect(inside('dx:list:produtos')).toEqual(['CODIGO', 'DESCRICAO', 'UNITARIO', 'QTD', 'TOTAL']);
    expect(inside('dx:list:formas')).toEqual(['FORMA', 'QTD', 'TOTAL']);
    expect(inside('dx:list:prazos')).toEqual(['PRAZO', 'QTD', 'TOTAL']);
    expect(fields.filter((control) => control.ancestors.length === 0)).toEqual([]);
  });

  test('the day total row and the grand total row hold inline aggregates', () => {
    const aggregates = body.filter((control) => /^dx:(sum|count):/.test(control.tag));
    for (const control of aggregates) {
      expect(control.level).toBe('inline');
      expect(control.type).toBe('plainText');
    }
    expect(aggregates.map((control) => [control.tag, control.ancestors.at(-1) ?? null])).toEqual([
      ['dx:count:vendas', 'dx:list:dias'],
      ['dx:sum:vendas.QTD', 'dx:list:dias'],
      ['dx:sum:vendas.TOTAL', 'dx:list:dias'],
      ['dx:count:dias.vendas', null],
      ['dx:sum:dias.vendas.QTD', null],
      ['dx:sum:dias.vendas.TOTAL', null],
    ]);
    // The totals come from the fill, so the template holds no totals keyword.
    expect(JSON.stringify(pkg.parts.get(DOCUMENT)!.root)).not.toContain('totals');
  });

  test('the tables and rows stay typed', () => {
    const kinds = new Map<string, number>();
    countKinds(pkg.parts.get(DOCUMENT)!.root, kinds);
    expect(kinds.get('table')).toBe(3);
    // Sales: header, date, sale, product, date footer, grand total, no data. Payments: 2 + 2.
    expect(kinds.get('tableRow')).toBe(11);
    expect(kinds.has('generic tbl')).toBe(false);
    expect(kinds.has('generic tr')).toBe(false);
  });

  test('both D9 oracles match the fixture after save and reopen', () => {
    const reopened = open(writeOoxmlPackage(pkg));
    for (const name of [DOCUMENT, HEADER, FOOTER]) {
      const before = pkg.parts.get(name)!;
      const after = reopened.parts.get(name)!;
      expect(canonicalOoxmlFingerprint(after)).toBe(canonicalOoxmlFingerprint(before));
      expect(diffSemanticDigests(semanticDigest([before]), semanticDigest([after]))).toEqual([]);
    }
  });
});

describe('sales-by-date.json', () => {
  const data = JSON.parse(readFileSync(DATA, 'utf8')) as {
    vendas: { VENDA_ID: number; DTACOMP: string; TOTAL: number }[];
    produtos: { VENDA_ID: number }[];
    formas: { TOTAL: number }[];
    prazos: { TOTAL: number }[];
  };
  const cents = (values: number[]) =>
    values.reduce((sum, value) => sum + Math.round(value * 100), 0);

  test('9 sales sorted by date: 4 on 2026-11-06 and 5 on 2026-11-09', () => {
    const dates = data.vendas.map((row) => row.DTACOMP);
    expect(dates).toEqual([...dates].sort());
    expect(dates.filter((date) => date === '2026-11-06')).toHaveLength(4);
    expect(dates.filter((date) => date === '2026-11-09')).toHaveLength(5);
  });

  test('the first date sums to 306.94', () => {
    const first = data.vendas.filter((row) => row.DTACOMP === '2026-11-06');
    expect(cents(first.map((row) => row.TOTAL))).toBe(30694);
  });

  test('one sale has no product rows', () => {
    const withProducts = new Set(data.produtos.map((row) => row.VENDA_ID));
    expect(data.vendas.filter((row) => !withProducts.has(row.VENDA_ID))).toHaveLength(1);
  });

  test('the payment summaries add up to the grand total', () => {
    const total = cents(data.vendas.map((row) => row.TOTAL));
    expect(cents(data.formas.map((row) => row.TOTAL))).toBe(total);
    expect(cents(data.prazos.map((row) => row.TOTAL))).toBe(total);
  });
});
