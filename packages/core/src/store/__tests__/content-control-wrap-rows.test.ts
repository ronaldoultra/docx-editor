// `wrapRowsInContentControl` (`report-template-designer` §1.2).

import { describe, expect, test } from 'bun:test';
import { strToU8, zipSync } from 'fflate';
import {
  contentControlContentNodeOf,
  contentControlLevelOf,
  contentControlPropertiesOf,
} from '../package/content-control-nodes.ts';
import { readOoxmlPackage, type OoxmlPackage } from '../package/ooxml-package.ts';
import {
  canonicalOoxmlFingerprint,
  type OoxmlNode,
  type OoxmlPart,
} from '../package/ooxml-tree.ts';
import { applyTreeOp } from '../store/tree-ops.ts';
import { TreeDocumentStore } from '../store/tree-store.ts';
import { validateTreeOp } from '../store/tree-op-validate.ts';
import type { TreeDocOp } from '../store/tree-op-types.ts';

const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const DOCUMENT = '/word/document.xml';

const p = (text: string) => `<w:p><w:r><w:t xml:space="preserve">${text}</w:t></w:r></w:p>`;
const cell = (text: string, tcPr = '') =>
  `<w:tc><w:tcPr><w:tcW w:w="2000" w:type="dxa"/>${tcPr}</w:tcPr>${p(text)}</w:tc>`;
/** A two-column row. `second` replaces the second cell, for a merge. */
const tr = (text: string, second = cell(`${text}b`)) => `<w:tr>${cell(text)}${second}</w:tr>`;
const tbl = (rows: string) =>
  '<w:tbl><w:tblPr><w:tblW w:w="0" w:type="auto"/></w:tblPr><w:tblGrid>' +
  `<w:gridCol w:w="2000"/><w:gridCol w:w="2000"/></w:tblGrid>${rows}</w:tbl>`;
const rows = (count: number) =>
  Array.from({ length: count }, (_, index) => tr(`r${index + 1}`)).join('');
const sdt = (inner: string, properties = '') =>
  `<w:sdt><w:sdtPr><w:id w:val="7"/>${properties}<w:richText/></w:sdtPr>` +
  `<w:sdtContent>${inner}</w:sdtContent></w:sdt>`;

function docx(body: string): OoxmlPackage {
  const WML = 'application/vnd.openxmlformats-officedocument.wordprocessingml';
  const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
  const files: Record<string, string> = {
    '[Content_Types].xml':
      '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">' +
      '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>' +
      '<Default Extension="xml" ContentType="application/xml"/>' +
      `<Override PartName="/word/document.xml" ContentType="${WML}.document.main+xml"/></Types>`,
    '_rels/.rels':
      '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
      `<Relationship Id="rId1" Type="${R}/officeDocument" Target="word/document.xml"/>` +
      '</Relationships>',
    'word/document.xml': `<w:document xmlns:w="${W}"><w:body>${body}<w:sectPr/></w:body></w:document>`,
  };
  const entries: Record<string, Uint8Array> = {};
  for (const [name, xml] of Object.entries(files)) entries[name] = strToU8(xml);
  const result = readOoxmlPackage(zipSync(entries));
  if (!result.ok) throw new Error(`package read failed: ${result.reason}`);
  return result.package;
}

const partOf = (pkg: OoxmlPackage): OoxmlPart => pkg.parts.get(DOCUMENT)!;

const textOf = (node: OoxmlNode): string =>
  node.kind === 'textValue' ? node.value : node.children.map(textOf).join('');

function findAll(node: OoxmlNode, kind: OoxmlNode['kind'], found: OoxmlNode[] = []): OoxmlNode[] {
  if (node.kind === kind) found.push(node);
  if (node.kind !== 'textValue') for (const child of node.children) findAll(child, kind, found);
  return found;
}

/** The first table of the body: the outer one. */
const tableOf = (part: OoxmlPart): OoxmlNode => findAll(part.root, 'table')[0]!;

/** The rows of the outer table in document order, through row controls, keyed by first-cell text. */
function rowsByText(part: OoxmlPart): Map<string, OoxmlNode> {
  const byText = new Map<string, OoxmlNode>();
  for (const row of findAll(tableOf(part), 'tableRow')) {
    const first = findAll(row, 'tableCell')[0]!;
    byText.set(textOf(first), row);
  }
  return byText;
}

/** The table's children that are rows or row controls. */
const tableItems = (node: OoxmlNode): OoxmlNode[] =>
  node.kind === 'textValue'
    ? []
    : node.children.filter((child) => child.kind === 'tableRow' || child.kind === 'contentControl');

/** A short picture of a row sequence: row text, or `[...]` for a control with its content. */
function shape(items: readonly OoxmlNode[]): string[] {
  return items.map((item) => {
    if (item.kind === 'tableRow') return textOf(findAll(item, 'tableCell')[0]!);
    const content = contentControlContentNodeOf(item)!;
    return `[${shape(tableItems(content)).join(',')}]`;
  });
}

function wrap(
  part: OoxmlPart,
  first: string,
  last: string,
  extra: Partial<Extract<TreeDocOp, { op: 'wrapRowsInContentControl' }>> = {}
): TreeDocOp {
  const byText = rowsByText(part);
  return {
    op: 'wrapRowsInContentControl',
    tableId: tableOf(part).id,
    firstRowId: byText.get(first)!.id,
    lastRowId: byText.get(last)!.id,
    ...extra,
  };
}

function apply(part: OoxmlPart, op: TreeDocOp): OoxmlPart {
  expect(validateTreeOp(part, op)).toBeNull();
  const result = applyTreeOp(part, op);
  if (!result.ok) throw new Error(`op refused: ${result.reason}`);
  return result.part;
}

/** `validateTreeOp` and `applyTreeOp` both refuse `op` with `reason`; the tree does not change. */
function expectRefused(part: OoxmlPart, op: TreeDocOp, reason: string): string | undefined {
  const before = canonicalOoxmlFingerprint(part);
  expect(validateTreeOp(part, op)).toBe(reason);
  const result = applyTreeOp(part, op);
  expect(result.ok).toBe(false);
  expect(canonicalOoxmlFingerprint(part)).toBe(before);
  if (result.ok) return undefined;
  expect(result.reason).toBe(reason);
  return result.detail;
}

describe('wrapRowsInContentControl', () => {
  test('wraps a band of three rows in one row-level control with the tag', () => {
    const part = partOf(docx(tbl(rows(5))));
    const byText = rowsByText(part);

    const wrapped = apply(part, wrap(part, 'r2', 'r4', { tag: 'dx:list:dias', alias: 'dias' }));

    const items = tableItems(tableOf(wrapped));
    expect(shape(items)).toEqual(['r1', '[r2,r3,r4]', 'r5']);
    const control = items[1]!;
    expect(contentControlLevelOf(control)).toBe('row');
    const properties = contentControlPropertiesOf(control);
    expect(properties.tag).toBe('dx:list:dias');
    expect(properties.alias).toBe('dias');
    expect(properties.type).toBe('richText');
    // The same row nodes, ids and all.
    const held = tableItems(contentControlContentNodeOf(control)!);
    expect(held.map((row) => row.id)).toEqual(['r2', 'r3', 'r4'].map((t) => byText.get(t)!.id));
  });

  test('wraps one row', () => {
    const part = partOf(docx(tbl(rows(3))));
    const wrapped = apply(part, wrap(part, 'r2', 'r2', { tag: 'dx:list:x' }));
    expect(shape(tableItems(tableOf(wrapped)))).toEqual(['r1', '[r2]', 'r3']);
  });

  test('nests a band inside a row-level control', () => {
    const part = partOf(docx(tbl(rows(7))));
    const outer = apply(part, wrap(part, 'r2', 'r6', { tag: 'dx:list:dias' }));

    const nested = apply(outer, wrap(outer, 'r3', 'r4', { tag: 'dx:list:vendas' }));

    expect(shape(tableItems(tableOf(nested)))).toEqual(['r1', '[r2,[r3,r4],r5,r6]', 'r7']);
    const inner = findAll(tableOf(nested), 'contentControl')[1]!;
    expect(contentControlPropertiesOf(inner).tag).toBe('dx:list:vendas');
    expect(contentControlLevelOf(inner)).toBe('row');
  });

  test('refuses a partial overlap with invalidArgs', () => {
    const part = partOf(docx(tbl(rows(6))));
    const banded = apply(part, wrap(part, 'r2', 'r4'));

    expectRefused(banded, wrap(banded, 'r3', 'r5'), 'invalidArgs');
    expectRefused(banded, wrap(banded, 'r1', 'r3'), 'invalidArgs');
  });

  test('wraps a range that holds a row-level control whole', () => {
    const part = partOf(docx(tbl(rows(6))));
    const banded = apply(part, wrap(part, 'r2', 'r4', { tag: 'dx:list:inner' }));

    const around = apply(banded, wrap(banded, 'r1', 'r5', { tag: 'dx:list:outer' }));
    expect(shape(tableItems(tableOf(around)))).toEqual(['[r1,[r2,r3,r4],r5]', 'r6']);

    // An end row that starts or ends the control puts the new control around it, not inside.
    const fromEdge = apply(banded, wrap(banded, 'r2', 'r5'));
    expect(shape(tableItems(tableOf(fromEdge)))).toEqual(['r1', '[[r2,r3,r4],r5]', 'r6']);
    const toEdge = apply(banded, wrap(banded, 'r1', 'r4'));
    expect(shape(tableItems(tableOf(toEdge)))).toEqual(['[r1,[r2,r3,r4]]', 'r5', 'r6']);
  });

  test('refuses a vertical merge across the range edge with unsupported and names the column', () => {
    const restart = cell('r3b', '<w:vMerge w:val="restart"/>');
    const continued = cell('', '<w:vMerge/>');
    const part = partOf(
      docx(tbl(tr('r1') + tr('r2') + tr('r3', restart) + tr('r4', continued) + tr('r5')))
    );

    // Row 3 restarts a merge that row 4 continues: the range ends inside the merge.
    const below = expectRefused(part, wrap(part, 'r1', 'r3'), 'unsupported');
    expect(below).toContain('grid column 2');
    // Row 4 continues a merge from row 3: the range starts inside the merge.
    const above = expectRefused(part, wrap(part, 'r4', 'r5'), 'unsupported');
    expect(above).toContain('grid column 2');

    // The whole merge inside the range is fine.
    const whole = apply(part, wrap(part, 'r2', 'r4'));
    expect(shape(tableItems(tableOf(whole)))).toEqual(['r1', '[r2,r3,r4]', 'r5']);
  });

  test('refuses an end before the start, a row of another table, and unknown ids', () => {
    const nested = tbl(tr('n1') + tr('n2'));
    const part = partOf(
      docx(
        tbl(
          tr('r1') +
            tr(
              'r2',
              `<w:tc><w:tcPr><w:tcW w:w="2000" w:type="dxa"/></w:tcPr>${nested}${p('')}</w:tc>`
            ) +
            tr('r3')
        )
      )
    );
    expectRefused(part, wrap(part, 'r3', 'r1'), 'invalid-range');
    const nestedRow = findAll(findAll(part.root, 'table')[1]!, 'tableRow')[0]!;
    expectRefused(part, { ...wrap(part, 'r1', 'r1'), lastRowId: nestedRow.id }, 'unknown-row');
    expectRefused(part, { ...wrap(part, 'r1', 'r2'), tableId: 'missing' }, 'unknown-table');
    expectRefused(part, { ...wrap(part, 'r1', 'r2'), firstRowId: 'missing' }, 'unknown-row');
  });

  test('refuses a wrap inside a content-locked row control with locked', () => {
    const locked = sdt(tr('r2') + tr('r3'), '<w:lock w:val="sdtContentLocked"/>');
    const part = partOf(docx(tbl(tr('r1') + locked + tr('r4'))));
    expect(validateTreeOp(part, wrap(part, 'r2', 'r3'))).toBe('locked');
    expect(applyTreeOp(part, wrap(part, 'r2', 'r3')).ok).toBe(false);
  });

  test('one undo step restores the exact tree', () => {
    const store = new TreeDocumentStore(docx(p('Before') + tbl(rows(4))), DOCUMENT);
    const original = canonicalOoxmlFingerprint(store.part);

    const result = store.transact((ctx) => {
      ctx.apply(wrap(store.part, 'r2', 'r3', { tag: 'dx:list:x' }));
    });
    expect(result.ok).toBe(true);
    expect(shape(tableItems(tableOf(store.part)))).toEqual(['r1', '[r2,r3]', 'r4']);

    expect(store.undo()).not.toBeNull();
    expect(shape(tableItems(tableOf(store.part)))).toEqual(['r1', 'r2', 'r3', 'r4']);
    expect(canonicalOoxmlFingerprint(store.part)).toBe(original);
  });
});
