// Table resize ops on rows that a row-level content control wraps.
//
// The fixture comes from `scripts/create-repeating-section-fixtures.mjs`. Its table has a direct
// header row, then a row-level repeating section `rows` (control 1004) whose one item (control
// 1005) wraps three rows. Only the header row is a direct child of `w:tbl`.

import { describe, expect, test } from 'bun:test';
import { readFileSync } from 'node:fs';
import { strFromU8, strToU8, unzipSync, zipSync } from 'fflate';
import { flattenContentControls } from '../package/content-control-nodes.ts';
import { readOoxmlPackage, withPart, writeOoxmlPackage } from '../package/ooxml-package.ts';
import type { OoxmlPackage } from '../package/ooxml-package.ts';
import type { OoxmlNode, OoxmlPart } from '../package/ooxml-tree.ts';
import { applyTreeOp } from '../store/tree-ops.ts';
import { validateTreeOp } from '../store/tree-op-validate.ts';
import type { TreeDocOp } from '../store/tree-op-types.ts';

const FIXTURE = new URL('./fixtures/repeating-sections.docx', import.meta.url);
const DOCUMENT = '/word/document.xml';

function open(bytes: Uint8Array): OoxmlPackage {
  const result = readOoxmlPackage(bytes);
  if (!result.ok) throw new Error(`package read failed: ${result.reason}`);
  return result.package;
}

/** The fixture, with `document.xml` rewritten by `edit` when one is given. */
function fixture(edit?: (xml: string) => string): OoxmlPackage {
  const files = unzipSync(new Uint8Array(readFileSync(FIXTURE)));
  if (edit) {
    const xml = strFromU8(files['word/document.xml']!);
    const edited = edit(xml);
    if (edited === xml) throw new Error('the edit changed nothing');
    files['word/document.xml'] = strToU8(edited);
  }
  return open(zipSync(files));
}

/** The only table of the part and its rows, with row-level controls flattened away. */
interface TableView {
  readonly id: string;
  readonly rows: OoxmlNode[];
  readonly gridColumnIds: string[];
}

function table(part: OoxmlPart): TableView {
  let found: TableView | undefined;
  const visit = (node: OoxmlNode): void => {
    if (node.kind === 'textValue' || found) return;
    if (node.kind === 'table') {
      const rows = flattenContentControls(node.children).filter((row) => row.kind === 'tableRow');
      const grid = childNamed(node, 'tblGrid');
      const gridColumnIds = (grid && grid.kind !== 'textValue' ? grid.children : [])
        .filter((column) => column.kind !== 'textValue' && column.localName === 'gridCol')
        .map((column) => column.id);
      found = { id: node.id, rows, gridColumnIds };
      return;
    }
    for (const child of node.children) visit(child);
  };
  visit(part.root);
  if (!found) throw new Error('no table');
  return found;
}

function childNamed(node: OoxmlNode, localName: string): OoxmlNode | undefined {
  if (node.kind === 'textValue') return undefined;
  return node.children.find((child) => child.kind !== 'textValue' && child.localName === localName);
}

/** The `w:tcW` value of each cell of `row`. */
function cellWidths(row: OoxmlNode): (string | undefined)[] {
  if (row.kind === 'textValue') return [];
  return flattenContentControls(row.children)
    .filter((cell) => cell.kind === 'tableCell')
    .map((cell) => {
      const width = childNamed(childNamed(cell, 'tcPr') ?? cell, 'tcW');
      if (!width || width.kind === 'textValue') return undefined;
      return width.attributes.find((attribute) => attribute.localName === 'w')?.value;
    });
}

function rowHeight(row: OoxmlNode): { val?: string; hRule?: string } | null {
  if (row.kind === 'textValue') return null;
  const trPr = row.children.find(
    (child) => child.kind !== 'textValue' && child.localName === 'trPr'
  );
  if (!trPr || trPr.kind === 'textValue') return null;
  const trHeight = trPr.children.find(
    (child) => child.kind !== 'textValue' && child.localName === 'trHeight'
  );
  if (!trHeight || trHeight.kind === 'textValue') return null;
  const value = (name: string): string | undefined =>
    trHeight.attributes.find((attribute) => attribute.localName === name)?.value;
  return { val: value('val'), hRule: value('hRule') };
}

const resize = (tableId: string, rowId: string, heightTwips: number): TreeDocOp => ({
  op: 'setTableRowHeight',
  tableId,
  rowId,
  heightTwips,
});

describe('setTableRowHeight on a row inside a row-level content control', () => {
  test('sets the height of the wrapped row and keeps the controls', () => {
    const pkg = fixture();
    const before = pkg.parts.get(DOCUMENT)!;
    const { id, rows } = table(before);
    expect(rows.length).toBe(4);
    const wrapped = rows[2]!;
    const op = resize(id, wrapped.id, 600);

    expect(validateTreeOp(before, op)).toBeNull();
    const result = applyTreeOp(before, op);
    if (!result.ok) throw new Error(`op refused: ${result.reason}`);
    const after = table(result.part);
    expect(after.rows.map((row) => row.id)).toEqual(rows.map((row) => row.id));
    expect(rowHeight(after.rows[2]!)).toEqual({ val: '600', hRule: 'exact' });
    for (const at of [0, 1, 3]) expect(rowHeight(after.rows[at]!)).toEqual(rowHeight(rows[at]!));

    // The saved XML keeps both controls around the resized row.
    const saved = writeOoxmlPackage(withPart(pkg, result.part));
    const xml = strFromU8(unzipSync(saved)['word/document.xml']!);
    const section = xml.indexOf('<w:tag w:val="rows"/>');
    const item = xml.indexOf('<w15:repeatingSectionItem/>', section);
    const height = xml.indexOf('<w:trHeight w:hRule="exact" w:val="600"/>');
    expect(section).toBeGreaterThan(-1);
    expect(item).toBeGreaterThan(section);
    expect(height).toBeGreaterThan(item);
    expect(xml.indexOf('</w:sdtContent>', item)).toBeGreaterThan(height);
  });

  test('still resizes a direct row', () => {
    const before = fixture().parts.get(DOCUMENT)!;
    const { id, rows } = table(before);
    const result = applyTreeOp(before, resize(id, rows[0]!.id, 500));
    if (!result.ok) throw new Error(`op refused: ${result.reason}`);
    expect(rowHeight(table(result.part).rows[0]!)).toEqual({ val: '500', hRule: 'exact' });
  });

  test('refuses an unknown row', () => {
    const before = fixture().parts.get(DOCUMENT)!;
    const { id } = table(before);
    expect(validateTreeOp(before, resize(id, 'no-such-row', 500))).toBe('unknown-row');
  });

  test('a contentLocked section refuses the resize and does not change', () => {
    const locked = fixture((xml) =>
      xml.replace('<w:id w:val="1004"/>', '<w:id w:val="1004"/><w:lock w:val="contentLocked"/>')
    );
    const before = locked.parts.get(DOCUMENT)!;
    const { id, rows } = table(before);
    const op = resize(id, rows[1]!.id, 600);
    expect(validateTreeOp(before, op)).toBe('locked');
    const result = applyTreeOp(before, op);
    expect(result.ok).toBe(false);
  });
});

describe('column resize ops on a table with rows inside a row-level content control', () => {
  function applied(part: OoxmlPart, op: TreeDocOp): OoxmlPart {
    expect(validateTreeOp(part, op)).toBeNull();
    const result = applyTreeOp(part, op);
    if (!result.ok) throw new Error(`op refused: ${result.reason}`);
    return result.part;
  }

  test('setTableColumnWidths sets the cell widths of every row', () => {
    const before = fixture().parts.get(DOCUMENT)!;
    const { id, rows, gridColumnIds } = table(before);
    // The header, a wrapped row with three cells, and two wrapped rows with one cell over the grid.
    expect(rows.map(cellWidths)).toEqual([
      ['3120', '3120', '3120'],
      ['3120', '3120', '3120'],
      ['9360'],
      ['9360'],
    ]);
    const after = applied(before, {
      op: 'setTableColumnWidths',
      tableId: id,
      leftGridColumnId: gridColumnIds[0]!,
      rightGridColumnId: gridColumnIds[1]!,
      leftWidthTwips: 4000,
      rightWidthTwips: 2240,
    });
    const view = table(after);
    expect(view.rows.length).toBe(rows.length);
    expect(view.rows.map(cellWidths)).toEqual([
      ['4000', '2240', '3120'],
      ['4000', '2240', '3120'],
      ['9360'],
      ['9360'],
    ]);
  });

  test('setTableRightEdgeWidth sets the last cell width of every row', () => {
    const before = fixture().parts.get(DOCUMENT)!;
    const { id, rows, gridColumnIds } = table(before);
    const after = applied(before, {
      op: 'setTableRightEdgeWidth',
      tableId: id,
      gridColumnId: gridColumnIds[2]!,
      columnWidthTwips: 2000,
      tableWidthTwips: 8240,
    });
    const view = table(after);
    expect(view.rows.length).toBe(rows.length);
    expect(view.rows.map(cellWidths)).toEqual([
      ['3120', '3120', '2000'],
      ['3120', '3120', '2000'],
      ['8240'],
      ['8240'],
    ]);
  });

  test('a wrapped row whose cells do not fill the grid refuses the resize', () => {
    // The first wrapped row loses one cell: its cells cover two of the three grid columns.
    const broken = fixture((xml) => {
      const item = xml.indexOf('<w15:repeatingSectionItem/>');
      const cell = xml.indexOf('<w:tc>', xml.indexOf('<w:tr>', item));
      const end = xml.indexOf('</w:tc>', cell) + '</w:tc>'.length;
      return xml.slice(0, cell) + xml.slice(end);
    });
    const before = broken.parts.get(DOCUMENT)!;
    const { id, gridColumnIds } = table(before);
    const op: TreeDocOp = {
      op: 'setTableColumnWidths',
      tableId: id,
      leftGridColumnId: gridColumnIds[0]!,
      rightGridColumnId: gridColumnIds[1]!,
      leftWidthTwips: 4000,
      rightWidthTwips: 2240,
    };
    expect(validateTreeOp(before, op)).toBe('tree-invariant');
  });
});
