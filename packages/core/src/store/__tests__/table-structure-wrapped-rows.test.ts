// Structural table ops on rows that a row-level content control (`CT_SdtRow`) wraps.
//
// A report template keeps its list rows in a `dx:list` control around `w:tr`, and Word keeps
// the rows of a repeating section the same way. Row, column, merge, split, and table property
// ops act on those rows as on direct rows, and keep the controls around them.
//
// The fixture comes from `scripts/create-repeating-section-fixtures.mjs`. Its table has a direct
// header row, then a repeating section `rows` (control 1004) whose one item (control 1005) wraps
// three rows. The first wrapped row has three cells; the other two span the three columns.

import { describe, expect, test } from 'bun:test';
import { readFileSync } from 'node:fs';
import { strFromU8, strToU8, unzipSync, zipSync } from 'fflate';
import { flattenContentControls } from '../package/content-control-nodes.ts';
import { readOoxmlPackage, type OoxmlPackage } from '../package/ooxml-package.ts';
import type { OoxmlNode, OoxmlPart } from '../package/ooxml-tree.ts';
import { applyTreeOp } from '../store/tree-ops.ts';
import { validateTreeOp } from '../store/tree-op-validate.ts';
import type { TreeDocOp } from '../store/tree-op-types.ts';

const FIXTURE = new URL('./fixtures/repeating-sections.docx', import.meta.url);
const DOCUMENT = '/word/document.xml';

/** The fixture body part, with `document.xml` rewritten by `edit` when one is given. */
function part(edit?: (xml: string) => string): OoxmlPart {
  const files = unzipSync(new Uint8Array(readFileSync(FIXTURE)));
  if (edit) {
    const xml = strFromU8(files['word/document.xml']!);
    const edited = edit(xml);
    if (edited === xml) throw new Error('the edit changed nothing');
    files['word/document.xml'] = strToU8(edited);
  }
  const result = readOoxmlPackage(zipSync(files));
  if (!result.ok) throw new Error(`package read failed: ${result.reason}`);
  return (result.package as OoxmlPackage).parts.get(DOCUMENT)!;
}

const cell = (text: string) => `<w:tc><w:p><w:r><w:t>${text}</w:t></w:r></w:p></w:tc>`;
const row = (...texts: string[]) => `<w:tr>${texts.map(cell).join('')}</w:tr>`;

/** A cell with one inline `dx:field` control, locked as `fieldLock` gives. */
const fieldCell = (path: string, fieldLock: string) =>
  `<w:tc><w:p><w:sdt><w:sdtPr><w:tag w:val="dx:field:${path}"/>${fieldLock}<w:text/></w:sdtPr>` +
  `<w:sdtContent><w:r><w:t>${path}</w:t></w:r></w:sdtContent></w:sdt></w:p></w:tc>`;

/**
 * A list table as the report designer writes it: a header row and a one-row `dx:list` band. With
 * `fieldLock`, the band cells hold `dx:field` controls with that lock, as the designer inserts.
 */
function listTable(lock = '', fieldLock: string | null = null): OoxmlPart {
  const band =
    fieldLock === null
      ? row('name', 'total')
      : `<w:tr>${fieldCell('name', fieldLock)}${fieldCell('total', fieldLock)}</w:tr>`;
  return part((xml) =>
    xml.replace(
      /<w:tbl>.*<\/w:tbl>/s,
      '<w:tbl><w:tblPr><w:tblW w:w="0" w:type="auto"/></w:tblPr>' +
        '<w:tblGrid><w:gridCol w:w="3000"/><w:gridCol w:w="3000"/></w:tblGrid>' +
        row('Name', 'Total') +
        `<w:sdt><w:sdtPr><w:tag w:val="dx:list:items"/><w:id w:val="7"/>${lock}</w:sdtPr>` +
        `<w:sdtContent>${band}</w:sdtContent></w:sdt></w:tbl>`
    )
  );
}

interface TableView {
  readonly id: string;
  readonly node: OoxmlNode;
  /** Every row, with the controls flattened away. */
  readonly rows: OoxmlNode[];
  readonly gridColumnIds: string[];
}

function table(at: OoxmlPart): TableView {
  let found: TableView | undefined;
  const visit = (node: OoxmlNode): void => {
    if (node.kind === 'textValue' || found) return;
    if (node.kind === 'table') {
      const rows = flattenContentControls(node.children).filter(
        (child) => child.kind === 'tableRow'
      );
      const grid = childNamed(node, 'tblGrid');
      const gridColumnIds = (grid && grid.kind !== 'textValue' ? grid.children : [])
        .filter((column) => column.kind !== 'textValue' && column.localName === 'gridCol')
        .map((column) => column.id);
      found = { id: node.id, node, rows, gridColumnIds };
      return;
    }
    for (const child of node.children) visit(child);
  };
  visit(at.root);
  if (!found) throw new Error('no table');
  return found;
}

function childNamed(node: OoxmlNode, localName: string): OoxmlNode | undefined {
  if (node.kind === 'textValue') return undefined;
  return node.children.find((child) => child.kind !== 'textValue' && child.localName === localName);
}

function cellsOf(rowNode: OoxmlNode): OoxmlNode[] {
  if (rowNode.kind === 'textValue') return [];
  return rowNode.children.filter((child) => child.kind === 'tableCell');
}

/** The text of each cell of each row. */
function texts(view: TableView): string[][] {
  const text = (node: OoxmlNode): string =>
    node.kind === 'textValue' ? node.value : node.children.map(text).join('');
  return view.rows.map((rowNode) => cellsOf(rowNode).map(text));
}

/**
 * The outline of the table's direct children: `tr` for a direct row, and `sdt[...]` with the
 * outline of the content for a control.
 */
function outline(nodes: readonly OoxmlNode[]): string[] {
  const out: string[] = [];
  for (const node of nodes) {
    if (node.kind === 'textValue') continue;
    if (node.kind === 'tableRow') out.push('tr');
    else if (node.kind === 'contentControl' || node.localName === 'sdt') {
      const content = node.children.find(
        (child) =>
          child.kind !== 'textValue' &&
          (child.kind === 'contentControlContent' || child.localName === 'sdtContent')
      );
      out.push(
        `sdt[${outline(content && content.kind !== 'textValue' ? content.children : []).join(',')}]`
      );
    }
  }
  return out;
}

function apply(before: OoxmlPart, op: TreeDocOp): OoxmlPart {
  expect(validateTreeOp(before, op)).toBeNull();
  const result = applyTreeOp(before, op);
  if (!result.ok) throw new Error(`op refused: ${result.reason}`);
  return result.part;
}

describe('row ops on a row inside a row-level content control', () => {
  test('insert below puts the new row in the same control', () => {
    const before = part();
    const view = table(before);
    const after = table(
      apply(before, {
        op: 'insertTableRow',
        tableId: view.id,
        rowId: view.rows[1]!.id,
        where: 'below',
      })
    );
    expect(after.rows.length).toBe(5);
    expect(outline(after.node.kind === 'textValue' ? [] : after.node.children)).toEqual([
      'tr',
      'sdt[sdt[tr,tr,tr,tr]]',
    ]);
    expect(cellsOf(after.rows[2]!).length).toBe(3);
  });

  test('insert above the first wrapped row puts the new row in the control', () => {
    const before = listTable();
    const view = table(before);
    const after = table(
      apply(before, {
        op: 'insertTableRow',
        tableId: view.id,
        rowId: view.rows[1]!.id,
        where: 'above',
      })
    );
    expect(outline(after.node.kind === 'textValue' ? [] : after.node.children)).toEqual([
      'tr',
      'sdt[tr,tr]',
    ]);
    expect(texts(after)).toEqual([
      ['Name', 'Total'],
      ['', ''],
      ['name', 'total'],
    ]);
  });

  test('delete removes a wrapped row and keeps the control', () => {
    const before = part();
    const view = table(before);
    const after = table(
      apply(before, { op: 'deleteTableRow', tableId: view.id, rowId: view.rows[2]!.id })
    );
    expect(after.rows.map((rowNode) => rowNode.id)).toEqual(
      [0, 1, 3].map((at) => view.rows[at]!.id)
    );
    expect(outline(after.node.kind === 'textValue' ? [] : after.node.children)).toEqual([
      'tr',
      'sdt[sdt[tr,tr]]',
    ]);
  });

  test('delete of the last row of a control removes the control too', () => {
    const before = listTable();
    const view = table(before);
    const after = table(
      apply(before, { op: 'deleteTableRow', tableId: view.id, rowId: view.rows[1]!.id })
    );
    expect(outline(after.node.kind === 'textValue' ? [] : after.node.children)).toEqual(['tr']);
  });

  test('a content-locked control refuses a row insert and a row delete', () => {
    const before = listTable('<w:lock w:val="contentLocked"/>');
    const view = table(before);
    const rowId = view.rows[1]!.id;
    expect(
      validateTreeOp(before, { op: 'insertTableRow', tableId: view.id, rowId, where: 'below' })
    ).toBe('locked');
    expect(validateTreeOp(before, { op: 'deleteTableRow', tableId: view.id, rowId })).toBe(
      'locked'
    );
  });

  test('a content-locked field in a cell lets the row ops through, as in Word', () => {
    const before = listTable('', '<w:lock w:val="contentLocked"/>');
    const view = table(before);
    const rowId = view.rows[1]!.id;
    const tableId = view.id;
    expect(validateTreeOp(before, { op: 'deleteTableRow', tableId, rowId })).toBeNull();
    expect(
      validateTreeOp(before, { op: 'insertTableRow', tableId, rowId, where: 'below' })
    ).toBeNull();
    const gridColumnId = view.gridColumnIds[1]!;
    expect(
      validateTreeOp(before, { op: 'insertTableColumn', tableId, gridColumnId, where: 'right' })
    ).toBeNull();
    expect(validateTreeOp(before, { op: 'deleteTableColumn', tableId, gridColumnId })).toBeNull();
    const after = table(apply(before, { op: 'deleteTableRow', tableId, rowId }));
    expect(outline(after.node.kind === 'textValue' ? [] : after.node.children)).toEqual(['tr']);
  });

  test('a field in a cell that refuses removal still refuses the row delete', () => {
    const before = listTable('', '<w:lock w:val="sdtLocked"/>');
    const view = table(before);
    const rowId = view.rows[1]!.id;
    expect(validateTreeOp(before, { op: 'deleteTableRow', tableId: view.id, rowId })).toBe(
      'locked'
    );
    expect(
      validateTreeOp(before, { op: 'insertTableRow', tableId: view.id, rowId, where: 'below' })
    ).toBeNull();
  });
});

describe('column ops on a table with wrapped rows', () => {
  test('insert adds a cell to every row, the wrapped rows too', () => {
    const before = listTable();
    const view = table(before);
    const after = table(
      apply(before, {
        op: 'insertTableColumn',
        tableId: view.id,
        gridColumnId: view.gridColumnIds[1]!,
        where: 'right',
      })
    );
    expect(texts(after)).toEqual([
      ['Name', 'Total', ''],
      ['name', 'total', ''],
    ]);
    expect(outline(after.node.kind === 'textValue' ? [] : after.node.children)).toEqual([
      'tr',
      'sdt[tr]',
    ]);
  });

  test('delete removes the cell of every row, the wrapped rows too', () => {
    const before = listTable();
    const view = table(before);
    const after = table(
      apply(before, {
        op: 'deleteTableColumn',
        tableId: view.id,
        gridColumnId: view.gridColumnIds[0]!,
      })
    );
    expect(texts(after)).toEqual([['Total'], ['total']]);
  });

  test('delete in a table with spanning wrapped rows narrows the spans', () => {
    const before = part();
    const view = table(before);
    const after = table(
      apply(before, {
        op: 'deleteTableColumn',
        tableId: view.id,
        gridColumnId: view.gridColumnIds[2]!,
      })
    );
    expect(after.gridColumnIds.length).toBe(2);
    expect(after.rows.map((rowNode) => cellsOf(rowNode).length)).toEqual([2, 2, 1, 1]);
    expect(outline(after.node.kind === 'textValue' ? [] : after.node.children)).toEqual([
      'tr',
      'sdt[sdt[tr,tr,tr]]',
    ]);
  });
});

describe('merge, split, and table properties on wrapped rows', () => {
  test('merge joins two cells of a wrapped row and keeps the control', () => {
    const before = listTable();
    const view = table(before);
    const cellIds = cellsOf(view.rows[1]!).map((node) => node.id);
    const after = table(apply(before, { op: 'mergeTableCells', tableId: view.id, cellIds }));
    expect(after.rows.map((rowNode) => cellsOf(rowNode).length)).toEqual([2, 1]);
    expect(outline(after.node.kind === 'textValue' ? [] : after.node.children)).toEqual([
      'tr',
      'sdt[tr]',
    ]);
  });

  test('split of a wrapped cell into two rows puts the new row in the control', () => {
    const before = listTable();
    const view = table(before);
    const cellId = cellsOf(view.rows[1]!)[0]!.id;
    const after = table(
      apply(before, { op: 'splitTableCell', tableId: view.id, cellId, rows: 2, columns: 1 })
    );
    expect(outline(after.node.kind === 'textValue' ? [] : after.node.children)).toEqual([
      'tr',
      'sdt[tr,tr]',
    ]);
  });

  test('header rows and column widths reach the wrapped rows', () => {
    const before = listTable();
    const view = table(before);
    const after = table(
      apply(before, {
        op: 'setTableProperties',
        tableId: view.id,
        headerRowCount: 2,
        columnWidthsTwips: [2000, 4000],
      })
    );
    for (const rowNode of after.rows) {
      expect(childNamed(childNamed(rowNode, 'trPr') ?? rowNode, 'tblHeader')).toBeDefined();
      const widths = cellsOf(rowNode).map((node) => {
        const width = childNamed(childNamed(node, 'tcPr') ?? node, 'tcW');
        return width && width.kind !== 'textValue'
          ? width.attributes.find((attribute) => attribute.localName === 'w')?.value
          : undefined;
      });
      expect(widths).toEqual(['2000', '4000']);
    }
    expect(outline(after.node.kind === 'textValue' ? [] : after.node.children)).toEqual([
      'tr',
      'sdt[tr]',
    ]);
  });
});
