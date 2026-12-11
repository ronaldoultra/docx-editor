// The nodes of a list table (`report-template-designer` "Insert a list table", design D2):
// the shape that `listTableNodes` builds, and that the store takes it with one
// `insertFragment`.

import { describe, expect, test } from 'bun:test';
import { strToU8, zipSync } from 'fflate';
import { openTreeSession } from '../../binding/tree-session.ts';
import {
  contentControlLevelOf,
  contentControlPropertiesOf,
  contentControlsIn,
} from '../../store/package/content-control-nodes.ts';
import type { OoxmlElement, OoxmlNode } from '../../store/package/ooxml-tree.ts';
import { paragraphTextOf } from '../../store/store/paragraph-model-text.ts';
import { listTableNodes, type ListTableNodesSpec } from '../template-designer-table.ts';

const SPEC: ListTableNodesSpec = {
  band: { tag: 'dx:list:vendas', title: 'Lista: vendas' },
  columns: [
    { label: 'Nota', field: { tag: 'dx:field:NOTA', title: 'NOTA', placeholder: 'NOTA' } },
    {
      label: 'Total <R$>',
      field: { tag: 'dx:field:TOTAL', title: 'TOTAL', placeholder: 'TOTAL' },
      total: { tag: 'dx:sum:vendas.TOTAL', title: 'Soma: vendas.TOTAL', placeholder: 'TOTAL' },
    },
  ],
  widthsTwips: [4000, 5000],
  totals: { label: 'Total' },
  styleId: 'TableGrid',
};

function elements(node: OoxmlNode): OoxmlElement[] {
  return node.kind === 'textValue' ? [] : (node.children as OoxmlElement[]);
}

function named(node: OoxmlNode, localName: string): OoxmlElement[] {
  return elements(node).filter((child) => child.localName === localName);
}

function attr(node: OoxmlNode, localName: string): string | undefined {
  return node.kind === 'textValue'
    ? undefined
    : node.attributes.find((attribute) => attribute.localName === localName)?.value;
}

function textOf(node: OoxmlNode): string {
  if (node.kind === 'textValue') return node.value;
  return node.children.map(textOf).join('');
}

/** The cell texts of a row, one for each `w:tc`. */
function cellTexts(row: OoxmlNode): string[] {
  return named(row, 'tc').map(textOf);
}

describe('listTableNodes', () => {
  test('the table has a style, a grid, a header row, a row band, and a totals row', () => {
    const table = listTableNodes(SPEC);
    expect(table.kind).toBe('table');
    expect(elements(table).map((child) => child.localName)).toEqual([
      'tblPr',
      'tblGrid',
      'tr',
      'sdt',
      'tr',
    ]);
    const [properties] = named(table, 'tblPr');
    expect(elements(properties!).map((child) => child.localName)).toEqual([
      'tblStyle',
      'tblW',
      'tblLook',
    ]);
    expect(attr(named(properties!, 'tblStyle')[0]!, 'val')).toBe('TableGrid');
    const grid = named(table, 'tblGrid')[0]!;
    expect(named(grid, 'gridCol').map((col) => attr(col, 'w'))).toEqual(['4000', '5000']);
  });

  test('the header row repeats on each page and holds the labels as text', () => {
    const header = named(listTableNodes(SPEC), 'tr')[0]!;
    const mark = named(header, 'trPr')[0]!;
    expect(named(mark, 'tblHeader')).toHaveLength(1);
    expect(cellTexts(header)).toEqual(['Nota', 'Total <R$>']);
    const widths = named(header, 'tc').map((tc) =>
      attr(named(named(tc, 'tcPr')[0]!, 'tcW')[0]!, 'w')
    );
    expect(widths).toEqual(['4000', '5000']);
  });

  test('the row band is a rich text control that holds one row of locked field controls', () => {
    const band = named(listTableNodes(SPEC), 'sdt')[0]!;
    const properties = contentControlPropertiesOf(band);
    expect(properties).toMatchObject({
      tag: 'dx:list:vendas',
      alias: 'Lista: vendas',
      type: 'richText',
    });
    expect(properties.lock).toBe('unlocked');
    const content = named(band, 'sdtContent')[0]!;
    const [fieldsRow] = named(content, 'tr');
    const fields = named(fieldsRow!, 'tc').map((tc) => named(named(tc, 'p')[0]!, 'sdt')[0]!);
    expect(fields.map((field) => contentControlPropertiesOf(field))).toMatchObject([
      { tag: 'dx:field:NOTA', alias: 'NOTA', type: 'plainText', lock: 'contentLocked' },
      { tag: 'dx:field:TOTAL', alias: 'TOTAL', type: 'plainText', lock: 'contentLocked' },
    ]);
    expect(fields.map((field) => contentControlPropertiesOf(field).showingPlaceholder)).toEqual([
      true,
      true,
    ]);
    expect(fields.map(textOf)).toEqual(['NOTA', 'TOTAL']);
    for (const field of fields) expect(contentControlPropertiesOf(field).id).toBeUndefined();
  });

  test('the totals row is outside the band, with the label in the first column with no total', () => {
    const rows = named(listTableNodes(SPEC), 'tr');
    expect(rows).toHaveLength(2);
    const totals = rows[1]!;
    expect(named(totals, 'trPr')).toHaveLength(0);
    expect(cellTexts(totals)).toEqual(['Total', 'TOTAL']);
    const sum = named(named(named(totals, 'tc')[1]!, 'p')[0]!, 'sdt')[0]!;
    expect(contentControlPropertiesOf(sum)).toMatchObject({
      tag: 'dx:sum:vendas.TOTAL',
      type: 'plainText',
      lock: 'contentLocked',
    });
  });

  test('no totals and no style give two rows and no tblStyle', () => {
    const table = listTableNodes({ ...SPEC, totals: null, styleId: null });
    expect(named(table, 'tr')).toHaveLength(1);
    expect(named(table, 'sdt')).toHaveLength(1);
    expect(named(named(table, 'tblPr')[0]!, 'tblStyle')).toHaveLength(0);
  });

  test('every column with a total gives a totals row with no label', () => {
    const columns = SPEC.columns.map((column) => ({
      ...column,
      total: { tag: `dx:sum:${column.label}`, title: column.label, placeholder: column.label },
    }));
    const totals = named(listTableNodes({ ...SPEC, columns }), 'tr')[1]!;
    expect(cellTexts(totals)).toEqual(['Nota', 'Total <R$>']);
  });

  test('a spec with no column or a missing width throws', () => {
    expect(() => listTableNodes({ ...SPEC, columns: [], widthsTwips: [] })).toThrow();
    expect(() => listTableNodes({ ...SPEC, widthsTwips: [4000] })).toThrow();
  });
});

const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';

function docxBytes(body: string): Uint8Array {
  const WML = 'application/vnd.openxmlformats-officedocument.wordprocessingml';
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
    'word/document.xml': `<w:document xmlns:w="${W}" xmlns:r="${R}"><w:body>${body}<w:sectPr/></w:body></w:document>`,
  };
  const entries: Record<string, Uint8Array> = {};
  for (const [name, xml] of Object.entries(files)) entries[name] = strToU8(xml);
  return zipSync(entries);
}

describe('listTableNodes in the store', () => {
  test('one insertFragment lands the table with a row-level band and inline fields', () => {
    const opened = openTreeSession(
      docxBytes('<w:p><w:r><w:t xml:space="preserve">Before after</w:t></w:r></w:p>')
    );
    if (!opened.ok) throw new Error(opened.reason);
    const session = opened.session;
    const [paragraphId] = session.paragraphIdsIn();
    const result = session.applyTreeOps(
      [
        {
          op: 'insertFragment',
          paragraphId: paragraphId!,
          offset: 7,
          blocks: [listTableNodes(SPEC)],
        },
      ],
      null,
      null
    );
    expect(result.rejected).toBe(false);
    const part = session.part();
    const controls = contentControlsIn(part.root).map((entry) => [
      contentControlPropertiesOf(entry.node).tag,
      contentControlLevelOf(entry.node),
    ]);
    expect(controls).toEqual([
      ['dx:list:vendas', 'row'],
      ['dx:field:NOTA', 'inline'],
      ['dx:field:TOTAL', 'inline'],
      ['dx:sum:vendas.TOTAL', 'inline'],
    ]);
    const body = elements(part.root)[0]!;
    expect(elements(body).map((child) => child.localName)).toEqual(['p', 'tbl', 'p', 'sectPr']);
    const [head, , tail] = elements(body);
    expect(paragraphTextOf(part, head!.id)).toBe('Before ');
    expect(paragraphTextOf(part, tail!.id)).toBe('after');
  });
});
