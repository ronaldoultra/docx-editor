// Row-level content controls get boundary records (`report-template-designer` task 4.1).
//
// A row-level `w:sdt` is a child of `w:tbl` beside its `w:tr` siblings. The boundary walk used
// to visit only `w:tr` children of a table, so a row band had no record, and no chrome could
// point at it. These tests pin one record per row-level control, nested by depth, with one
// fragment per page that the band reaches.

import { describe, expect, test } from 'bun:test';
import { readOoxmlPart, type OoxmlPart } from '../../store/package/ooxml-tree.ts';
import { contentControlsInLayout } from '../semantic-interaction.ts';
import { createFixedMeasurer, layoutSemanticDocument } from '../index.ts';

const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const measurer = createFixedMeasurer(6, 14);

function row(text: string): string {
  return `<w:tr><w:tc><w:tcPr><w:tcW w:w="4000" w:type="dxa"/></w:tcPr><w:p><w:r><w:t>${text}</w:t></w:r></w:p></w:tc></w:tr>`;
}

function band(tag: string, content: string): string {
  return `<w:sdt><w:sdtPr><w:tag w:val="${tag}"/></w:sdtPr><w:sdtContent>${content}</w:sdtContent></w:sdt>`;
}

function document(rows: string): OoxmlPart {
  const result = readOoxmlPart(
    `<w:document xmlns:w="${W}"><w:body><w:tbl><w:tblGrid><w:gridCol w:w="4000"/></w:tblGrid>` +
      `${rows}</w:tbl><w:p/><w:sectPr><w:pgSz w:w="12240" w:h="15840"/>` +
      '<w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720"/>' +
      '</w:sectPr></w:body></w:document>',
    { name: '/word/document.xml', contentType: 'app/xml' }
  );
  if (!result.ok) throw new Error(result.reason);
  return result.part;
}

describe('row-level content control boundaries', () => {
  test('nested row bands each get a row-level record', () => {
    const part = document(
      row('head') + band('dx:list:dias', row('day') + band('dx:list:vendas', row('sale')))
    );
    const layout = layoutSemanticDocument(part, 1, { measurer });
    const rows = contentControlsInLayout(layout).filter((control) => control.level === 'row');
    expect(rows.map((control) => [control.tag, control.nestingDepth])).toEqual([
      ['dx:list:dias', 0],
      ['dx:list:vendas', 1],
    ]);
    const [dias, vendas] = rows;
    expect(dias!.fragments).toHaveLength(1);
    const outer = dias!.fragments[0]!.box;
    const inner = vendas!.fragments[0]!.box;
    expect(inner.y).toBeGreaterThan(outer.y);
    expect(inner.y + inner.height).toBeLessThanOrEqual(outer.y + outer.height);
    expect(layout.pages[0]!.contentControls?.map((control) => control.tag)).toContain(
      'dx:list:vendas'
    );
  });

  test('a band that breaks across pages has one fragment on each page', () => {
    const rows = Array.from({ length: 80 }, (_unused, index) => row(`line ${index}`)).join('');
    const layout = layoutSemanticDocument(document(band('dx:list:items', rows)), 1, { measurer });
    expect(layout.pages.length).toBeGreaterThan(1);
    const items = contentControlsInLayout(layout).find((control) => control.level === 'row')!;
    expect(items.fragments.map((fragment) => fragment.pageIndex)).toEqual(
      layout.pages.map((page) => page.index)
    );
  });
});
