// The marker collector (`template-report-generation` task 2.4).

import { describe, expect, test } from 'bun:test';
import { readFileSync } from 'node:fs';
import { readOoxmlPackage } from '../../store/package/ooxml-package.ts';
import { collectTemplateMarkers, MAX_TEMPLATE_MARKERS } from '../template-markers.ts';
import { cell, fieldParagraph, p, run, sdt, tbl, templateDocx, tr } from './template-docx.ts';

const FIXTURE = new URL('./fixtures/template-sales-by-date.docx', import.meta.url);

function fixture() {
  const result = readOoxmlPackage(new Uint8Array(readFileSync(FIXTURE)));
  if (!result.ok) throw new Error(result.reason);
  return result.package;
}

/** Texts of the first paragraph of each cell of each row, for row assertions. */
function rowTexts(rows: readonly { children: readonly unknown[] }[]): string[] {
  return rows.map(
    (row) =>
      JSON.stringify(row)
        .match(/"value":"([^"]*)"/g)
        ?.join('|') ?? ''
  );
}

describe('collectTemplateMarkers: template-sales-by-date.docx', () => {
  const { markers, problems, truncated } = collectTemplateMarkers(fixture());
  const byTag = (tag: string) => {
    const found = markers.filter((marker) => marker.tag === tag);
    if (found.length === 0) throw new Error(`no marker ${tag}`);
    return found;
  };

  test('no problems, no truncation', () => {
    expect(problems).toEqual([]);
    expect(truncated).toBe(false);
  });

  test('body markers come first, then header markers', () => {
    const stories = markers.map((marker) => marker.story);
    const firstHeader = stories.indexOf('header');
    expect(firstHeader).toBeGreaterThan(0);
    expect(stories.slice(firstHeader).every((story) => story === 'header')).toBe(true);
    expect(markers.filter((marker) => marker.story === 'header').map((m) => m.tag)).toEqual([
      'dx:field:company',
      'dx:field:title',
      'dx:field:period.start',
      'dx:field:period.end',
      'dx:sys:now',
    ]);
    expect(markers.find((marker) => marker.story === 'header')?.partName).toBe('/word/header1.xml');
  });

  test('indexes follow document order', () => {
    markers.forEach((marker, index) => expect(marker.index).toBe(index));
  });

  test('the dias band holds four rows and nests vendas, which nests produtos', () => {
    const [dias] = byTag('dx:list:dias');
    const [vendas] = byTag('dx:list:vendas');
    const [produtos] = byTag('dx:list:produtos');
    expect(dias!.level).toBe('row');
    expect(dias!.prototype?.form).toBe('content');
    expect(dias!.prototype?.itemCount).toBe(1);
    // Date row, sale row, product row, footer row.
    expect(dias!.prototype?.rows).toHaveLength(4);
    expect(vendas!.prototype?.rows).toHaveLength(2);
    expect(produtos!.prototype?.rows).toHaveLength(1);
    expect(vendas!.parent).toBe(dias!.index);
    expect(produtos!.parent).toBe(vendas!.index);
    expect([dias!.listDepth, vendas!.listDepth, produtos!.listDepth]).toEqual([1, 2, 3]);
    expect([dias!.depth, vendas!.depth, produtos!.depth]).toEqual([0, 1, 2]);
    expect(rowTexts(dias!.prototype!.rows)[0]).toContain('Data: ');
    expect(rowTexts(dias!.prototype!.rows)[3]).toContain('Vendas no dia: ');
  });

  test('fields know their enclosing list', () => {
    const [vendas] = byTag('dx:list:vendas');
    const [cliente] = byTag('dx:field:CLIENTE');
    expect(cliente!.parent).toBe(vendas!.index);
    expect(cliente!.level).toBe('inline');
    expect(cliente!.listDepth).toBe(2);
    // The grand total reads through the lists from the root.
    const [total] = byTag('dx:sum:dias.vendas.TOTAL');
    expect(total!.kind).toBe('sum');
    expect(total!.parent).toBeNull();
    expect(total!.listDepth).toBe(0);
    // The day total sits in the dias band, outside the vendas band that it reads.
    const [dayTotal] = byTag('dx:sum:vendas.TOTAL');
    expect(dayTotal!.parent).toBe(byTag('dx:list:dias')[0]!.index);
    expect(dayTotal!.listDepth).toBe(1);
  });

  test('the no-data row is a row-level unless marker at the top', () => {
    const [unless] = byTag('dx:unless:dias');
    expect(unless!.kind).toBe('unless');
    expect(unless!.level).toBe('row');
    expect(unless!.parent).toBeNull();
    expect(unless!.prototype).toBeUndefined();
  });

  test('a field reused in two lists is two markers', () => {
    // QTD sits in vendas, produtos, formas, and prazos.
    expect(byTag('dx:field:QTD')).toHaveLength(4);
  });
});

describe('collectTemplateMarkers: bands', () => {
  test('a band with a nested band', () => {
    const body = tbl(
      tr(cell('Head'), cell('Head')) +
        sdt(
          'dx:list:groups',
          tr(cell('Group'), cell('')) +
            sdt('dx:list:items', tr(cell('Item'), cell(''))) +
            tr(cell('Footer'), cell(''))
        ) +
        tr(cell('Total'), cell(''))
    );
    const { markers, problems } = collectTemplateMarkers(
      templateDocx({ body: p('') + body + p('') })
    );
    expect(problems).toEqual([]);
    const [groups, items] = markers;
    expect(groups!.prototype?.rows).toHaveLength(3);
    expect(items!.prototype?.rows).toHaveLength(1);
    expect(items!.parent).toBe(groups!.index);
    expect(items!.listDepth).toBe(2);
  });

  const restart = '<w:vMerge w:val="restart"/>';
  const proceed = '<w:vMerge/>';

  test('a vertical merge that leaves a band at the bottom', () => {
    const body = tbl(
      sdt('dx:list:sales', tr(cell('Sale'), cell('A', restart))) +
        tr(cell('Next'), cell('', proceed))
    );
    const { problems } = collectTemplateMarkers(templateDocx({ body: body + p('') }));
    expect(problems).toEqual([
      expect.objectContaining({
        code: 'unsupported-prototype-content',
        tag: 'dx:list:sales',
        detail: 'vertical-merge-crosses-band',
      }),
    ]);
  });

  test('a vertical merge that enters a band from above', () => {
    const body = tbl(
      tr(cell('Head'), cell('A', restart)) + sdt('dx:if:show', tr(cell('Row'), cell('', proceed)))
    );
    const { problems } = collectTemplateMarkers(templateDocx({ body: body + p('') }));
    expect(problems.map((problem) => [problem.code, problem.tag])).toEqual([
      ['unsupported-prototype-content', 'dx:if:show'],
    ]);
  });

  test('a vertical merge inside a band is allowed', () => {
    const body = tbl(
      sdt(
        'dx:list:sales',
        tr(cell('Sale'), cell('A', restart)) + tr(cell('More'), cell('', proceed))
      ) + tr(cell('Total'), cell(''))
    );
    const { problems } = collectTemplateMarkers(templateDocx({ body: body + p('') }));
    expect(problems).toEqual([]);
  });

  test('a repeating section list: the first item is the prototype', () => {
    const item = (text: string, field: string) =>
      sdt(
        '',
        tr(cell(text), cell(sdt(`dx:field:${field}`, run(field), '<w:text/>'))),
        '<w15:repeatingSectionItem/>'
      );
    const body = tbl(
      sdt(
        'dx:list:products',
        item('First', 'name') + item('Second', 'other'),
        '<w15:repeatingSection/>'
      )
    );
    const { markers, problems } = collectTemplateMarkers(templateDocx({ body: body + p('') }));
    expect(problems).toEqual([]);
    const [list] = markers;
    expect(list!.controlType).toBe('repeatingSection');
    expect(list!.prototype?.form).toBe('repeatingSection');
    expect(list!.prototype?.itemCount).toBe(2);
    expect(list!.prototype?.rows).toHaveLength(1);
    // Markers in the second item are not part of the prototype.
    expect(markers.map((marker) => marker.tag)).toEqual(['dx:list:products', 'dx:field:name']);
  });
});

describe('collectTemplateMarkers: stories and tags', () => {
  test('markers in a header and a footer', () => {
    const pkg = templateDocx({
      body: fieldParagraph('customer.name'),
      headers: [fieldParagraph('company'), fieldParagraph('firstPageTitle')],
      footers: [p(run('Page footer ') + sdt('dx:field:$.company', run('x'), '<w:text/>'))],
    });
    const { markers, problems } = collectTemplateMarkers(pkg);
    expect(problems).toEqual([]);
    expect(markers.map((marker) => [marker.story, marker.partName, marker.path.text])).toEqual([
      ['body', '/word/document.xml', 'customer.name'],
      ['header', '/word/header1.xml', 'company'],
      ['header', '/word/header2.xml', 'firstPageTitle'],
      ['footer', '/word/footer1.xml', '$.company'],
    ]);
    expect(markers[3]!.path.root).toBe(true);
  });

  test('ordinary controls are ignored, and bad dx: tags are problems', () => {
    const pkg = templateDocx({
      body:
        p(sdt('status', run('x'), '<w:text/>')) +
        p(sdt('dx:loop:items', run('x'))) +
        p(sdt('dx:field:item.__proto__', run('x'))),
      footers: [p(sdt('DX:field:name', run('x')))],
    });
    const { markers, problems } = collectTemplateMarkers(pkg);
    expect(markers).toEqual([]);
    expect(problems.map((problem) => [problem.code, problem.tag, problem.detail])).toEqual([
      ['invalid-tag', 'dx:loop:items', 'loop'],
      ['invalid-path', 'dx:field:item.__proto__', 'forbidden-segment'],
    ]);
  });

  test('a marker inside a non-marker control keeps its marker parent', () => {
    const body = sdt('dx:list:items', p(run('Item ')) + sdt('group', fieldParagraph('name')));
    const { markers } = collectTemplateMarkers(templateDocx({ body }));
    expect(markers.map((marker) => [marker.tag, marker.parent, marker.level])).toEqual([
      ['dx:list:items', null, 'block'],
      ['dx:field:name', 0, 'inline'],
    ]);
  });
});

describe('collectTemplateMarkers: marker cap', () => {
  test(`${MAX_TEMPLATE_MARKERS + 1} markers stop the walk with too-many-markers`, () => {
    // Inline controls in a few paragraphs, so the cap is the template cap, not a part cap.
    const control = sdt('dx:field:name', run('x'), '<w:text/>');
    const paragraphs = Array.from({ length: 11 }, () => p(control.repeat(1000))).join('');
    const pkg = templateDocx({ body: paragraphs });
    const { markers, problems, truncated } = collectTemplateMarkers(pkg);
    expect(markers).toHaveLength(MAX_TEMPLATE_MARKERS);
    expect(truncated).toBe(true);
    expect(problems).toEqual([
      expect.objectContaining({ code: 'too-many-markers', severity: 'error' }),
    ]);
  });

  test('a lower cap from the caller', () => {
    const pkg = templateDocx({
      body: fieldParagraph('a') + fieldParagraph('b') + fieldParagraph('c'),
    });
    const { markers, truncated } = collectTemplateMarkers(pkg, { maxMarkers: 2 });
    expect(markers).toHaveLength(2);
    expect(truncated).toBe(true);
  });
});
