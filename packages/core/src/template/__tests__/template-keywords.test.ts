// The `{{ path }}` keyword scanner and keyword markers (`template-report-generation` task 2.6).

import { describe, expect, test } from 'bun:test';
import { readFileSync } from 'node:fs';
import { readOoxmlPackage } from '../../store/package/ooxml-package.ts';
import type { OoxmlNode, OoxmlParagraphNode } from '../../store/package/ooxml-tree.ts';
import { paragraphModelTextOf } from '../../store/store/paragraph-model-text.ts';
import { scanParagraphKeywords } from '../template-keywords.ts';
import {
  collectTemplateMarkers,
  type TemplateKeywordMarker,
  type TemplateMarker,
} from '../template-markers.ts';
import { p, run, sdt, templateDocx } from './template-docx.ts';

const keywordsOf = (markers: readonly TemplateMarker[]) =>
  markers.filter((marker): marker is TemplateKeywordMarker => marker.form === 'keyword');

const FIELD_BEGIN = '<w:r><w:fldChar w:fldCharType="begin"/></w:r>';
const FIELD_CODE = '<w:r><w:instrText xml:space="preserve"> PAGE </w:instrText></w:r>';
const FIELD_SEPARATE = '<w:r><w:fldChar w:fldCharType="separate"/></w:r>';
const FIELD_END = '<w:r><w:fldChar w:fldCharType="end"/></w:r>';

function firstParagraph(body: string): OoxmlParagraphNode {
  const pkg = templateDocx({ body });
  const find = (node: OoxmlNode): OoxmlParagraphNode | null => {
    if (node.kind === 'textValue') return null;
    if (node.kind === 'paragraph') return node;
    for (const child of node.children) {
      const found = find(child);
      if (found) return found;
    }
    return null;
  };
  const paragraph = find(pkg.parts.get(pkg.mainDocumentPart)!.root);
  if (!paragraph) throw new Error('no paragraph');
  return paragraph;
}

const scan = (body: string) => scanParagraphKeywords(firstParagraph(body));
const paths = (body: string) => scan(body).keywords.map((keyword) => keyword.path.text);

describe('scanParagraphKeywords', () => {
  test('a keyword in one run', () => {
    const result = scan(p(run('Dear {{ customer.name }},')));
    expect(result.invalid).toEqual([]);
    expect(result.keywords).toEqual([
      expect.objectContaining({ start: 5, end: 24, text: '{{ customer.name }}' }),
    ]);
    expect(result.keywords[0]!.path.segments).toEqual(['customer', 'name']);
  });

  test('a keyword split across three runs (spec scenario)', () => {
    const paragraph = firstParagraph(p(run('{{ ') + run('customer.name') + run(' }}')));
    const { keywords, invalid } = scanParagraphKeywords(paragraph);
    expect(invalid).toEqual([]);
    expect(keywords.map((keyword) => [keyword.path.text, keyword.start, keyword.end])).toEqual([
      ['customer.name', 0, 19],
    ]);
    // The offsets are the model offsets that text ops address.
    expect(paragraphModelTextOf(paragraph).slice(0, 19)).toBe('{{ customer.name }}');
  });

  test('spaces are optional, and a root path is allowed', () => {
    expect(paths(p(run('{{a}} {{  b.c  }} {{ $.order.number }}')))).toEqual([
      'a',
      'b.c',
      '$.order.number',
    ]);
  });

  test.each([
    '{{ total + tax }}',
    '{{ }}',
    '{{ a b }}',
    '{{ item.__proto__ }}',
    '{ { a } }',
    '{{ a }',
    'function() {{ return 1; }}',
  ])('%p is not a keyword and not a problem', (text) => {
    expect(scan(p(run(text)))).toEqual({ keywords: [], invalid: [] });
  });

  test('a tab inside the braces is not a keyword', () => {
    expect(scan(p(run('{{') + '<w:r><w:tab/></w:r>' + run('a}}')))).toEqual({
      keywords: [],
      invalid: [],
    });
  });

  test('the {{ nearest to }} opens the keyword', () => {
    expect(paths(p(run('{{ a {{ b }} c }}')))).toEqual(['b']);
  });

  test('a keyword offset counts a field and a tab as one unit each', () => {
    const field = FIELD_BEGIN + FIELD_CODE + FIELD_SEPARATE + run('12') + FIELD_END;
    const result = scan(p(field + '<w:r><w:tab/></w:r>' + run('{{ x }}')));
    expect(result.keywords.map((keyword) => [keyword.start, keyword.end])).toEqual([[2, 9]]);
  });

  test('a keyword that starts outside a control and ends inside it (spec scenario)', () => {
    const body = p(run('{{ customer.') + sdt('name', run('name }}'), '<w:text/>'));
    expect(scan(body)).toEqual({
      keywords: [],
      invalid: [{ start: 0, end: 19, detail: 'crosses-boundary' }],
    });
  });

  test('a keyword that crosses a hyperlink edge', () => {
    const body = p(
      run('{{ customer') + '<w:hyperlink w:anchor="x">' + run('.name }}') + '</w:hyperlink>'
    );
    expect(scan(body).invalid).toEqual([{ start: 0, end: 19, detail: 'crosses-boundary' }]);
  });

  test('a keyword that holds a field', () => {
    const body = p(run('{{ customer') + FIELD_BEGIN + FIELD_CODE + FIELD_END + run('.name }}'));
    expect(scan(body)).toEqual({
      keywords: [],
      invalid: [{ start: 0, end: 20, detail: 'crosses-field' }],
    });
  });

  test('a keyword wholly inside a control and a hyperlink is valid', () => {
    const body = p(
      sdt('box', '<w:hyperlink w:anchor="x">' + run('{{ a }}') + '</w:hyperlink>', '<w:text/>')
    );
    expect(paths(body)).toEqual(['a']);
  });

  test('a long run of braces scans in linear time', () => {
    const text = `${'{{'.repeat(100_000)} a ${'}}'.repeat(100_000)}`;
    const started = performance.now();
    const result = scan(p(run(text)));
    expect(performance.now() - started).toBeLessThan(500);
    expect(result.keywords.map((keyword) => keyword.path.text)).toEqual(['a']);
  });
});

describe('collectTemplateMarkers: keyword markers', () => {
  test('keywords in the fixture footer row read from the dias element', () => {
    const read = readOoxmlPackage(
      new Uint8Array(
        readFileSync(new URL('./fixtures/template-sales-by-date.docx', import.meta.url))
      )
    );
    if (!read.ok) throw new Error(read.reason);
    const { markers, problems } = collectTemplateMarkers(read.package);
    expect(problems).toEqual([]);
    const dias = markers.find(
      (marker) => marker.form === 'control' && marker.tag === 'dx:list:dias'
    )!;
    const keywords = keywordsOf(markers);
    expect(
      keywords.map((keyword) => [keyword.path.text, keyword.parent, keyword.listDepth])
    ).toEqual([
      ['totals.count', dias.index, 1],
      ['totals.QTD', dias.index, 1],
      // Split across three runs in the fixture.
      ['totals.TOTAL', dias.index, 1],
    ]);
  });

  test('a keyword in a list prototype (spec scenario)', () => {
    const body = sdt('dx:list:products', p(run('Price: {{ price }}')));
    const { markers } = collectTemplateMarkers(templateDocx({ body }));
    expect(markers.map((marker) => [marker.kind, marker.path.text, marker.parent])).toEqual([
      ['list', 'products', null],
      ['keyword', 'price', 0],
    ]);
  });

  test('a keyword inside an inline dx:if control takes that control as its parent', () => {
    const body = p(run('Total ') + sdt('dx:if:order.discount', run('less {{ order.discount }}')));
    const { markers } = collectTemplateMarkers(templateDocx({ body }));
    expect(markers.map((marker) => [marker.kind, marker.parent, marker.depth])).toEqual([
      ['if', null, 0],
      ['keyword', 0, 1],
    ]);
  });

  test('keywords in a header and a footer', () => {
    const pkg = templateDocx({
      body: p(run('Body')),
      headers: [p(run('{{ company }}'))],
      footers: [p(run('Printed for {{ $.user.name }}'))],
    });
    const keywords = keywordsOf(collectTemplateMarkers(pkg).markers);
    expect(keywords.map((keyword) => [keyword.story, keyword.path.text])).toEqual([
      ['header', 'company'],
      ['footer', '$.user.name'],
    ]);
  });

  test('a crossing keyword is an invalid-keyword warning', () => {
    const body = p(run('{{ customer.') + sdt('name', run('name }}'), '<w:text/>'));
    const { markers, problems } = collectTemplateMarkers(templateDocx({ body }));
    expect(markers).toEqual([]);
    expect(problems).toEqual([
      expect.objectContaining({
        code: 'invalid-keyword',
        severity: 'warning',
        start: 0,
        end: 19,
        detail: 'crosses-boundary',
      }),
    ]);
  });

  test('keywords: false turns the scan off', () => {
    const body = p(run('{{ a }}')) + p(run('{{ b.') + sdt('x', run('c }}')));
    const { markers, problems } = collectTemplateMarkers(templateDocx({ body }), {
      keywords: false,
    });
    expect(markers).toEqual([]);
    expect(problems).toEqual([]);
  });

  test('keywords count toward the marker cap', () => {
    const body = p(run('{{ a }} {{ b }} {{ c }}'));
    const { markers, truncated, problems } = collectTemplateMarkers(templateDocx({ body }), {
      maxMarkers: 2,
    });
    expect(markers).toHaveLength(2);
    expect(truncated).toBe(true);
    expect(problems.map((problem) => problem.code)).toEqual(['too-many-markers']);
  });
});
