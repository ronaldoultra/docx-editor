// `validateTemplate` (`template-report-generation` task 2.7): one test per problem code of
// `report-template-model`, plus the valid fixture, fonts, and an unreadable package.

import { describe, expect, test } from 'bun:test';
import { readFileSync } from 'node:fs';
import { strToU8, unzipSync, zipSync } from 'fflate';
import { validateTemplate, type TemplateProblem } from '../template-validate.ts';
import {
  cell,
  fieldParagraph,
  p,
  pictureRun,
  run,
  sdt,
  tbl,
  templateDocxBytes,
  tr,
} from './template-docx.ts';

const FIXTURES = new URL('./fixtures/', import.meta.url);
const fixtureBytes = () =>
  new Uint8Array(readFileSync(new URL('template-sales-by-date.docx', FIXTURES)));
const fixtureSchema = () =>
  JSON.parse(readFileSync(new URL('sales-by-date.schema.json', FIXTURES), 'utf8')) as unknown;

const validate = (body: string, schema?: unknown) =>
  validateTemplate(templateDocxBytes({ body }), schema);
const codes = (problems: readonly TemplateProblem[]) =>
  problems.map((problem) => [problem.code, problem.severity]);

const schemaOf = (fields: Record<string, unknown>) => ({ version: 1, fields });
const TEXT = { type: 'text' };
const REPEATING_SECTION = '<w15:repeatingSection/>';
const REPEATING_ITEM = '<w15:repeatingSectionItem/>';

describe('validateTemplate: the reference fixture', () => {
  test('a valid template with its schema has no problem (spec scenario "Valid template")', () => {
    const bytes = fixtureBytes();
    const before = bytes.slice();
    const { markers, fonts, problems } = validateTemplate(bytes, fixtureSchema());
    expect(problems).toEqual([]);
    expect(markers.length).toBeGreaterThan(30);
    expect(fonts).toEqual(['Calibri']);
    // Validation does not change the template.
    expect(bytes).toEqual(before);
  });
});

describe('validateTemplate: one test per problem code', () => {
  test('invalid-path (spec scenario "Forbidden segment")', () => {
    const { problems } = validate(p(sdt('dx:field:item.__proto__', run('x'), '<w:text/>')));
    expect(problems).toEqual([
      expect.objectContaining({
        code: 'invalid-path',
        severity: 'error',
        tag: 'dx:field:item.__proto__',
      }),
    ]);
  });

  test('invalid-tag', () => {
    expect(codes(validate(p(sdt('dx:loop:items', run('x')))).problems)).toEqual([
      ['invalid-tag', 'error'],
    ]);
  });

  test('marker-control-mismatch (spec scenario "Image marker on a text control")', () => {
    const { problems } = validate(p(sdt('dx:image:product.photo', run('x'), '<w:text/>')));
    expect(problems).toEqual([
      expect.objectContaining({
        code: 'marker-control-mismatch',
        severity: 'error',
        path: 'product.photo',
        detail: 'image-control-type',
      }),
    ]);
  });

  test('marker-control-mismatch for a list on a dropdown and a field on a row', () => {
    const dropdown = '<w:dropDownList><w:listItem w:displayText="A" w:value="A"/></w:dropDownList>';
    const body =
      p(sdt('dx:list:items', run('x'), dropdown)) +
      tbl(sdt('dx:field:name', tr(cell('a'), cell('b')), '<w:text/>')) +
      p('');
    expect(validate(body).problems.map((problem) => problem.detail)).toEqual([
      'list-control-type',
      'field-level',
    ]);
  });

  test('unsupported-prototype-content (spec scenario "Prototype with a footnote")', () => {
    const footnote = '<w:r><w:footnoteReference w:id="1"/></w:r>';
    const { problems } = validate(sdt('dx:list:products', p(run('Item') + footnote)));
    expect(problems).toEqual([
      expect.objectContaining({
        code: 'unsupported-prototype-content',
        severity: 'error',
        path: 'products',
        detail: 'footnoteReference',
      }),
    ]);
  });

  test('unsupported-prototype-content for a comment', () => {
    const body = sdt(
      'dx:list:products',
      p('<w:commentRangeStart w:id="0"/>' + run('Item') + '<w:commentRangeEnd w:id="0"/>')
    );
    expect(validate(body).problems.map((problem) => problem.detail)).toEqual(['commentRangeStart']);
  });

  test('list-too-deep (spec scenario "List nested too deep")', () => {
    let body = fieldParagraph('name');
    for (const name of ['e', 'd', 'c', 'b', 'a']) body = sdt(`dx:list:${name}`, body);
    const { markers, problems } = validate(body);
    expect(problems).toEqual([
      expect.objectContaining({ code: 'list-too-deep', severity: 'error', path: 'e' }),
    ]);
    expect(problems[0]!.marker).toBe(markers.find((marker) => marker.path.text === 'e')!.index);
  });

  test('empty-list-prototype for a repeating section with no item', () => {
    const body = sdt('dx:list:products', p(run('')), REPEATING_SECTION);
    expect(codes(validate(body).problems)).toEqual([['empty-list-prototype', 'error']]);
  });

  test('extra-list-items (spec scenario "Repeating section with more than one item")', () => {
    const item = (text: string) => sdt('', p(run(text)), REPEATING_ITEM);
    const body = sdt('dx:list:products', item('1') + item('2') + item('3'), REPEATING_SECTION);
    const { markers, problems } = validate(body);
    expect(problems).toEqual([
      expect.objectContaining({ code: 'extra-list-items', severity: 'warning', detail: '3' }),
    ]);
    const list = markers[0]!;
    expect(list.form === 'control' && list.prototype?.itemCount).toBe(3);
  });

  test('marker-inside-field', () => {
    const body = sdt('dx:field:note', p(run('a')) + sdt('dx:if:flag', p(run('b'))));
    expect(validate(body).problems).toEqual([
      expect.objectContaining({ code: 'marker-inside-field', severity: 'error', path: 'flag' }),
    ]);
  });

  test('too-many-markers (spec scenario "Too many markers")', () => {
    const control = sdt('dx:field:name', run('x'), '<w:text/>');
    const body = Array.from({ length: 11 }, () => p(control.repeat(1000))).join('');
    const { markers, problems } = validate(body);
    expect(markers).toHaveLength(10_000);
    expect(codes(problems)).toEqual([['too-many-markers', 'error']]);
  });

  test('invalid-keyword (spec scenario "Keyword across a control boundary")', () => {
    const body = p(run('{{ customer.') + sdt('name', run('name }}'), '<w:text/>'));
    expect(codes(validate(body).problems)).toEqual([['invalid-keyword', 'warning']]);
  });

  test('invalid-schema (spec scenario "Unknown type")', () => {
    const { problems } = validate(fieldParagraph('order.total'), {
      version: 1,
      fields: { 'order.total': { type: 'money' } },
    });
    expect(problems).toContainEqual(
      expect.objectContaining({ code: 'invalid-schema', severity: 'error', path: 'order.total' })
    );
  });

  test('unknown-field (spec scenario "Marker with no schema field")', () => {
    const { problems } = validate(
      fieldParagraph('customer.name') + fieldParagraph('customer.phone'),
      schemaOf({ 'customer.name': TEXT })
    );
    expect(problems).toEqual([
      expect.objectContaining({
        code: 'unknown-field',
        severity: 'warning',
        path: 'customer.phone',
      }),
    ]);
  });

  test('unused-field (spec scenario "Schema field with no marker")', () => {
    const { problems } = validate(
      fieldParagraph('customer.name'),
      schemaOf({ 'customer.name': TEXT, 'customer.email': TEXT })
    );
    expect(problems).toEqual([
      { code: 'unused-field', severity: 'warning', path: 'customer.email' },
    ]);
  });

  test('invalid-template (unreadable bytes)', () => {
    expect(validateTemplate(strToU8('not a docx'))).toEqual({
      markers: [],
      fonts: [],
      problems: [expect.objectContaining({ code: 'invalid-template', severity: 'error' })],
    });
  });
});

describe('validateTemplate: schema keys', () => {
  test('a field in a list matches the list key, and a $. path matches the root key', () => {
    const body = sdt(
      'dx:list:products',
      fieldParagraph('price') + fieldParagraph('$.order.number') + p(run('{{ name }}'))
    );
    const { problems } = validate(
      body,
      schemaOf({
        'products[].price': { type: 'number' },
        'products[].name': TEXT,
        'order.number': TEXT,
      })
    );
    expect(problems).toEqual([]);
  });

  test('a list path with segments keeps them before the list mark', () => {
    const body = sdt('dx:list:order.lines', sdt('dx:list:taxes', fieldParagraph('rate')));
    const { problems } = validate(body, schemaOf({ 'order.lines[].taxes[].rate': TEXT }));
    expect(problems).toEqual([]);
  });

  test('without a schema there is no field check (spec: every field is text)', () => {
    expect(validate(fieldParagraph('anything')).problems).toEqual([]);
  });

  test('an ordinary control is not a marker (spec scenario)', () => {
    const dropdown = '<w:dropDownList><w:listItem w:displayText="A" w:value="A"/></w:dropDownList>';
    const { markers, problems } = validate(p(sdt('status', run('A'), dropdown)));
    expect(markers).toEqual([]);
    expect(problems).toEqual([]);
  });
});

describe('validateTemplate: fonts', () => {
  test('direct names and theme slots, each once', () => {
    const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
    const A = 'http://schemas.openxmlformats.org/drawingml/2006/main';
    const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
    const body =
      p('<w:r><w:rPr><w:rFonts w:ascii="Arial" w:hAnsi="Arial"/></w:rPr><w:t>a</w:t></w:r>') +
      p('<w:r><w:rPr><w:rFonts w:asciiTheme="majorHAnsi"/></w:rPr><w:t>b</w:t></w:r>');
    const files = unzipSync(templateDocxBytes({ body }));
    const theme =
      `<a:theme xmlns:a="${A}" name="T"><a:themeElements><a:fontScheme name="F">` +
      '<a:majorFont><a:latin typeface="Calibri Light"/><a:ea typeface=""/><a:cs typeface=""/></a:majorFont>' +
      '<a:minorFont><a:latin typeface="Calibri"/><a:ea typeface=""/><a:cs typeface=""/></a:minorFont>' +
      '</a:fontScheme></a:themeElements></a:theme>';
    const styles =
      `<w:styles xmlns:w="${W}"><w:docDefaults><w:rPrDefault><w:rPr>` +
      '<w:rFonts w:asciiTheme="minorHAnsi" w:hAnsiTheme="minorHAnsi" w:eastAsia="SimSun"/>' +
      '</w:rPr></w:rPrDefault></w:docDefaults></w:styles>';
    files['word/theme/theme1.xml'] = strToU8(theme);
    files['word/styles.xml'] = strToU8(styles);
    files['word/_rels/document.xml.rels'] = strToU8(
      '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
        `<Relationship Id="rId1" Type="${R}/theme" Target="theme/theme1.xml"/>` +
        `<Relationship Id="rId2" Type="${R}/styles" Target="styles.xml"/>` +
        '</Relationships>'
    );
    const types = new TextDecoder()
      .decode(files['[Content_Types].xml'])
      .replace(
        '</Types>',
        '<Override PartName="/word/theme/theme1.xml" ContentType="application/vnd.openxmlformats-officedocument.theme+xml"/>' +
          '<Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/>' +
          '</Types>'
      );
    files['[Content_Types].xml'] = strToU8(types);
    const { fonts } = validateTemplate(zipSync(files));
    // Within one `w:rFonts`, direct names come before theme slots.
    expect(fonts).toEqual(['Arial', 'Calibri Light', 'SimSun', 'Calibri']);
  });
});

const aggregateParagraph = (tag: string) => p(sdt(tag, run('0'), '<w:text/>'));
const NUMBER = { type: 'number' };

describe('validateTemplate: aggregate markers (report-template-aggregates)', () => {
  test('a sum on a text control is an aggregate marker (spec scenario "Sum on a text control")', () => {
    const { markers, problems } = validate(aggregateParagraph('dx:sum:vendas.TOTAL'));
    expect(problems).toEqual([]);
    expect(markers).toEqual([
      expect.objectContaining({
        kind: 'sum',
        path: expect.objectContaining({ text: 'vendas.TOTAL' }),
      }),
    ]);
  });

  test('every aggregate kind fits an inline or block text control', () => {
    const body =
      p(sdt('dx:count:vendas', run('0'), '<w:text/>')) +
      p(sdt('dx:avg:vendas.TOTAL', run('0'))) +
      sdt('dx:min:vendas.TOTAL', p(run('0'))) +
      aggregateParagraph('dx:max:vendas.TOTAL');
    const { markers, problems } = validate(body);
    expect(problems).toEqual([]);
    expect(markers.map((marker) => marker.kind)).toEqual(['count', 'avg', 'min', 'max']);
  });

  test('an aggregate on a picture control (spec scenario "Aggregate on a picture control")', () => {
    const { problems } = validate(p(sdt('dx:count:vendas', pictureRun(), '<w:picture/>')));
    expect(problems).toEqual([
      expect.objectContaining({
        code: 'marker-control-mismatch',
        severity: 'error',
        detail: 'aggregate-control-type',
      }),
    ]);
  });

  test('an aggregate on a row is a level mismatch', () => {
    const body = tbl(sdt('dx:sum:vendas.TOTAL', tr(cell('a'), cell('b')), '<w:text/>')) + p('');
    expect(validate(body).problems.map((problem) => problem.detail)).toEqual(['aggregate-level']);
  });

  test('aggregate-without-list (spec scenario "Path with no list")', () => {
    const { problems } = validate(
      aggregateParagraph('dx:sum:empresa'),
      schemaOf({ empresa: TEXT })
    );
    expect(problems).toEqual([
      expect.objectContaining({
        code: 'aggregate-without-list',
        severity: 'error',
        path: 'empresa',
      }),
    ]);
  });

  test('aggregate-type (spec scenario "Sum of a date field")', () => {
    const { problems } = validate(
      aggregateParagraph('dx:sum:vendas.DATA'),
      schemaOf({ 'vendas[].DATA': { type: 'date' } })
    );
    expect(problems).toEqual([
      expect.objectContaining({ code: 'aggregate-type', severity: 'error', detail: 'date' }),
    ]);
  });

  test('a sum of a list itself is an aggregate-type error; a count of a list is valid', () => {
    const schema = schemaOf({ 'vendas[].TOTAL': NUMBER });
    // A count of a list reads no field, so the schema field stays unused.
    expect(codes(validate(aggregateParagraph('dx:count:vendas'), schema).problems)).toEqual([
      ['unused-field', 'warning'],
    ]);
    expect(codes(validate(aggregateParagraph('dx:sum:vendas'), schema).problems)).toEqual([
      ['aggregate-type', 'error'],
      ['unused-field', 'warning'],
    ]);
  });

  test('the total of a group and the grand total resolve through the lists', () => {
    const body =
      sdt('dx:list:dias', aggregateParagraph('dx:sum:vendas.TOTAL')) +
      aggregateParagraph('dx:sum:dias.vendas.TOTAL') +
      aggregateParagraph('dx:count:dias');
    const schema = schemaOf({ 'dias[].vendas[].TOTAL': { type: 'currency', currency: 'BRL' } });
    expect(validate(body, schema).problems).toEqual([]);
  });

  test('a $. aggregate in a list starts again at the root', () => {
    const body = sdt('dx:list:dias', aggregateParagraph('dx:sum:$.dias.vendas.TOTAL'));
    const schema = schemaOf({ 'dias[].vendas[].TOTAL': NUMBER });
    expect(validate(body, schema).problems).toEqual([]);
  });

  test('an aggregate path that the schema does not declare is an unknown field', () => {
    const { problems } = validate(
      aggregateParagraph('dx:sum:vendas.VALOR'),
      schemaOf({ 'vendas[].TOTAL': NUMBER })
    );
    expect(codes(problems)).toEqual([
      ['unknown-field', 'warning'],
      ['unused-field', 'warning'],
    ]);
    expect(problems[0]).toEqual(expect.objectContaining({ detail: 'vendas[].VALOR' }));
  });

  test('without a schema an aggregate has no schema check', () => {
    expect(validate(aggregateParagraph('dx:sum:empresa')).problems).toEqual([]);
  });
});

describe('validateTemplate: comparisons (report-template-comparisons)', () => {
  const condition = (tag: string) => sdt(tag, p(run('x')));

  test('a comparison marker carries its operator and literal', () => {
    const { markers, problems } = validate(condition('dx:if:valor<0'));
    expect(problems).toEqual([]);
    expect(markers[0]).toEqual(
      expect.objectContaining({
        kind: 'if',
        comparison: { op: '<', literal: { type: 'number', value: 0, text: '0' } },
      })
    );
  });

  test('invalid-comparison (spec scenario "Unclosed string")', () => {
    const { markers, problems } = validate(condition('dx:if:status="ABERTA'));
    expect(markers).toEqual([]);
    expect(problems).toEqual([
      expect.objectContaining({
        code: 'invalid-comparison',
        severity: 'error',
        tag: 'dx:if:status="ABERTA',
        detail: 'unclosed-string',
      }),
    ]);
  });

  test('invalid-comparison (spec scenario "Ordered string comparison")', () => {
    expect(validate(condition('dx:if:status>"A"')).problems).toEqual([
      expect.objectContaining({ code: 'invalid-comparison', detail: 'ordered-non-number' }),
    ]);
  });

  test('invalid-path (spec scenario "Comparison on a field")', () => {
    expect(codes(validate(aggregateParagraph('dx:field:valor>0')).problems)).toEqual([
      ['invalid-path', 'error'],
    ]);
  });

  test('a literal that cannot match the schema type (spec scenario "Number literal against a text field")', () => {
    const { problems } = validate(condition('dx:if:status>0'), schemaOf({ status: TEXT }));
    expect(problems).toEqual([
      expect.objectContaining({
        code: 'invalid-comparison',
        severity: 'error',
        path: 'status',
        detail: 'number-against-text',
      }),
    ]);
  });

  test('each literal type against each schema type', () => {
    const types = ['text', 'number', 'currency', 'date', 'boolean', 'image'] as const;
    const fits: Record<string, readonly string[]> = {
      '<0': ['number', 'currency'],
      '="A"': ['text', 'date', 'image'],
      '=true': ['boolean'],
    };
    for (const [tail, valid] of Object.entries(fits)) {
      for (const type of types) {
        const definition = type === 'currency' ? { type, currency: 'BRL' } : { type };
        const { problems } = validate(
          condition(`dx:unless:value${tail}`),
          schemaOf({ value: definition })
        );
        expect([tail, type, codes(problems)]).toEqual([
          tail,
          type,
          valid.includes(type) ? [] : [['invalid-comparison', 'error']],
        ]);
      }
    }
  });

  test('a comparison in a list matches the list key, and uses its schema field', () => {
    const body = sdt('dx:list:vendas', condition('dx:if:valor<0'));
    expect(validate(body, schemaOf({ 'vendas[].valor': NUMBER })).problems).toEqual([]);
  });
});

describe('validateTemplate: system fields (report-system-fields)', () => {
  const now = (properties = '<w:text/>') => p(sdt('dx:sys:now', run('now'), properties));

  test('dx:sys:now is a sys marker (spec scenario "Valid issue time marker")', () => {
    const { markers, problems } = validate(now(), schemaOf({ title: TEXT }));
    expect(markers).toHaveLength(1);
    expect(markers[0]).toMatchObject({ kind: 'sys', path: { text: 'now' } });
    // The schema has no `now` key, and the marker reads none: `title` is the only unused key.
    expect(problems.map((problem) => [problem.code, problem.path])).toEqual([
      ['unused-field', 'title'],
    ]);
  });

  test('an unknown name is an error (spec scenario "Unknown name")', () => {
    const { markers, problems } = validate(p(sdt('dx:sys:user', run('x'), '<w:text/>')));
    expect(markers).toEqual([]);
    expect(problems).toMatchObject([
      { code: 'unknown-system-field', severity: 'error', tag: 'dx:sys:user', detail: 'user' },
    ]);
  });

  test('the levels of a field apply', () => {
    const rowLevel = tbl(sdt('dx:sys:now', tr(cell(p(run('a'))))));
    expect(validate(now()).problems).toEqual([]);
    expect(validate(sdt('dx:sys:now', p(run('now')), '<w:text/>')).problems).toEqual([]);
    expect(validate(rowLevel).problems).toMatchObject([
      { code: 'marker-control-mismatch', detail: 'field-level' },
    ]);
    expect(validate(now('<w15:repeatingSection/>')).problems).toMatchObject([
      { code: 'marker-control-mismatch', detail: 'field-control-type' },
    ]);
  });

  test('@now of type date is valid, and is no unused field', () => {
    const schema = schemaOf({ '@now': { type: 'date', pattern: 'yyyy-MM-dd' } });
    expect(validate(now(), schema).problems).toEqual([]);
  });

  test('@now of another type is an error (spec scenario "Wrong type")', () => {
    const { problems } = validate(now(), schemaOf({ '@now': { type: 'number' } }));
    expect(problems).toEqual([
      { code: 'system-field-type', severity: 'error', path: '@now', detail: 'number' },
    ]);
  });

  test('a bad @now pattern is an invalid schema entry', () => {
    const { problems } = validate(now(), schemaOf({ '@now': { type: 'date', pattern: 'Q' } }));
    expect(codes(problems)).toEqual([['invalid-schema', 'error']]);
  });

  test('a data key named now does not change the marker', () => {
    const { problems } = validate(now(), schemaOf({ now: TEXT }));
    expect(problems.map((problem) => [problem.code, problem.path])).toEqual([
      ['unused-field', 'now'],
    ]);
  });
});
