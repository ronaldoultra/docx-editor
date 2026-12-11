// System fields at fill (`report-designer-priorities` tasks 4.2 and 4.3): the issue time of
// `dx:sys:now` and the Word page fields, every scenario of `report-system-fields`.

import { describe, expect, test } from 'bun:test';
import { fillTemplate, type FillTemplateOptions } from '../template-fill.ts';
import { resolveIssuedAt } from '../template-system-fields.ts';
import { filled, partXml, textOf } from './template-fill-output.ts';
import { p, run, sdt, templateDocxBytes } from './template-docx.ts';

const now = () => sdt('dx:sys:now', run('now'), '<w:text/>');
const schemaOf = (fields: Record<string, unknown>) => ({ version: 1, fields });
const ISSUED_AT = '2026-12-04T13:22:00';

const fillBody = async (body: string, data: unknown, options: FillTemplateOptions = {}) =>
  textOf(partXml(filled(await fillTemplate(templateDocxBytes({ body }), data, options)).bytes));

describe('fillTemplate: the issue time (report-system-fields)', () => {
  test('every control shows the host value (spec scenario "Value from the host")', async () => {
    const body = p(now() + run('|')) + p(now());
    expect(await fillBody(body, {}, { issuedAt: ISSUED_AT })).toBe(
      '04/12/2026 13:22|04/12/2026 13:22'
    );
  });

  test('a header, the body, and a footer share one value', async () => {
    const bytes = templateDocxBytes({
      body: p(now()),
      headers: [p(now())],
      footers: [p(now())],
    });
    const result = filled(await fillTemplate(bytes, {}));
    const texts = ['word/document.xml', 'word/header1.xml', 'word/footer1.xml'].map((name) =>
      textOf(partXml(result.bytes, name))
    );
    expect(new Set(texts).size).toBe(1);
  });

  test('without issuedAt, fill reads the local clock', async () => {
    const before = new Date();
    const text = await fillBody(p(now()), {});
    const after = new Date();
    const shown = (date: Date) =>
      `${String(date.getDate()).padStart(2, '0')}/${String(date.getMonth() + 1).padStart(2, '0')}/${date.getFullYear()}`;
    expect([shown(before), shown(after)]).toContain(text.slice(0, 10));
    expect(text).toHaveLength('dd/MM/yyyy HH:mm'.length);
  });

  test('a custom pattern (spec scenario "Custom pattern")', async () => {
    const schema = schemaOf({ '@now': { type: 'date', pattern: 'yyyy-MM-dd' } });
    expect(await fillBody(p(now()), {}, { issuedAt: ISSUED_AT, schema })).toBe('2026-12-04');
  });

  test('@now without a pattern keeps the default pattern', async () => {
    const schema = schemaOf({ '@now': { type: 'date' } });
    expect(await fillBody(p(now()), {}, { issuedAt: ISSUED_AT, schema })).toBe('04/12/2026 13:22');
  });

  test('a month name follows the locale', async () => {
    const schema = schemaOf({ '@now': { type: 'date', pattern: 'd MMMM yyyy' } });
    const options = { issuedAt: ISSUED_AT, schema, locale: 'en-US' };
    expect(await fillBody(p(now()), {}, options)).toBe('4 December 2026');
  });

  test('a data key now does not change the value', async () => {
    const data = { now: 'from the data' };
    expect(await fillBody(p(now()), data, { issuedAt: ISSUED_AT })).toBe('04/12/2026 13:22');
  });

  test('each list item shows the same value', async () => {
    const body = sdt('dx:list:items', p(now() + run('|')));
    expect(await fillBody(body, { items: [1, 2, 3] }, { issuedAt: ISSUED_AT })).toBe(
      '04/12/2026 13:22|'.repeat(3)
    );
  });

  test.each(['yesterday', '2026-12-04', '2026-13-04T13:22:00', '2026-12-04T25:00', ''])(
    'issuedAt %p is an invalid option (spec scenario "Invalid option")',
    async (issuedAt) => {
      const result = await fillTemplate(templateDocxBytes({ body: p(now()) }), {}, { issuedAt });
      expect(result).toEqual({ ok: false, code: 'invalid-option', detail: 'issuedAt' });
      expect('bytes' in result).toBe(false);
    }
  );

  test('a value that is not a string is an invalid option', async () => {
    const options = { issuedAt: 1 as unknown as string };
    const result = await fillTemplate(templateDocxBytes({ body: p(now()) }), {}, options);
    expect(result).toMatchObject({ ok: false, code: 'invalid-option' });
  });

  test('a seconds fraction and a zone are accepted', () => {
    expect(resolveIssuedAt('2026-12-04T13:22:05.250-03:00')).toEqual({
      year: 2026,
      month: 12,
      day: 4,
      hour: 13,
      minute: 22,
      second: 5,
    });
  });

  test('an invalid @now type refuses the fill as an invalid template', async () => {
    const schema = schemaOf({ '@now': { type: 'text' } });
    const result = await fillTemplate(templateDocxBytes({ body: p(now()) }), {}, { schema });
    expect(result).toMatchObject({
      ok: false,
      code: 'invalid-template',
      detail: 'system-field-type',
    });
  });
});

/** A `w:fldSimple` field with its last result. */
const simpleField = (instruction: string, result: string) =>
  `<w:fldSimple w:instr=" ${instruction} ">${run(result)}</w:fldSimple>`;

/** A complex field: the `w:fldChar` sequence with an instruction and a result. */
const complexField = (instruction: string, result: string) =>
  '<w:r><w:fldChar w:fldCharType="begin"/></w:r>' +
  `<w:r><w:instrText xml:space="preserve"> ${instruction} </w:instrText></w:r>` +
  '<w:r><w:fldChar w:fldCharType="separate"/></w:r>' +
  run(result) +
  '<w:r><w:fldChar w:fldCharType="end"/></w:r>';

const count = (text: string, part: string) => text.split(part).length - 1;

describe('fillTemplate: page fields survive (design D6)', () => {
  const footer = p(
    run('Page ') + simpleField('PAGE', '1') + run(' of ') + complexField('NUMPAGES', '1')
  );
  const header = p(run('Section page ') + complexField('SECTIONPAGES', '1') + now());

  for (const markers of ['remove', 'keep'] as const) {
    test(`a header and a footer keep their fields (markers: ${markers})`, async () => {
      const bytes = templateDocxBytes({
        body: p(run('body')),
        headers: [header],
        footers: [footer],
      });
      const result = filled(await fillTemplate(bytes, {}, { issuedAt: ISSUED_AT, markers }));
      const footerXml = partXml(result.bytes, 'word/footer1.xml');
      const headerXml = partXml(result.bytes, 'word/header1.xml');
      expect(footerXml).toContain('w:instr=" PAGE "');
      expect(footerXml).toContain('> NUMPAGES </w:instrText>');
      expect(count(footerXml, 'w:fldCharType="begin"')).toBe(1);
      expect(count(footerXml, 'w:fldCharType="separate"')).toBe(1);
      expect(count(footerXml, 'w:fldCharType="end"')).toBe(1);
      expect(textOf(footerXml)).toBe('Page 1 of 1');
      expect(headerXml).toContain('> SECTIONPAGES </w:instrText>');
      expect(textOf(headerXml)).toBe('Section page 104/12/2026 13:22');
    });
  }

  test('each list item holds the page field (spec scenario "Page field in a list item")', async () => {
    const prototype =
      p(sdt('dx:field:name', run('name'), '<w:text/>') + run(' ') + simpleField('PAGE', '1')) +
      p(complexField('PAGE', '1'));
    const bytes = templateDocxBytes({ body: sdt('dx:list:items', prototype) });
    const data = { items: [{ name: 'a' }, { name: 'b' }, { name: 'c' }] };
    const xml = partXml(filled(await fillTemplate(bytes, data)).bytes);
    expect(count(xml, 'w:instr=" PAGE "')).toBe(3);
    expect(count(xml, '> PAGE </w:instrText>')).toBe(3);
    expect(count(xml, 'w:fldCharType="begin"')).toBe(3);
    expect(count(xml, 'w:fldCharType="end"')).toBe(3);
    expect(textOf(xml)).toBe('a 11b 11c 11');
  });
});
