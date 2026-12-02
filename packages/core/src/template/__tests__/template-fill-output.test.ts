// Output cleanup, limits, and abort (`template-report-generation` task 3.7).

import { describe, expect, test } from 'bun:test';
import { readFileSync } from 'node:fs';
import { fillTemplate } from '../template-fill.ts';
import { readOoxmlPackage } from '../../store/package/ooxml-package.ts';
import { enclosingContentControls } from '../../store/store/tree-op-content-controls.ts';
import { TemplateFillAbortError, markerControlIds } from '../template-fill-limits.ts';
import { filled, partXml, rowTexts, textOf } from './template-fill-output.ts';
import { cell, p, run, sdt, tbl, templateDocxBytes, tr } from './template-docx.ts';

const FIXTURES = new URL('./fixtures/', import.meta.url);

const DROPDOWN =
  '<w:dropDownList><w:listItem w:displayText="A" w:value="a"/>' +
  '<w:listItem w:displayText="B" w:value="b"/></w:dropDownList>';

const template = (body: string) => templateDocxBytes({ body });

const productList = (rows: number) =>
  tbl(sdt('dx:list:products', tr(cell(run('{{ name }}')), cell(run(String(rows))))));

describe('fillTemplate: output cleanup', () => {
  const body =
    p(sdt('dx:field:name', run('name'))) +
    sdt('dx:if:show', p(run('Shown'))) +
    p(sdt('choice', run('A'), DROPDOWN));

  test('default output has no markers and keeps a non-marker dropdown', async () => {
    const xml = partXml(filled(await fillTemplate(template(body), { name: 'Ana', show: 1 })).bytes);
    expect(textOf(xml)).toBe('AnaShownA');
    expect(xml).not.toContain('dx:');
    expect(xml).toContain('<w:tag w:val="choice"/>');
    expect(xml).toContain('<w:dropDownList>');
  });

  test('markers: keep keeps the controls and their tags', async () => {
    const result = await fillTemplate(
      template(body),
      { name: 'Ana', show: 1 },
      { markers: 'keep' }
    );
    const xml = partXml(filled(result).bytes);
    expect(textOf(xml)).toBe('AnaShownA');
    expect(xml).toContain('<w:tag w:val="dx:field:name"/>');
    expect(xml).toContain('<w:tag w:val="dx:if:show"/>');
  });

  test('a locked marker goes too', async () => {
    const locked = p(sdt('dx:field:name', run('name'), '<w:lock w:val="sdtLocked"/>'));
    const xml = partXml(filled(await fillTemplate(template(locked), { name: 'Ana' })).bytes);
    expect(textOf(xml)).toBe('Ana');
    expect(xml).not.toContain('<w:sdt>');
  });

  test('the filled reference fixture holds no marker in any story', async () => {
    const bytes = new Uint8Array(readFileSync(new URL('template-sales-by-date.docx', FIXTURES)));
    const result = filled(await fillTemplate(bytes, { dias: [], formas: [], prazos: [] }));
    for (const name of ['word/document.xml', 'word/header1.xml']) {
      expect(partXml(result.bytes, name)).not.toContain('dx:');
    }
  });
});

describe('fillTemplate: cleanup order', () => {
  test('markers go by nesting level, the deepest first', () => {
    const bytes = new Uint8Array(readFileSync(new URL('template-sales-by-date.docx', FIXTURES)));
    const read = readOoxmlPackage(bytes);
    if (!read.ok) throw new Error(read.reason);
    const part = read.package.parts.get('/word/document.xml')!;
    const ids = markerControlIds(part);
    // The date band holds the sale band, which holds the product band: at least 3 levels.
    const levels = ids.map((id) => enclosingContentControls(part, id).length);
    expect(new Set(levels).size).toBeGreaterThanOrEqual(3);
    // A removal widens the parent of its control, so a later removal must not pass through it.
    for (let index = 1; index < levels.length; index += 1) {
      expect(levels[index]!).toBeLessThanOrEqual(levels[index - 1]!);
    }
  });
});

describe('fillTemplate: limits', () => {
  test('limit-exceeded at 10,001 elements', async () => {
    const products = Array.from({ length: 10_001 }, () => ({ name: 'x' }));
    const result = await fillTemplate(template(productList(1)), { products });
    expect(result).toMatchObject({ ok: false, code: 'limit-exceeded', path: 'products' });
  });

  test('a caller can lower the element limit', async () => {
    const products = [{ name: 'a' }, { name: 'b' }, { name: 'c' }];
    const options = { limits: { maxListElements: 2 } };
    const result = await fillTemplate(template(productList(1)), { products }, options);
    expect(result).toMatchObject({ ok: false, code: 'limit-exceeded', path: 'products' });
  });

  test('a caller cannot raise a limit', async () => {
    const products = Array.from({ length: 10_001 }, () => ({ name: 'x' }));
    const options = { limits: { maxListElements: 50_000 } };
    const result = await fillTemplate(template(productList(1)), { products }, options);
    expect(result).toMatchObject({ ok: false, code: 'limit-exceeded' });
  });

  test('the block limit refuses before the list expands', async () => {
    const products = Array.from({ length: 50 }, () => ({ name: 'x' }));
    const options = { limits: { maxBlocks: 100 } };
    const result = await fillTemplate(template(productList(1)), { products }, options);
    expect(result).toMatchObject({ ok: false, code: 'limit-exceeded', path: 'products' });
    const fewer = await fillTemplate(
      template(productList(1)),
      { products: products.slice(0, 5) },
      options
    );
    expect(rowTexts(partXml(filled(fewer).bytes))).toHaveLength(5);
  });

  test('a caller can lower the string limit', async () => {
    const options = { limits: { maxStringLength: 3 } };
    const result = await fillTemplate(template(p(run('{{ a }}'))), { a: 'abcd' }, options);
    expect(result).toMatchObject({ ok: false, code: 'limit-exceeded', path: 'a' });
  });
});

describe('fillTemplate: abort', () => {
  test('an aborted signal rejects before the fill starts', async () => {
    const controller = new AbortController();
    controller.abort();
    const fill = fillTemplate(template(productList(1)), {}, { signal: controller.signal });
    await expect(fill).rejects.toBeInstanceOf(TemplateFillAbortError);
  });

  test('an abort during a 5,000-element list', async () => {
    const controller = new AbortController();
    let reads = 0;
    const products = Array.from(
      { length: 5_000 },
      (_, index) =>
        new Proxy(
          { name: `p${index}` },
          {
            getOwnPropertyDescriptor(target, key) {
              reads += 1;
              if (index === 2_500) controller.abort();
              return Reflect.getOwnPropertyDescriptor(target, key);
            },
          }
        )
    );
    const fill = fillTemplate(
      template(productList(1)),
      { products },
      { signal: controller.signal }
    );
    await expect(fill).rejects.toMatchObject({ name: 'AbortError', code: 'aborted' });
    // The fill stopped in the list: it did not read the elements after the abort.
    expect(reads).toBeLessThan(2_600);
  });
});
