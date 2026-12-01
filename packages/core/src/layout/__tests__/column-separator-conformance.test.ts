// `w:cols/@w:sep` conformance (scoped-header-footer-editing task 3.3).
//
// `section-properties.ts` reads the attribute, `semantic-layout.ts` publishes one content-box
// relative rule per column gap as `PageRecord.columnSeparators`, and both paints draw them.
// These tests pin the layout side: which pages carry rules, how many, and where they sit.

import { describe, expect, test } from 'bun:test';
import { readFileSync } from 'node:fs';
import { readOoxmlPackage } from '../../store/package/ooxml-package.ts';
import { readOoxmlPart, type OoxmlPart } from '../../store/package/ooxml-tree.ts';
import { createFixedMeasurer, layoutSemanticDocument, type SemanticLayout } from '../index.ts';

const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const measurer = createFixedMeasurer(6, 14);

const layout = (part: OoxmlPart): SemanticLayout => layoutSemanticDocument(part, 1, { measurer });

function comprehensive(): OoxmlPart {
  const bytes = readFileSync(
    new URL('./fixtures/comprehensive-word-element-test.docx', import.meta.url)
  );
  const result = readOoxmlPackage(new Uint8Array(bytes));
  if (!result.ok) throw new Error(result.reason);
  const main = result.package.parts.get(result.package.mainDocumentPart);
  if (!main) throw new Error('no main document part');
  return main;
}

/** One section of `count` short paragraphs, with the given `w:cols` element. */
function oneSection(cols: string, count = 6): OoxmlPart {
  const paragraphs = Array.from(
    { length: count },
    (_unused, index) => `<w:p><w:r><w:t>line ${index}</w:t></w:r></w:p>`
  );
  const result = readOoxmlPart(
    `<w:document xmlns:w="${W}"><w:body>${paragraphs.join('')}<w:sectPr>` +
      '<w:pgSz w:w="12240" w:h="15840"/>' +
      '<w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720"/>' +
      `${cols}</w:sectPr></w:body></w:document>`,
    { name: '/word/document.xml', contentType: 'app/xml' }
  );
  if (!result.ok) throw new Error(result.reason);
  return result.part;
}

/** The x center of a rule, in points from the content box's left edge. */
const center = (rule: { readonly x: number; readonly width: number }) => rule.x + rule.width / 2;

describe('w:cols/@w:sep', () => {
  test('comprehensive fixture: only the two-column section draws one centred rule', () => {
    const { pages } = layout(comprehensive());
    const withRules = pages.filter((page) => (page.columnSeparators?.length ?? 0) > 0);
    // The fixture's third section is the only one with `w:num="2" w:sep="true"`.
    expect(withRules.length).toBeGreaterThan(0);
    for (const page of withRules) {
      expect(page.columnSeparators).toHaveLength(1);
      const [rule] = page.columnSeparators!;
      // Equal columns: the gap is centred on the content box. 468pt wide, so 234pt.
      expect(center(rule!)).toBeCloseTo(page.contentBox.width / 2, 6);
      expect(center(rule!)).toBeCloseTo(234, 6);
      expect(rule!.height).toBeGreaterThan(0);
    }
    // The rule-bearing pages are one contiguous run: the section, and nothing else.
    const indexes = withRules.map((page) => page.index);
    expect(indexes.at(-1)! - indexes[0]! + 1).toBe(indexes.length);
  });

  test('sep off, absent, or one column draws nothing', () => {
    for (const cols of [
      '<w:cols w:num="2" w:space="720" w:sep="0"/>',
      '<w:cols w:num="2" w:space="720"/>',
      '<w:cols w:num="1" w:space="720" w:sep="1"/>',
      '',
    ]) {
      for (const page of layout(oneSection(cols)).pages) {
        expect(page.columnSeparators ?? []).toEqual([]);
      }
    }
  });

  test('three equal columns draw two rules, one in each gap', () => {
    const [page] = layout(oneSection('<w:cols w:num="3" w:space="720" w:sep="1"/>')).pages;
    // 468pt content, two 36pt gaps: columns of 132pt start at 0, 168 and 336.
    expect(page!.columnSeparators!.map(center)).toEqual([150, 318]);
  });

  test('unequal columns centre the rule in the authored gap', () => {
    const [page] = layout(
      oneSection(
        '<w:cols w:num="2" w:sep="1" w:equalWidth="0">' +
          '<w:col w:w="2880" w:space="720"/><w:col w:w="5760"/></w:cols>'
      )
    ).pages;
    // The first column is 144pt wide and its gap is 36pt, so the rule centres at 162pt.
    expect(page!.columnSeparators!.map(center)).toEqual([162]);
  });

  test('the rule spans only the used height of the column region', () => {
    const short = layout(oneSection('<w:cols w:num="2" w:space="720" w:sep="1"/>', 2)).pages[0]!;
    const tall = layout(oneSection('<w:cols w:num="2" w:space="720" w:sep="1"/>', 20)).pages[0]!;
    expect(short.columnSeparators![0]!.height).toBeGreaterThan(0);
    expect(tall.columnSeparators![0]!.height).toBeGreaterThan(short.columnSeparators![0]!.height);
    expect(tall.columnSeparators![0]!.height).toBeLessThanOrEqual(tall.contentBox.height);
  });
});
