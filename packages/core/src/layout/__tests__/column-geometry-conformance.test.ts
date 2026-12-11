// `CT_Columns` geometry (scoped-header-footer-editing task 11.7).
//
// `section-properties.ts` reads `w:cols` and its `w:col` children (`columnDefinitions`), and
// `section-columns.ts` resolves them to content-box-relative points (`resolveSectionColumns`).
// These tests pin where body text lands: each column's left edge and width, for equal and
// unequal columns, left-to-right and right-to-left, and the fallback for a declaration that
// does not list every column.

import { describe, expect, test } from 'bun:test';
import { readOoxmlPart, type OoxmlPart } from '../../store/package/ooxml-tree.ts';
import { createFixedMeasurer, layoutSemanticDocument } from '../index.ts';

const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const measurer = createFixedMeasurer(6, 14);

/** Letter with 1.5in side margins: 432pt of text width. Enough lines to fill every column. */
function section(cols: string, extra = ''): OoxmlPart {
  const lines = Array.from(
    { length: 140 },
    (_unused, index) => `<w:p><w:r><w:t>line ${index}</w:t></w:r></w:p>`
  );
  const result = readOoxmlPart(
    `<w:document xmlns:w="${W}"><w:body>${lines.join('')}<w:sectPr>` +
      '<w:pgSz w:w="12240" w:h="15840"/>' +
      '<w:pgMar w:top="1440" w:right="1800" w:bottom="1440" w:left="1800" w:header="720" w:footer="720"/>' +
      `${cols}${extra}</w:sectPr></w:body></w:document>`,
    { name: '/word/document.xml', contentType: 'app/xml' }
  );
  if (!result.ok) throw new Error(result.reason);
  return result.part;
}

/** The distinct column slots on page 1, as `[left, width]` in flow order. */
function columns(part: OoxmlPart): number[][] {
  const page = layoutSemanticDocument(part, 1, { measurer }).pages[0]!;
  const seen: number[][] = [];
  for (const fragment of page.fragments) {
    const slot = [fragment.box.x, fragment.box.width];
    const last = seen.at(-1);
    if (!last || last[0] !== slot[0] || last[1] !== slot[1]) seen.push(slot);
  }
  return seen;
}

describe('w:cols column geometry', () => {
  test('equal columns split the width after the gaps', () => {
    // (432 - 2 * 36) / 3 = 120pt columns.
    expect(columns(section('<w:cols w:num="3" w:space="720"/>'))).toEqual([
      [0, 120],
      [156, 120],
      [312, 120],
    ]);
  });

  test('equal columns ignore w:col children', () => {
    expect(
      columns(
        section(
          '<w:cols w:num="2" w:space="720" w:equalWidth="1"><w:col w:w="1440" w:space="2880"/><w:col w:w="1440"/></w:cols>'
        )
      )
    ).toEqual([
      [0, 198],
      [234, 198],
    ]);
  });

  test('unequal columns use each w:col width and the space after it', () => {
    // 2880 twips = 144pt, then 720 = 36pt of space, then 5040 = 252pt.
    expect(
      columns(
        section(
          '<w:cols w:num="2" w:equalWidth="0"><w:col w:w="2880" w:space="720"/><w:col w:w="5040"/></w:cols>'
        )
      )
    ).toEqual([
      [0, 144],
      [180, 252],
    ]);
  });

  test('three unequal columns each keep their own gap', () => {
    expect(
      columns(
        section(
          '<w:cols w:num="3" w:equalWidth="0">' +
            '<w:col w:w="1440" w:space="360"/><w:col w:w="2880" w:space="720"/><w:col w:w="2880"/>' +
            '</w:cols>'
        )
      )
    ).toEqual([
      [0, 72],
      [90, 144],
      [270, 144],
    ]);
  });

  test('a declaration that lists fewer w:col than w:num falls back to equal columns', () => {
    expect(
      columns(
        section(
          '<w:cols w:num="3" w:space="720" w:equalWidth="0"><w:col w:w="1440" w:space="360"/><w:col w:w="2880"/></w:cols>'
        )
      )
    ).toEqual([
      [0, 120],
      [156, 120],
      [312, 120],
    ]);
  });

  test('a right-to-left section mirrors unequal columns', () => {
    // The first column (144pt) sits at the right edge; the second (252pt) at the left.
    expect(
      columns(
        section(
          '<w:cols w:num="2" w:equalWidth="0"><w:col w:w="2880" w:space="720"/><w:col w:w="5040"/></w:cols>',
          '<w:bidi/>'
        )
      )
    ).toEqual([
      [288, 144],
      [0, 252],
    ]);
  });
});
