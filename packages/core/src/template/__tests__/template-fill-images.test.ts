// Image fill (`template-report-generation` task 3.6): the scenarios of the requirement
// "Images", plus a wrong content type, a missing value, and the template picture size.

import { describe, expect, test } from 'bun:test';
import { unzipSync } from 'fflate';
import { fillTemplate } from '../template-fill.ts';
import { filled, partXml } from './template-fill-output.ts';
import {
  cell,
  IMAGE_REL_ID,
  p,
  pictureRun,
  pngHeader,
  run,
  sdt,
  tbl,
  templateDocxBytes,
  tr,
} from './template-docx.ts';

const PICTURE = '<w:picture/>';
const photoControl = sdt('dx:image:photo', pictureRun(), PICTURE);
const png = (width: number) => ({ bytes: pngHeader(width), contentType: 'image/png' });

/** Every `attribute="value"` value in a string, in order. */
function attributeValues(xml: string, attribute: string): string[] {
  const values: string[] = [];
  let index = xml.indexOf(`${attribute}="`);
  while (index >= 0) {
    const start = index + attribute.length + 2;
    values.push(xml.slice(start, xml.indexOf('"', start)));
    index = xml.indexOf(`${attribute}="`, start);
  }
  return values;
}

/** The pixel width of the PNG that each picture of the body shows, in document order. */
function pictureWidths(bytes: Uint8Array): number[] {
  const files = unzipSync(bytes);
  const rels = partXml(bytes, 'word/_rels/document.xml.rels');
  const targets = new Map<string, string>();
  for (const relationship of rels.split('<Relationship ').slice(1)) {
    const [id] = attributeValues(relationship, 'Id');
    const [target] = attributeValues(relationship, 'Target');
    targets.set(id!, target!);
  }
  return attributeValues(partXml(bytes), 'r:embed').map((id) => {
    const media = files[`word/${targets.get(id)}`];
    if (!media) throw new Error(`no media for ${id}`);
    return new DataView(media.buffer, media.byteOffset).getUint32(16);
  });
}

const fill = (body: string, data: unknown, options = {}) =>
  fillTemplate(templateDocxBytes({ body, image: pngHeader(1) }), data, options);

describe('fillTemplate: images', () => {
  test('product photo in each row', async () => {
    const body = tbl(sdt('dx:list:products', tr(cell(run('{{ name }}')), cell(photoControl))));
    const products = [10, 20, 30].map((width) => ({ name: `P${width}`, photo: png(width) }));
    const result = filled(await fill(body, { products }));
    expect(result.warnings).toEqual([]);
    expect(pictureWidths(result.bytes)).toEqual([10, 20, 30]);
    // The pictures keep the size of the template picture.
    const extents = attributeValues(partXml(result.bytes), 'cx');
    expect(new Set(extents)).toEqual(new Set(['914400']));
  });

  test('URL instead of bytes', async () => {
    const realFetch = globalThis.fetch;
    let fetched = false;
    globalThis.fetch = (async () => {
      fetched = true;
      throw new Error('no network in tests');
    }) as unknown as typeof fetch;
    try {
      const result = filled(await fill(p(photoControl), { photo: 'https://example.com/a.png' }));
      expect(fetched).toBe(false);
      expect(result.warnings).toMatchObject([{ code: 'invalid-image', path: 'photo' }]);
      expect(pictureWidths(result.bytes)).toEqual([1]);
    } finally {
      globalThis.fetch = realFetch;
    }
  });

  test('a wrong content type keeps the template picture', async () => {
    const value = { bytes: pngHeader(5), contentType: 'image/jpeg' };
    const result = filled(await fill(p(photoControl), { photo: value }));
    expect(result.warnings).toMatchObject([{ code: 'invalid-image', path: 'photo' }]);
    expect(pictureWidths(result.bytes)).toEqual([1]);
  });

  test('an unsupported content type and bytes over the cap', async () => {
    const svg = { bytes: new Uint8Array([0x3c]), contentType: 'image/svg+xml' };
    const huge = { bytes: new Uint8Array(10 * 1024 * 1024 + 1), contentType: 'image/png' };
    for (const photo of [svg, huge]) {
      const result = filled(await fill(p(photoControl), { photo }));
      expect(result.warnings).toMatchObject([{ code: 'invalid-image', path: 'photo' }]);
    }
  });

  test('a missing image keeps the template picture', async () => {
    const result = filled(await fill(p(photoControl), {}));
    expect(result.warnings).toMatchObject([{ code: 'missing-value', path: 'photo' }]);
    expect(pictureWidths(result.bytes)).toEqual([1]);
  });

  test('an invalid image does not reject in strict mode', async () => {
    const result = filled(await fill(p(photoControl), { photo: 'x' }, { strict: true }));
    expect(result.warnings).toMatchObject([{ code: 'invalid-image' }]);
  });

  test('the old media goes when no picture uses it', async () => {
    const result = filled(await fill(p(photoControl), { photo: png(7) }));
    const media = Object.keys(unzipSync(result.bytes)).filter((name) => name.includes('media/'));
    expect(media).toHaveLength(1);
    expect(partXml(result.bytes, 'word/_rels/document.xml.rels')).not.toContain(IMAGE_REL_ID);
  });
});
