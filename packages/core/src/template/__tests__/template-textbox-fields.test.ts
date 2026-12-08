// Markers in text boxes (`report-designer-textbox-fields` tasks 1.1 to 1.3): the live copy of
// a text box gives the markers and is filled, save writes the filled story in both copies,
// and list copies give their drawings new `wp:docPr` ids.

import { describe, expect, test } from 'bun:test';
import {
  readOoxmlPackage,
  writeOoxmlPackage,
  type OoxmlPackage,
} from '../../store/package/ooxml-package.ts';
import { canonicalOoxmlFingerprint } from '../../store/package/ooxml-tree.ts';
import { fillTemplate } from '../template-fill.ts';
import type { TemplateControlMarker } from '../template-markers.ts';
import { validateTemplate } from '../template-validate.ts';
import { filled, partXml, textOf } from './template-fill-output.ts';
import {
  cell,
  fieldParagraph,
  p,
  pictureRun,
  pngHeader,
  run,
  sdt,
  tbl,
  templateDocxBytes,
  TEXTBOX_NAMESPACES,
  textboxRun,
  tr,
  type TemplateDocxParts,
} from './template-docx.ts';

const TEXT = { type: 'text' };
const schemaOf = (fields: Record<string, unknown>) => ({ version: 1, fields });

/** A body paragraph that anchors a text box with `story`. */
const boxParagraph = (story: string, options?: Parameters<typeof textboxRun>[1]) =>
  p(run('Anchor') + textboxRun(story, options));

const markersOf = (parts: TemplateDocxParts, schema?: unknown) =>
  validateTemplate(templateDocxBytes(parts), schema);

/** The kind, the path, and the part of each control marker. */
const controlMarkers = (parts: TemplateDocxParts, schema?: unknown) =>
  markersOf(parts, schema)
    .markers.filter((marker): marker is TemplateControlMarker => marker.form === 'control')
    .map((marker) => [marker.kind, marker.path.text, marker.partName]);

/** Every `attribute="value"` value of an element in a string, in order. */
function attributeValues(xml: string, element: string, attribute: string): string[] {
  const values: string[] = [];
  let index = xml.indexOf(`<${element} `);
  while (index >= 0) {
    const end = xml.indexOf('>', index);
    const match = new RegExp(`\\s${attribute}="([^"]*)"`).exec(xml.slice(index, end));
    if (match) values.push(match[1]!);
    index = xml.indexOf(`<${element} `, end);
  }
  return values;
}

/** The inner XML of each `w:txbxContent` of a part, in document order. */
function textboxStories(xml: string): string[] {
  const stories: string[] = [];
  let index = xml.indexOf('<w:txbxContent');
  while (index >= 0) {
    const start = xml.indexOf('>', index) + 1;
    const end = xml.indexOf('</w:txbxContent>', start);
    stories.push(xml.slice(start, end));
    index = xml.indexOf('<w:txbxContent', end);
  }
  return stories;
}

function open(bytes: Uint8Array): OoxmlPackage {
  const result = readOoxmlPackage(bytes);
  if (!result.ok) throw new Error(`package read failed: ${result.reason}`);
  return result.package;
}

describe('validateTemplate: markers in text boxes', () => {
  test('a field in a DrawingML text box (spec scenario "Field in a text box")', () => {
    const parts = { body: boxParagraph(fieldParagraph('name'), { fallback: false }) };
    expect(controlMarkers(parts)).toEqual([['field', 'name', '/word/document.xml']]);
    expect(markersOf(parts).problems).toEqual([]);
  });

  test('a Word text box with two copies gives one marker (spec scenario "Two copies")', () => {
    const parts = { body: boxParagraph(fieldParagraph('name')) };
    expect(controlMarkers(parts)).toEqual([['field', 'name', '/word/document.xml']]);
    expect(markersOf(parts).problems).toEqual([]);
  });

  test('the namespaces of the choice can come from the root element', () => {
    const parts = {
      body: boxParagraph(fieldParagraph('name'), { declare: false }),
      namespaces: TEXTBOX_NAMESPACES,
    };
    expect(controlMarkers(parts)).toEqual([['field', 'name', '/word/document.xml']]);
  });

  test('only the live copy gives markers when the copies differ', () => {
    const parts = {
      body: boxParagraph(fieldParagraph('name'), { fallbackStory: fieldParagraph('legacy') }),
    };
    expect(controlMarkers(parts)).toEqual([['field', 'name', '/word/document.xml']]);
  });

  test('the fallback is the live copy when the choice needs an unsupported namespace', () => {
    const parts = {
      body: boxParagraph(fieldParagraph('name'), {
        requires: 'wps unknown',
        fallbackStory: fieldParagraph('legacy'),
      }),
      namespaces: 'xmlns:unknown="urn:example:unknown"',
    };
    expect(controlMarkers(parts)).toEqual([['field', 'legacy', '/word/document.xml']]);
  });

  test('a text box in a header gives the header part name', () => {
    const parts = { body: p(run('Body')), headers: [boxParagraph(fieldParagraph('title'))] };
    expect(controlMarkers(parts)).toEqual([['field', 'title', '/word/header1.xml']]);
  });

  test('a text box in a list prototype resolves against the item (spec "Text box in a list band")', () => {
    const body = sdt('dx:list:items', boxParagraph(fieldParagraph('sku')));
    const schema = schemaOf({ 'items[].sku': TEXT });
    expect(controlMarkers({ body }, schema)).toEqual([
      ['list', 'items', '/word/document.xml'],
      ['field', 'sku', '/word/document.xml'],
    ]);
    const { markers, problems } = markersOf({ body }, schema);
    expect(problems).toEqual([]);
    expect(markers[1]).toMatchObject({ parent: 0, listDepth: 1 });
  });

  test('a field outside the list in a box does not match an item path', () => {
    const body = boxParagraph(fieldParagraph('sku'));
    const { problems } = markersOf({ body }, schemaOf({ 'items[].sku': TEXT }));
    expect(problems.map((problem) => problem.code)).toContain('unknown-field');
  });
});

describe('fillTemplate: text boxes', () => {
  test('fills the field in a DrawingML text box (spec scenario "Field in a text box")', async () => {
    const bytes = templateDocxBytes({
      body: boxParagraph(fieldParagraph('name'), { fallback: false }),
    });
    const xml = partXml(filled(await fillTemplate(bytes, { name: 'Ana' })).bytes);
    expect(textboxStories(xml).map(textOf)).toEqual(['Ana']);
    expect(xml).not.toContain('dx:');
  });

  test('both copies of a Word text box show the value (spec scenario "Both copies")', async () => {
    const bytes = templateDocxBytes({ body: boxParagraph(fieldParagraph('name')) });
    const xml = partXml(filled(await fillTemplate(bytes, { name: 'Ana' })).bytes);
    expect(textboxStories(xml).map(textOf)).toEqual(['Ana', 'Ana']);
    expect(xml).not.toContain('dx:');
  });

  test('save writes the filled live copy over a fallback that differed', async () => {
    const bytes = templateDocxBytes({
      body: boxParagraph(fieldParagraph('name'), { fallbackStory: fieldParagraph('legacy') }),
    });
    const result = filled(await fillTemplate(bytes, { name: 'Ana' }));
    expect(result.warnings).toEqual([]);
    expect(textboxStories(partXml(result.bytes)).map(textOf)).toEqual(['Ana', 'Ana']);
  });

  test('fills a text box in a header', async () => {
    const bytes = templateDocxBytes({
      body: p(run('Body')),
      headers: [boxParagraph(fieldParagraph('title'))],
    });
    const xml = partXml(
      filled(await fillTemplate(bytes, { title: 'Report' })).bytes,
      'word/header1.xml'
    );
    expect(textboxStories(xml).map(textOf)).toEqual(['Report', 'Report']);
  });
});

describe('fillTemplate: drawing ids in list copies', () => {
  const rowBand = tbl(
    tr(cell(run('SKU')), cell(run('Box'))) +
      sdt('dx:list:items', tr(cell(run('Item')), cell(textboxRun(fieldParagraph('sku')))))
  );
  const items = { items: [{ sku: 'A1' }, { sku: 'B2' }] };

  test('a text box in a row band (spec scenario "Text box in a repeated band")', async () => {
    const result = filled(await fillTemplate(templateDocxBytes({ body: rowBand }), items));
    const xml = partXml(result.bytes);
    expect(textboxStories(xml).map(textOf)).toEqual(['A1', 'A1', 'B2', 'B2']);
    const ids = attributeValues(xml, 'wp:docPr', 'id');
    expect(ids).toHaveLength(2);
    expect(ids[0]).toBe('7');
    expect(new Set(ids).size).toBe(2);
  });

  test('a picture in a row band (spec scenario "Picture in a repeated band")', async () => {
    const photo = sdt('dx:image:photo', pictureRun(), '<w:picture/>');
    const body = tbl(sdt('dx:list:items', tr(cell(photo), cell(run('Item')))));
    const png = { bytes: pngHeader(2), contentType: 'image/png' };
    const data = { items: [{ photo: png }, { photo: png }, { photo: png }] };
    const bytes = templateDocxBytes({ body, image: pngHeader(1) });
    const xml = partXml(filled(await fillTemplate(bytes, data)).bytes);
    const ids = attributeValues(xml, 'wp:docPr', 'id');
    expect(ids).toHaveLength(3);
    expect(new Set(ids).size).toBe(3);
  });

  test('the new ids skip the ids of other parts', async () => {
    const bytes = templateDocxBytes({
      body: rowBand,
      headers: [boxParagraph(fieldParagraph('title'), { docPrId: 8 })],
    });
    const result = filled(await fillTemplate(bytes, { ...items, title: 'T' }));
    const body = attributeValues(partXml(result.bytes), 'wp:docPr', 'id');
    const header = attributeValues(partXml(result.bytes, 'word/header1.xml'), 'wp:docPr', 'id');
    expect(header).toEqual(['8']);
    expect(new Set([...body, ...header]).size).toBe(3);
  });

  test('a template without repeated drawings keeps its ids', async () => {
    const bytes = templateDocxBytes({ body: boxParagraph(fieldParagraph('name')) });
    const xml = partXml(filled(await fillTemplate(bytes, { name: 'Ana' })).bytes);
    expect(attributeValues(xml, 'wp:docPr', 'id')).toEqual(['7']);
  });

  test('two fills give the same bytes, and the output reopens with a stable fingerprint', async () => {
    const bytes = templateDocxBytes({ body: rowBand });
    const first = filled(await fillTemplate(bytes, items)).bytes;
    const second = filled(await fillTemplate(bytes, items)).bytes;
    expect(second).toEqual(first);

    const reopened = open(first);
    const saved = open(writeOoxmlPackage(reopened));
    const name = reopened.mainDocumentPart;
    expect(canonicalOoxmlFingerprint(saved.parts.get(name)!)).toBe(
      canonicalOoxmlFingerprint(reopened.parts.get(name)!)
    );
  });
});
