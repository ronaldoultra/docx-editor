// Keyword placeholders: find, replace in one undo step, insert, and the reactive signals.
import { ChangeDetectionStrategy, Component, signal, viewChild } from '@angular/core';
import type { DocxEditorInstance, EditorModule } from '@docx-editor.dev/core/editor';
import { TestBed } from '@angular/core/testing';
import { strFromU8, strToU8, unzipSync, zipSync } from 'fflate';
import { afterEach, beforeEach, describe, expect, test, vi } from 'vitest';
import { docx, paragraph } from '../../testing/docx';
import { configureZoneless, engineOf, settle, typeText } from '../../testing/harness';
import { DocxEditorContentComponent } from '../content.component';
import { DocxEditorRootDirective, type DocxEditorRootMode } from '../root.directive';
import { DocxEditorViewportComponent } from '../viewport.component';
import {
  findDocxKeywords,
  insertDocxKeyword,
  replaceDocxKeywords,
  type DocxKeywordApplied,
} from './keyword-replace';
import { mapDocxKeywordsApplied, restoreDocxKeywords } from './keyword-restore';
import { injectDocxKeywords, type DocxKeywordsState } from './keywords';

const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const CT = 'http://schemas.openxmlformats.org/package/2006/content-types';
const PKG = 'http://schemas.openxmlformats.org/package/2006/relationships';
const WML = 'application/vnd.openxmlformats-officedocument.wordprocessingml';
const NS =
  `xmlns:w="${W}" xmlns:r="${R}" ` +
  'xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" ' +
  'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" ' +
  'xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"';

const textBox = (text: string): string =>
  '<w:r><w:drawing><wp:anchor distT="0" distB="0" distL="0" distR="0" simplePos="0" ' +
  'relativeHeight="1" behindDoc="0" locked="0" layoutInCell="1" allowOverlap="1">' +
  '<wp:simplePos x="0" y="0"/><wp:positionH relativeFrom="column"><wp:posOffset>0</wp:posOffset>' +
  '</wp:positionH><wp:positionV relativeFrom="paragraph"><wp:posOffset>0</wp:posOffset></wp:positionV>' +
  '<wp:extent cx="2540000" cy="635000"/><wp:effectExtent l="0" t="0" r="0" b="0"/><wp:wrapNone/>' +
  '<wp:docPr id="1" name="Text Box 1"/><wp:cNvGraphicFramePr/><a:graphic>' +
  '<a:graphicData uri="http://schemas.microsoft.com/office/word/2010/wordprocessingShape">' +
  '<wps:wsp><wps:cNvSpPr txBox="1"/><wps:spPr><a:xfrm><a:off x="0" y="0"/>' +
  '<a:ext cx="2540000" cy="635000"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom>' +
  `</wps:spPr><wps:txbx><w:txbxContent>${paragraph(text)}</w:txbxContent></wps:txbx>` +
  '<wps:bodyPr/></wps:wsp></a:graphicData></a:graphic></wp:anchor></w:drawing></w:r>';

/** A body with a table, a footnote and a text box, plus a header and a footer. */
function storiesDocx(): Uint8Array {
  const override = (name: string, type: string) =>
    `<Override PartName="/word/${name}" ContentType="${WML}.${type}+xml"/>`;
  const rel = (id: string, type: string, target: string) =>
    `<Relationship Id="${id}" Type="${R}/${type}" Target="${target}"/>`;
  const body =
    `<w:tbl><w:tblGrid><w:gridCol w:w="4000"/></w:tblGrid><w:tr><w:tc>` +
    `${paragraph('Cell {{ person }}')}</w:tc></w:tr></w:tbl>` +
    `<w:p><w:r><w:t xml:space="preserve">Note</w:t></w:r>` +
    `<w:r><w:footnoteReference w:id="1"/></w:r></w:p>` +
    `<w:p>${textBox('Box {{ person }}')}</w:p>` +
    `<w:sectPr><w:headerReference w:type="default" r:id="rIdH"/>` +
    `<w:footerReference w:type="default" r:id="rIdF"/></w:sectPr>`;
  return zipSync({
    '[Content_Types].xml': strToU8(
      `<Types xmlns="${CT}"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>` +
        override('document.xml', 'document.main') +
        override('header1.xml', 'header') +
        override('footer1.xml', 'footer') +
        override('footnotes.xml', 'footnotes') +
        '</Types>'
    ),
    '_rels/.rels': strToU8(
      `<Relationships xmlns="${PKG}">${rel('rId1', 'officeDocument', 'word/document.xml')}</Relationships>`
    ),
    'word/_rels/document.xml.rels': strToU8(
      `<Relationships xmlns="${PKG}">${rel('rIdH', 'header', 'header1.xml')}` +
        `${rel('rIdF', 'footer', 'footer1.xml')}${rel('rIdN', 'footnotes', 'footnotes.xml')}</Relationships>`
    ),
    'word/document.xml': strToU8(`<w:document ${NS}><w:body>${body}</w:body></w:document>`),
    'word/header1.xml': strToU8(
      `<w:hdr xmlns:w="${W}">${paragraph('Header {{ person }}')}</w:hdr>`
    ),
    'word/footer1.xml': strToU8(
      `<w:ftr xmlns:w="${W}">${paragraph('Footer {{ person }}')}</w:ftr>`
    ),
    'word/footnotes.xml': strToU8(
      `<w:footnotes xmlns:w="${W}">` +
        '<w:footnote w:type="separator" w:id="-1"><w:p><w:r><w:separator/></w:r></w:p></w:footnote>' +
        '<w:footnote w:type="continuationSeparator" w:id="0"><w:p><w:r><w:continuationSeparator/></w:r></w:p></w:footnote>' +
        `<w:footnote w:id="1">${paragraph('Footnote {{ person }}')}</w:footnote></w:footnotes>`
    ),
  });
}

/** The review module that suggesting mode needs. */
const REVIEW: EditorModule = {
  id: 'review',
  review: {
    displayModes: ['all-markup', 'proposed', 'original'],
    collectReviewItems: () => [],
    revisionItemsOfParagraph: () => [],
  },
};

@Component({
  selector: 'spec-keywords-probe',
  changeDetection: ChangeDetectionStrategy.OnPush,
  template: '<span data-spec-mode>{{ keywords.mode() }}</span>',
})
class KeywordsProbe {
  readonly keywords: DocxKeywordsState = injectDocxKeywords(() => ({ highlight: true }));
}

@Component({
  selector: 'spec-keywords-host',
  imports: [
    DocxEditorRootDirective,
    DocxEditorViewportComponent,
    DocxEditorContentComponent,
    KeywordsProbe,
  ],
  changeDetection: ChangeDetectionStrategy.OnPush,
  template: `<ng-container
    docxEditorRoot
    [document]="bytes()"
    [mode]="mode()"
    [author]="author()"
    [modules]="modules()"
  >
    <docx-editor-viewport><docx-editor-content /></docx-editor-viewport>
    @if (probe()) {
      <spec-keywords-probe />
    }
  </ng-container>`,
})
class KeywordsHost {
  readonly bytes = signal<Uint8Array>(docx(''));
  readonly mode = signal<DocxEditorRootMode | undefined>(undefined);
  readonly author = signal<string | undefined>(undefined);
  readonly modules = signal<readonly EditorModule[] | undefined>(undefined);
  readonly probe = signal(false);
  readonly root = viewChild.required(DocxEditorRootDirective);
  readonly probeComponent = viewChild(KeywordsProbe);
  editor(): DocxEditorInstance {
    return engineOf(this.root().context.editor());
  }
}

async function open(
  bytes: Uint8Array,
  setup: (host: KeywordsHost) => void = () => {}
): Promise<{ host: KeywordsHost; editor: DocxEditorInstance; settle: () => Promise<void> }> {
  const fixture = TestBed.createComponent(KeywordsHost);
  fixture.componentInstance.bytes.set(bytes);
  setup(fixture.componentInstance);
  document.body.append(fixture.nativeElement as HTMLElement);
  await settle(fixture);
  const host = fixture.componentInstance;
  return { host, editor: host.editor(), settle: () => settle(fixture) };
}

const texts = (editor: DocxEditorInstance): string[] =>
  editor.getParagraphs().map((paragraph) => paragraph.acceptedText);

async function documentXml(editor: DocxEditorInstance): Promise<string> {
  const files = unzipSync(new Uint8Array(await editor.save()));
  return strFromU8(files['word/document.xml']!);
}

describe('keyword placeholders', () => {
  beforeEach(() => configureZoneless());
  afterEach(() => document.body.replaceChildren());

  test('finds spaced and unspaced placeholders and replaces them with one value', async () => {
    const { editor } = await open(
      docx(paragraph('Dear {{ person }},') + paragraph('Signed: {{person}}'))
    );
    const matches = findDocxKeywords(editor);
    expect(matches.map((match) => [match.key, match.raw])).toEqual([
      ['person', '{{ person }}'],
      ['person', '{{person}}'],
    ]);
    expect(matches.every((match) => match.ranges.length > 0)).toBe(true);

    const outcome = replaceDocxKeywords(editor, { person: 'JOÃO' });
    expect(outcome).toMatchObject({ replaced: 2, skipped: 0, missingKeys: [], refused: [] });
    expect(texts(editor)).toEqual(['Dear JOÃO,', 'Signed: JOÃO']);
  });

  test('reads a placeholder split across runs and keeps the formatting of its first run', async () => {
    const { editor } = await open(
      docx(
        '<w:p><w:r><w:rPr><w:b/><w:color w:val="FF0000"/></w:rPr><w:t xml:space="preserve">{{ </w:t></w:r>' +
          '<w:r><w:t>person</w:t></w:r><w:r><w:t xml:space="preserve"> }}</w:t></w:r></w:p>'
      )
    );
    expect(findDocxKeywords(editor).map((match) => match.raw)).toEqual(['{{ person }}']);
    expect(replaceDocxKeywords(editor, { person: 'JOÃO' }).replaced).toBe(1);
    expect(texts(editor)).toEqual(['JOÃO']);
    const xml = await documentXml(editor);
    expect(xml).toMatch(/<w:b\/>[\s\S]*<w:color w:val="FF0000"\/>[\s\S]*JOÃO/);
  });

  test('covers tables, headers, footers, footnotes and text boxes, with one undo', async () => {
    const { editor } = await open(storiesDocx());
    const found = findDocxKeywords(editor).map(
      (match) => editor.getParagraphText(match.blockId)!.acceptedText.split(' ')[0]
    );
    expect(found.sort()).toEqual(['Box', 'Cell', 'Footer', 'Footnote', 'Header']);

    const outcome = replaceDocxKeywords(editor, { person: 'JOÃO' });
    expect(outcome.replaced).toBe(5);
    expect(outcome.refused).toEqual([]);
    expect(findDocxKeywords(editor)).toEqual([]);
    expect(texts(editor).filter((text) => text.includes('JOÃO'))).toHaveLength(5);

    expect(editor.exec({ type: 'undo' })).toMatchObject({ ok: true });
    expect(findDocxKeywords(editor)).toHaveLength(5);
    expect(texts(editor).some((text) => text.includes('JOÃO'))).toBe(false);
  });

  test('replaces in one pass, so a value that holds a placeholder stays as written', async () => {
    const { editor } = await open(docx(paragraph('{{ a }} and {{ b }}')));
    expect(replaceDocxKeywords(editor, { a: '{{ b }}', b: 'JOÃO' }).replaced).toBe(2);
    expect(texts(editor)).toEqual(['{{ b }} and JOÃO']);
  });

  test('applied values report their new location', async () => {
    const { editor } = await open(docx(paragraph('{{ a }} and {{ b }}')));
    const outcome = replaceDocxKeywords(editor, { a: 'JOÃO SILVA', b: 'X' });
    expect(texts(editor)).toEqual(['JOÃO SILVA and X']);
    expect(outcome.applied.map((entry) => [entry.key, entry.raw, entry.value])).toEqual([
      ['a', '{{ a }}', 'JOÃO SILVA'],
      ['b', '{{ b }}', 'X'],
    ]);
    for (const entry of outcome.applied) {
      const text = editor.getParagraphText(entry.blockId)!.acceptedText;
      expect(entry.paragraphText).toBe(text);
      expect(text.slice(entry.start, entry.start + entry.value.length)).toBe(entry.value);
    }
    expect(outcome.applied[1]!.start).toBe('JOÃO SILVA and '.length);
  });

  test('refused placeholders are not applied', async () => {
    const { editor } = await open(
      docx(
        '<w:sdt><w:sdtPr><w:lock w:val="contentLocked"/><w:id w:val="3"/></w:sdtPr>' +
          `<w:sdtContent>${paragraph('Locked {{ person }}')}</w:sdtContent></w:sdt>` +
          paragraph('Open {{ person }}')
      )
    );
    const outcome = replaceDocxKeywords(editor, { person: 'JOÃO' });
    expect(outcome.applied).toHaveLength(1);
    const [entry] = outcome.applied;
    expect(entry).toMatchObject({ key: 'person', raw: '{{ person }}', value: 'JOÃO', start: 5 });
    expect(entry!.paragraphText).toBe('Open JOÃO');
  });

  test('keeps keys without a value and lists them once', async () => {
    const { editor } = await open(
      docx(paragraph('{{ person }} in {{ city }}') + paragraph('{{ city }}'))
    );
    const outcome = replaceDocxKeywords(editor, new Map([['person', 'JOÃO']]));
    expect(outcome.missingKeys).toEqual(['city']);
    expect(texts(editor)).toEqual(['JOÃO in {{ city }}', '{{ city }}']);
  });

  test('never reads inherited properties for document keys', async () => {
    const { editor } = await open(
      docx(paragraph('{{ __proto__ }} {{ constructor }} {{ toString }}'))
    );
    const outcome = replaceDocxKeywords(editor, { person: 'JOÃO' });
    expect(outcome.replaced).toBe(0);
    expect(outcome.missingKeys).toEqual(['__proto__', 'constructor', 'toString']);
    expect(texts(editor)).toEqual(['{{ __proto__ }} {{ constructor }} {{ toString }}']);
  });

  test('records tracked replacements in suggesting mode', async () => {
    const { editor } = await open(docx(paragraph('Dear {{ person }}')), (host) => {
      host.modules.set([REVIEW]);
      host.mode.set('suggesting');
      host.author.set('Ada');
    });
    expect(editor.getEditingMode()).toBe('suggesting');
    expect(replaceDocxKeywords(editor, { person: 'JOÃO' }).replaced).toBe(1);
    const xml = await documentXml(editor);
    expect(xml).toMatch(/<w:del [^>]*w:author="Ada"[\s\S]*\{\{ person \}\}/);
    expect(xml).toMatch(/<w:ins [^>]*w:author="Ada"[\s\S]*JOÃO/);
  });

  test('accepted text holds the value after a tracked replacement', async () => {
    const { editor } = await open(docx(paragraph('Dear {{ person }}')), (host) => {
      host.modules.set([REVIEW]);
      host.mode.set('suggesting');
      host.author.set('Ada');
    });
    expect(replaceDocxKeywords(editor, { person: 'JOÃO' }).replaced).toBe(1);
    // The applied record locates values in `acceptedText`, so it must hold the insertion.
    expect(texts(editor)).toEqual(['Dear JOÃO']);
  });

  test('refuses in viewing mode and changes nothing', async () => {
    const { editor } = await open(docx(paragraph('Dear {{ person }}')));
    editor.exec({ type: 'setEditingMode', mode: 'viewing' });
    const outcome = replaceDocxKeywords(editor, { person: 'JOÃO' });
    expect(outcome.replaced).toBe(0);
    expect(outcome.skipped).toBe(1);
    expect(outcome.refused[0]!.code).toBe('readOnly');
    expect(texts(editor)).toEqual(['Dear {{ person }}']);
    expect(insertDocxKeyword(editor, 'person')).toBe(false);
    expect(texts(editor)).toEqual(['Dear {{ person }}']);
  });

  test('skips a locked content control and replaces the other matches', async () => {
    const { editor } = await open(
      docx(
        '<w:sdt><w:sdtPr><w:lock w:val="contentLocked"/><w:id w:val="3"/></w:sdtPr>' +
          `<w:sdtContent>${paragraph('Locked {{ person }}')}</w:sdtContent></w:sdt>` +
          paragraph('Open {{ person }}')
      )
    );
    const outcome = replaceDocxKeywords(editor, { person: 'JOÃO' });
    expect(outcome.replaced).toBe(1);
    expect(outcome.skipped).toBe(1);
    // The engine refuses the locked range; the other match still changes.
    expect(outcome.refused[0]!.match.raw).toBe('{{ person }}');
    expect(texts(editor)).toEqual(['Locked {{ person }}', 'Open JOÃO']);
  });

  test('refuses a value with a line break or U+FFFC', async () => {
    const { editor } = await open(docx(paragraph('Dear {{ person }}')));
    for (const value of ['JOÃO\nSILVA', 'JOÃO\uFFFC']) {
      const outcome = replaceDocxKeywords(editor, { person: value });
      expect(outcome).toMatchObject({ replaced: 0, skipped: 1 });
      expect(outcome.refused[0]!.code).toBe('invalidArgs');
    }
    expect(texts(editor)).toEqual(['Dear {{ person }}']);
  });

  test('inserts a placeholder at the caret and refuses invalid keys', async () => {
    const { editor } = await open(docx(paragraph('Dear ')));
    const surface = editor.surface!;
    const paragraphId = surface.session.paragraphIds()[0]!;
    surface.setSelection({ anchor: { paragraphId, offset: 5 }, head: { paragraphId, offset: 5 } });
    expect(insertDocxKeyword(editor, ' person ')).toBe(true);
    expect(texts(editor)).toEqual(['Dear {{ person }}']);
    for (const key of ['', 'first name', 'a}}', 'a\nb', '\uFFFC']) {
      expect(insertDocxKeyword(editor, key)).toBe(false);
    }
    expect(texts(editor)).toEqual(['Dear {{ person }}']);
  });

  test('injectDocxKeywords updates its signals, highlights, and clears the set on destroy', async () => {
    const view = await open(docx(paragraph('Dear {{ person }}')), (host) => host.probe.set(true));
    const { host, editor } = view;
    const keywords = host.probeComponent()!.keywords;
    expect(keywords.keys()).toEqual(['person']);
    expect(keywords.matches()).toHaveLength(1);
    expect(keywords.canReplace()).toBe(true);

    const clear = vi.spyOn(editor, 'clearHighlights');
    expect(keywords.replaceAll({ person: 'JOÃO' }).replaced).toBe(1);
    await view.settle();
    expect(keywords.keys()).toEqual([]);
    expect(keywords.matches()).toEqual([]);
    expect(texts(editor)).toEqual(['Dear JOÃO']);

    host.probe.set(false);
    await view.settle();
    expect(clear).toHaveBeenCalledWith('docx-keywords');
  });
});

describe('keyword mode', () => {
  beforeEach(() => configureZoneless());
  afterEach(() => document.body.replaceChildren());

  const withProbe = (bytes: Uint8Array) => open(bytes, (host) => host.probe.set(true));
  const renderedMode = () => document.querySelector('[data-spec-mode]')!.textContent;

  test('mode follows replace and restore', async () => {
    const view = await withProbe(docx(paragraph('Dear {{ person }}')));
    const keywords = view.host.probeComponent()!.keywords;
    expect(keywords.mode()).toBe('keys');

    keywords.replaceAll({ person: 'JOÃO' });
    expect(keywords.mode()).toBe('values');
    expect(keywords.applied()).toHaveLength(1);

    expect(keywords.restoreAll()).toMatchObject({ restored: 1, skipped: 0 });
    expect(keywords.mode()).toBe('keys');
    expect(keywords.applied()).toEqual([]);
    expect(keywords.keys()).toEqual(['person']);
    expect(texts(view.editor)).toEqual(['Dear {{ person }}']);
  });

  test('undo clears the values mode, without zone.js', async () => {
    const view = await withProbe(docx(paragraph('Dear {{ person }}')));
    const keywords = view.host.probeComponent()!.keywords;
    keywords.replaceAll({ person: 'JOÃO' });
    await view.settle();
    expect(renderedMode()).toBe('values');

    expect(view.editor.exec({ type: 'undo' })).toMatchObject({ ok: true });
    await view.settle();
    expect(texts(view.editor)).toEqual(['Dear {{ person }}']);
    expect(keywords.mode()).toBe('keys');
    expect(keywords.applied()).toEqual([]);
    expect(renderedMode()).toBe('keys');
  });

  test('undo of a restore brings back the values mode', async () => {
    const view = await withProbe(docx(paragraph('{{ a }} and {{ b }}')));
    const keywords = view.host.probeComponent()!.keywords;
    keywords.replaceAll({ a: 'JOÃO SILVA', b: 'X' });
    keywords.restoreAll();
    expect(keywords.mode()).toBe('keys');

    expect(view.editor.exec({ type: 'undo' })).toMatchObject({ ok: true });
    await view.settle();
    expect(texts(view.editor)).toEqual(['JOÃO SILVA and X']);
    expect(keywords.mode()).toBe('values');
    expect(keywords.applied().map((entry) => entry.value)).toEqual(['JOÃO SILVA', 'X']);
    expect(keywords.restoreAll()).toMatchObject({ restored: 2, skipped: 0 });
    expect(texts(view.editor)).toEqual(['{{ a }} and {{ b }}']);
  });

  test('a new document clears the values mode', async () => {
    const view = await withProbe(docx(paragraph('Dear {{ person }}')));
    const keywords = view.host.probeComponent()!.keywords;
    keywords.replaceAll({ person: 'JOÃO' });
    expect(keywords.mode()).toBe('values');

    // The same text again, so only the load can clear the record.
    view.host.bytes.set(docx(paragraph('Dear JOÃO')));
    await view.settle();
    expect(texts(view.editor)).toEqual(['Dear JOÃO']);
    expect(keywords.mode()).toBe('keys');
    expect(keywords.applied()).toEqual([]);
  });

  test('highlights mark the values in the values mode', async () => {
    const view = await withProbe(docx(paragraph('Dear {{ person }}')));
    const keywords = view.host.probeComponent()!.keywords;
    const set = vi.spyOn(view.editor, 'setHighlights');
    keywords.replaceAll({ person: 'JOÃO' });
    await view.settle();
    const ranges = set.mock.calls.at(-1)![1];
    expect(ranges).toHaveLength(1);
    const [range] = ranges;
    const text = view.editor.getParagraphText(range!.blockId)!.text;
    expect(text.slice(range!.start, range!.start + range!.length)).toBe('JOÃO');
  });

  test('selects a value by its model ranges in suggesting mode', async () => {
    const view = await open(docx(paragraph('Dear {{ person }}')), (host) => {
      host.probe.set(true);
      host.modules.set([REVIEW]);
      host.mode.set('suggesting');
      host.author.set('Ada');
    });
    const keywords = view.host.probeComponent()!.keywords;
    keywords.replaceAll({ person: 'JOÃO' });
    const [entry] = keywords.applied();
    expect(keywords.selectApplied(entry!)).toBe(true);
    const { anchor, head } = view.editor.getSelectionRange()!;
    const text = view.editor.getParagraphText(entry!.blockId)!.text;
    // The model text holds the tracked deletion first, so the value is not at `entry.start`.
    expect(text.slice(anchor.offset, head.offset)).toBe('JOÃO');
    expect(anchor.offset).not.toBe(entry!.start);
  });

  test('a paragraph inserted before an entry keeps the values mode', async () => {
    const view = await withProbe(docx(paragraph('Intro') + paragraph('Dear {{ person }}')));
    const keywords = view.host.probeComponent()!.keywords;
    keywords.replaceAll({ person: 'JOÃO' });
    const before = keywords.applied()[0]!.blockId;

    typeText(view.editor, 'X');
    view.editor.surface!.splitParagraph();
    await view.settle();
    expect(texts(view.editor)).toEqual(['X', 'Intro', 'Dear JOÃO']);
    // An inserted paragraph gets a new id; the others keep theirs.
    expect(view.editor.getParagraphs()[2]!.blockId).toBe(before);
    expect(keywords.mode()).toBe('values');
    expect(keywords.restoreAll()).toMatchObject({ restored: 1 });
    expect(texts(view.editor)).toEqual(['X', 'Intro', 'Dear {{ person }}']);
  });
});

describe('applied keyword mapping', () => {
  const entry: DocxKeywordApplied = {
    key: 'person',
    raw: '{{ person }}',
    value: 'JOÃO',
    blockId: 'p1',
    start: 5,
    paragraphText: 'Dear JOÃO, hi',
  };
  const map = (entries: readonly DocxKeywordApplied[], text: string | undefined) =>
    mapDocxKeywordsApplied(entries, () => text);

  test('shifts an entry after an edit before it', () => {
    const [{ entry: mapped, state }] = map([entry], 'Hello. Dear JOÃO, hi');
    expect(state).toBe('value');
    expect(mapped.start).toBe(12);
    expect(mapped.paragraphText).toBe('Hello. Dear JOÃO, hi');
  });

  test('keeps an entry before an edit after it', () => {
    const [{ entry: mapped, state }] = map([entry], 'Dear JOÃO, hi there');
    expect(state).toBe('value');
    expect(mapped.start).toBe(5);
  });

  test('reads an overlapped entry as changed, and a gone paragraph as changed', () => {
    const [{ entry: mapped, state }] = map([entry], 'Dear JOSÉ, hi');
    expect(state).toBe('changed');
    expect(mapped.start).toBe(5);
    expect(map([entry], undefined)[0]!.state).toBe('changed');
  });

  test('reads a restored placeholder as raw and maps its length', () => {
    const restored = { ...entry, paragraphText: 'Dear {{ person }}, hi' };
    expect(map([restored], restored.paragraphText)[0]!.state).toBe('raw');
    const [{ entry: mapped, state }] = map([restored], 'Dear {{ person }}, hi!');
    expect(state).toBe('raw');
    expect(mapped.start).toBe(5);
  });

  test('maps several entries of one paragraph through a toggle of all of them', () => {
    const text = 'JOÃO SILVA and X';
    const entries: DocxKeywordApplied[] = [
      {
        key: 'a',
        raw: '{{ a }}',
        value: 'JOÃO SILVA',
        blockId: 'p1',
        start: 0,
        paragraphText: text,
      },
      { key: 'b', raw: '{{ b }}', value: 'X', blockId: 'p1', start: 15, paragraphText: text },
    ];
    const restored = map(entries, '{{ a }} and {{ b }}');
    expect(restored.map(({ entry: e, state }) => [e.start, state])).toEqual([
      [0, 'raw'],
      [12, 'raw'],
    ]);
    const back = map(
      restored.map(({ entry: e }) => e),
      text
    );
    expect(back.map(({ entry: e, state }) => [e.start, state])).toEqual([
      [0, 'value'],
      [15, 'value'],
    ]);
  });
});

describe('keyword restore', () => {
  beforeEach(() => configureZoneless());
  afterEach(() => document.body.replaceChildren());

  test('round trip keeps the document text, in one undo step', async () => {
    const { editor } = await open(
      docx(paragraph('Dear {{ person }} of {{ city }}') + paragraph('Signed: {{ person }}'))
    );
    const before = texts(editor);
    const replaced = replaceDocxKeywords(editor, { person: 'JOÃO', city: 'RIO' });
    expect(texts(editor)).toEqual(['Dear JOÃO of RIO', 'Signed: JOÃO']);

    const outcome = restoreDocxKeywords(editor, replaced.applied);
    expect(outcome).toEqual({ restored: 3, skipped: 0, refused: [] });
    expect(texts(editor)).toEqual(before);

    expect(editor.exec({ type: 'undo' })).toMatchObject({ ok: true });
    expect(texts(editor)).toEqual(['Dear JOÃO of RIO', 'Signed: JOÃO']);
    // A second restore of the same record works from the mapped text.
    expect(restoreDocxKeywords(editor, replaced.applied).restored).toBe(3);
    expect(restoreDocxKeywords(editor, replaced.applied)).toEqual({
      restored: 0,
      skipped: 0,
      refused: [],
    });
  });

  test('toggles two values of one paragraph through restore and undo', async () => {
    const { editor } = await open(docx(paragraph('{{ a }} and {{ b }}')));
    const replaced = replaceDocxKeywords(editor, { a: 'JOÃO SILVA', b: 'X' });
    expect(restoreDocxKeywords(editor, replaced.applied).restored).toBe(2);
    expect(texts(editor)).toEqual(['{{ a }} and {{ b }}']);
    expect(editor.exec({ type: 'undo' })).toMatchObject({ ok: true });
    expect(texts(editor)).toEqual(['JOÃO SILVA and X']);
    const mapped = mapDocxKeywordsApplied(
      replaced.applied,
      (blockId) => editor.getParagraphText(blockId)?.acceptedText
    );
    expect(mapped.map(({ state }) => state)).toEqual(['value', 'value']);
    expect(restoreDocxKeywords(editor, replaced.applied)).toEqual({
      restored: 2,
      skipped: 0,
      refused: [],
    });
    expect(texts(editor)).toEqual(['{{ a }} and {{ b }}']);
  });

  test('puts back the original placeholder spelling', async () => {
    const { editor } = await open(docx(paragraph('Dear {{Person}}')));
    const replaced = replaceDocxKeywords(editor, { person: 'JOÃO' }, { caseSensitive: false });
    expect(texts(editor)).toEqual(['Dear JOÃO']);
    restoreDocxKeywords(editor, replaced.applied);
    expect(texts(editor)).toEqual(['Dear {{Person}}']);
  });

  test('restores after an edit before the value in the same paragraph', async () => {
    const { editor } = await open(docx(paragraph('Dear {{ person }}')));
    const replaced = replaceDocxKeywords(editor, { person: 'JOÃO' });
    typeText(editor, 'Hello. ');
    expect(texts(editor)).toEqual(['Hello. Dear JOÃO']);
    expect(restoreDocxKeywords(editor, replaced.applied).restored).toBe(1);
    expect(texts(editor)).toEqual(['Hello. Dear {{ person }}']);
  });

  test('leaves a changed value and reports it', async () => {
    const { editor } = await open(docx(paragraph('A {{ person }}') + paragraph('B {{ person }}')));
    const replaced = replaceDocxKeywords(editor, { person: 'JOÃO' });
    const [first] = replaced.applied;
    const edit = editor.exec({
      type: 'replaceAcceptedText',
      match: { blockId: first!.blockId, start: first!.start, length: 4, expectedText: 'JOÃO' },
      text: 'JOSÉ',
    });
    expect(edit).toMatchObject({ ok: true });

    const outcome = restoreDocxKeywords(editor, replaced.applied);
    expect(outcome).toMatchObject({ restored: 1, skipped: 1 });
    expect(outcome.refused.map((refusal) => refusal.code)).toEqual(['changed']);
    expect(texts(editor)).toEqual(['A JOSÉ', 'B {{ person }}']);
  });

  test('refuses every value in viewing mode and changes nothing', async () => {
    const { editor } = await open(docx(paragraph('{{ a }} and {{ b }}')));
    const replaced = replaceDocxKeywords(editor, { a: 'X', b: 'Y' });
    editor.exec({ type: 'setEditingMode', mode: 'viewing' });
    const outcome = restoreDocxKeywords(editor, replaced.applied);
    expect(outcome).toMatchObject({ restored: 0, skipped: 2 });
    expect(outcome.refused.every((refusal) => refusal.code === 'readOnly')).toBe(true);
    expect(texts(editor)).toEqual(['X and Y']);
  });

  test('restores in suggesting mode with tracked changes', async () => {
    const { editor } = await open(docx(paragraph('Dear {{ person }}')), (host) => {
      host.modules.set([REVIEW]);
      host.mode.set('suggesting');
      host.author.set('Ada');
    });
    const replaced = replaceDocxKeywords(editor, { person: 'JOÃO' });
    expect(restoreDocxKeywords(editor, replaced.applied).restored).toBe(1);
    expect(texts(editor)).toEqual(['Dear {{ person }}']);
    const xml = await documentXml(editor);
    expect(xml).toMatch(/<w:(ins|del) [^>]*w:author="Ada"/);
  });
});
