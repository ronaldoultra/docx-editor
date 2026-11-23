// Task 7.2: the claim of packages/vue/test/highlights-background-layout.test.ts.
// `injectHighlights` counts its ranges again as a large document lays out in the background: a
// range in a paragraph that layout has not reached counts as unavailable until it does.
import { ChangeDetectionStrategy, Component, effect, type Signal } from '@angular/core';
import { acceptedTextRanges } from '@docx-editor.dev/core/editor';
import type { HighlightResult } from '@docx-editor.dev/core/contracts/editor';
import { strToU8, zipSync } from 'fflate';
import { beforeEach, expect, test } from 'vitest';
import { configureZoneless } from '../../testing/harness';
import { TestBed } from '@angular/core/testing';
import { DocxEditorContentComponent } from '../content.component';
import { DocxEditorRootDirective } from '../root.directive';
import { DocxEditorViewportComponent } from '../viewport.component';
import { injectHighlights, type HighlightsState } from './highlights';

const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const CT = 'http://schemas.openxmlformats.org/package/2006/content-types';
const REL = 'http://schemas.openxmlformats.org/package/2006/relationships';
const OD = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument';

/** Many plain paragraphs, past the open-yield threshold through a filler part. */
function largeDocx(): Uint8Array {
  const lines: string[] = [];
  for (let line = 1, total = 0; total < 700 * 1024; line += 1) {
    const text = `<l>filler line ${line} carrying a little ordinary sentence text.</l>`;
    lines.push(text);
    total += text.length;
  }
  const body = Array.from(
    { length: 1200 },
    (_, index) => `<w:p><w:r><w:t>Paragraph ${index} has one teh typo.</w:t></w:r></w:p>`
  ).join('');
  return zipSync({
    '[Content_Types].xml': strToU8(
      `<Types xmlns="${CT}"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>` +
        '<Default Extension="xml" ContentType="application/xml"/>' +
        '<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>'
    ),
    '_rels/.rels': strToU8(
      `<Relationships xmlns="${REL}"><Relationship Id="rId1" Type="${OD}" Target="word/document.xml"/></Relationships>`
    ),
    'word/document.xml': strToU8(
      `<w:document xmlns:w="${W}"><w:body>${body}<w:sectPr/></w:body></w:document>`
    ),
    'customXml/item1.xml': strToU8(`<filler>${lines.join('')}</filler>`),
  });
}

const heard: HighlightResult[] = [];
let result: Signal<HighlightsState> | null = null;

@Component({ selector: 'docx-spec-background-marks', template: '' })
class MarksComponent {
  constructor() {
    const marks = injectHighlights('spelling', (editor) =>
      editor.getParagraphs().flatMap((paragraph) => {
        const at = paragraph.acceptedText.indexOf('teh');
        return at < 0 ? [] : acceptedTextRanges(paragraph, at, at + 3);
      })
    );
    result = marks;
    effect(() => {
      const { applied, unavailable } = marks();
      heard.push({ applied, unavailable });
    });
  }
}

@Component({
  selector: 'docx-spec-background-host',
  imports: [
    DocxEditorRootDirective,
    DocxEditorViewportComponent,
    DocxEditorContentComponent,
    MarksComponent,
  ],
  changeDetection: ChangeDetectionStrategy.OnPush,
  template: `<ng-container docxEditorRoot [document]="bytes">
    <docx-editor-viewport><docx-editor-content /></docx-editor-viewport>
    <docx-spec-background-marks />
  </ng-container>`,
})
class BackgroundHostComponent {
  readonly bytes = largeDocx();
}

async function until(condition: () => boolean): Promise<void> {
  const started = Date.now();
  while (!condition()) {
    if (Date.now() - started > 50_000) throw new Error('timed out');
    await new Promise((resolve) => setTimeout(resolve, 10));
  }
}

beforeEach(() => {
  configureZoneless();
});

test('injectHighlights counts its ranges again as background layout adds pages', async () => {
  heard.length = 0;
  result = null;
  const fixture = TestBed.createComponent(BackgroundHostComponent);
  const root: HTMLElement = fixture.nativeElement;
  document.body.append(root);
  try {
    fixture.autoDetectChanges();
    await until(() => result !== null && result().applied === 1200);
    await fixture.whenStable();
    expect(result!()).toMatchObject({ applied: 1200, unavailable: 0 });
    expect(heard.some((entry) => entry.unavailable > 0)).toBe(true);
  } finally {
    fixture.destroy();
    root.remove();
  }
}, 60_000);
