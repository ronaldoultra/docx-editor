// Tasks 7.1 and 7.2: the claims of packages/vue/test/navigation-heading-page-break.test.ts. A
// heading click in the navigation pane or in the document outline goes to the heading text.
//
// A heading that starts with a page break lays the break out at the bottom of the previous page.
// Offset 0 is that break, so a caret there is on the wrong page, and typing goes in front of the
// break. The click puts the caret at the start of the text.
import { ChangeDetectionStrategy, Component, Directive, viewChild } from '@angular/core';
import type { DocxEditorInstance } from '@docx-editor.dev/core/editor';
import { beforeEach, describe, expect, test } from 'vitest';
import { paragraphStyle, run, stylesDocx } from '../../testing/docx';
import { configureZoneless, engineOf, render, settle } from '../../testing/harness';
import { DocxEditorContentComponent } from '../content.component';
import { DocxEditorRootDirective } from '../root.directive';
import { DocxEditorViewportComponent } from '../viewport.component';
import { DocxEditorDocumentOutlineComponent } from './document-outline.component';
import { DocxEditorNavigationComponent } from './navigation.component';

const heading = (runs: string) => `<w:p><w:pPr><w:pStyle w:val="Heading1"/></w:pPr>${runs}</w:p>`;

const SOURCE = stylesDocx(
  paragraphStyle('Normal', 'Normal', ' w:default="1"') +
    '<w:style w:type="paragraph" w:styleId="Heading1"><w:name w:val="heading 1"/>' +
    '<w:pPr><w:outlineLvl w:val="0"/></w:pPr></w:style>',
  heading(run('First heading')) +
    heading('<w:r><w:br w:type="page"/></w:r>' + run('Second heading'))
);

@Directive()
abstract class HeadingBreakHost {
  readonly bytes = SOURCE;
  readonly root = viewChild.required(DocxEditorRootDirective);

  editor(): DocxEditorInstance {
    return engineOf(this.root().context.editor());
  }
}

@Component({
  selector: 'docx-spec-heading-break-host',
  imports: [
    DocxEditorRootDirective,
    DocxEditorViewportComponent,
    DocxEditorContentComponent,
    DocxEditorNavigationComponent,
  ],
  changeDetection: ChangeDetectionStrategy.OnPush,
  template: `<ng-container docxEditorRoot [document]="bytes">
    <docx-editor-viewport>
      <docx-editor-content />
      <docx-editor-navigation [defaultOpen]="true" />
    </docx-editor-viewport>
  </ng-container>`,
})
class HeadingBreakHostComponent extends HeadingBreakHost {}

@Component({
  selector: 'docx-spec-heading-break-outline-host',
  imports: [
    DocxEditorRootDirective,
    DocxEditorViewportComponent,
    DocxEditorContentComponent,
    DocxEditorDocumentOutlineComponent,
  ],
  changeDetection: ChangeDetectionStrategy.OnPush,
  template: `<ng-container docxEditorRoot [document]="bytes">
    <docx-editor-viewport>
      <docx-editor-content />
      <docx-editor-document-outline />
    </docx-editor-viewport>
  </ng-container>`,
})
class HeadingBreakOutlineHostComponent extends HeadingBreakHost {}

beforeEach(() => {
  configureZoneless();
  // jsdom has no `scrollTo`. A heading pick scrolls the pages.
  Element.prototype.scrollTo ??= () => {};
});

describe('heading click past a leading page break', () => {
  for (const [name, host, selector] of [
    ['navigation', HeadingBreakHostComponent, 'button.docx-nav__heading'],
    ['outline', HeadingBreakOutlineHostComponent, 'button.docx-outline-heading-btn'],
  ] as const) {
    test(`the ${name} puts the caret at the heading text`, async () => {
      const fixture = await render<HeadingBreakHost>(host);
      const root: HTMLElement = fixture.nativeElement;
      document.body.append(root);
      await settle(fixture);
      const click = async (title: string) => {
        const button = [...root.querySelectorAll<HTMLElement>(selector)].find(
          (element) => element.textContent?.trim() === title
        );
        expect(button).toBeDefined();
        button!.click();
        await settle(fixture);
      };
      try {
        await click('Second heading');
        const surface = fixture.componentInstance.editor().surface!;
        const second = surface.session.paragraphIds().at(-1)!;
        // Offset 0 is the break at the bottom of page 1. Offset 1 starts the text on page 2.
        expect(surface.state().selection.head).toEqual({ paragraphId: second, offset: 1 });
        expect(surface.state().selection.anchor).toEqual({ paragraphId: second, offset: 1 });

        // A heading without a break keeps its start.
        await click('First heading');
        const first = surface.session.paragraphIds()[0]!;
        expect(surface.state().selection.head).toEqual({ paragraphId: first, offset: 0 });
      } finally {
        root.remove();
      }
    });
  }
});
