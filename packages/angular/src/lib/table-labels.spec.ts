// The accessible names of the table furniture: the `tableInteractionLabel` prop of the Vue
// `DocxEditorRoot`, and the packaged Vue `DocxEditor`, which gives the furniture its translated
// labels.
import { ChangeDetectionStrategy, Component, signal, viewChild } from '@angular/core';
import { TestBed } from '@angular/core/testing';
import type { TableInteractionLabelKey } from '@docx-editor.dev/core/contracts/editor';
import type { DocxEditorInstance } from '@docx-editor.dev/core/editor';
import { en, ptBR, type Translations } from '@docx-editor.dev/core/i18n';
import { afterEach, beforeEach, describe, expect, test } from 'vitest';
import { docx, paragraph } from '../testing/docx';
import { configureZoneless, engineOf, render, settle } from '../testing/harness';
import { DocxEditorContentComponent } from './content.component';
import { DocxEditorComponent } from './docx-editor.component';
import { DocxEditorRootDirective, type DocxEditorTranslate } from './root.directive';
import { DocxEditorViewportComponent } from './viewport.component';

const SOURCE = docx(
  paragraph('before') +
    '<w:tbl><w:tblGrid><w:gridCol w:w="3600"/></w:tblGrid>' +
    `<w:tr><w:tc>${paragraph('inside table')}</w:tc></w:tr></w:tbl>`
);

type Label = (key: TableInteractionLabelKey) => string;

@Component({
  selector: 'spec-table-labels-root-host',
  imports: [DocxEditorRootDirective, DocxEditorViewportComponent, DocxEditorContentComponent],
  changeDetection: ChangeDetectionStrategy.OnPush,
  template: `<ng-container
    docxEditorRoot
    [document]="bytes"
    [translate]="translate()"
    [tableInteractionLabel]="label()"
  >
    <docx-editor-viewport><docx-editor-content /></docx-editor-viewport>
  </ng-container>`,
})
class RootHost {
  readonly bytes = SOURCE;
  readonly translate = signal<DocxEditorTranslate | undefined>(undefined);
  readonly label = signal<Label | undefined>(undefined);
  readonly root = viewChild.required(DocxEditorRootDirective);
  editor(): DocxEditorInstance {
    return engineOf(this.root().context.editor());
  }
}

@Component({
  selector: 'spec-table-labels-packaged-host',
  imports: [DocxEditorComponent],
  changeDetection: ChangeDetectionStrategy.OnPush,
  template: `<docx-editor [document]="bytes" [i18n]="i18n()" />`,
})
class PackagedHost {
  readonly bytes = SOURCE;
  readonly i18n = signal<Translations | undefined>(undefined);
  readonly packaged = viewChild.required(DocxEditorComponent);
  editor(): DocxEditorInstance {
    return engineOf(this.packaged().getEditor());
  }
}

/** Put the caret in the table cell, so the table select handle shows. */
function caretInTable(editor: DocxEditorInstance): void {
  const paragraphId = editor.surface!.session.paragraphIds()[1]!;
  const at = { paragraphId, offset: 0 };
  editor.surface!.setSelection({ anchor: at, head: at });
}

const handleLabel = (root: HTMLElement) =>
  root.querySelector('.docx-table-select-handle')?.getAttribute('aria-label') ?? null;

const roots: HTMLElement[] = [];

beforeEach(() => configureZoneless());
afterEach(() => {
  for (const root of roots.splice(0)) root.remove();
});

describe('table furniture labels', () => {
  test('the packaged editor names the furniture in its catalog, and follows a new one', async () => {
    const fixture = TestBed.createComponent(PackagedHost);
    fixture.componentInstance.i18n.set(ptBR);
    const root: HTMLElement = fixture.nativeElement;
    document.body.append(root);
    roots.push(root);
    await settle(fixture);
    caretInTable(fixture.componentInstance.editor());
    await settle(fixture);
    expect(handleLabel(root)).toBe(ptBR.table!.selectTable);

    fixture.componentInstance.i18n.set(en);
    await settle(fixture);
    expect(handleLabel(root)).toBe(en.table.selectTable);
  });

  test('a root without the input takes the labels from its translate input', async () => {
    const fixture = await render(RootHost);
    const root: HTMLElement = fixture.nativeElement;
    document.body.append(root);
    roots.push(root);
    fixture.componentInstance.translate.set((key) => `T:${key}`);
    await settle(fixture);
    caretInTable(fixture.componentInstance.editor());
    await settle(fixture);
    expect(handleLabel(root)).toBe('T:table.selectTable');
  });

  test('the input wins over translate, and a new value applies to the same engine', async () => {
    const fixture = await render(RootHost);
    const root: HTMLElement = fixture.nativeElement;
    document.body.append(root);
    roots.push(root);
    const host = fixture.componentInstance;
    host.translate.set((key) => `T:${key}`);
    host.label.set((key) => `A:${key}`);
    await settle(fixture);
    const editor = host.editor();
    caretInTable(editor);
    await settle(fixture);
    expect(handleLabel(root)).toBe('A:table.selectTable');

    host.label.set((key) => `B:${key}`);
    await settle(fixture);
    expect(handleLabel(root)).toBe('B:table.selectTable');
    expect(host.editor()).toBe(editor);
  });
});
