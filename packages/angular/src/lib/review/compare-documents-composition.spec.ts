// Task 12.1: Compare documents dialog composition and override API (docxDialogPart,
// docxDialogOutlet, preset=false, and injectCompareDocumentsDialog).

import { ChangeDetectionStrategy, Component, input, viewChild } from '@angular/core';
import { TestBed, type ComponentFixture } from '@angular/core/testing';
import type {
  CompareDocumentsDialogSession,
  CompareDocumentsEngine,
  DocxEditorInstance,
  EditorModule,
} from '@docx-editor.dev/core/editor';
import { afterEach, beforeEach, describe, expect, test } from 'vitest';
import { docx, paragraph } from '../../testing/docx';
import { configureZoneless, engineOf, settle } from '../../testing/harness';
import { DocxEditorContentComponent } from '../content.component';
import {
  DocxDialogApplyDirective,
  DocxDialogCancelDirective,
  DocxDialogOutletDirective,
  DocxDialogPartDirective,
} from '../dialog/dialog-parts';
import type { DocxEditorPopups } from '../popups/popup-config';
import { DocxEditorRootDirective } from '../root.directive';
import { DocxEditorViewportComponent } from '../viewport.component';
import {
  DocxEditorCompareDocumentsDialogComponent,
  injectCompareDocumentsDialog,
} from './compare-documents-dialog.component';

let compareEngine: CompareDocumentsEngine;

function reviewModule(): EditorModule {
  return {
    id: 'review',
    review: {
      displayModes: ['all-markup', 'proposed', 'original'],
      collectReviewItems: () => [],
      revisionItemsOfParagraph: () => [],
      compareDocuments: (original, revised, options) => compareEngine(original, revised, options),
      createCompareDocumentsDialog: () => ({ open() {}, destroy() {} }),
    },
  };
}

@Component({
  selector: 'spec-compare-part-overrides',
  imports: [
    DocxEditorCompareDocumentsDialogComponent,
    DocxDialogPartDirective,
    DocxDialogApplyDirective,
    DocxDialogCancelDirective,
  ],
  changeDetection: ChangeDetectionStrategy.OnPush,
  template: `<docx-editor-compare-documents-dialog [session]="session()">
    <ng-template docxDialogPart="title" className="host-title">Diff files</ng-template>
    <ng-template docxDialogPart="field:detectFormatChanges" hidden />
    <ng-template docxDialogPart="notice" className="host-notice" keepContent />
    <ng-template docxDialogPart="apply" asChild>
      <button docxDialogApply class="host-apply" data-testid="custom-apply">Run diff</button>
    </ng-template>
    <ng-template docxDialogPart="cancel" asChild>
      <button docxDialogCancel class="host-cancel" data-testid="custom-cancel">Dismiss</button>
    </ng-template>
  </docx-editor-compare-documents-dialog>`,
})
class PartOverridesDialogComponent {
  readonly session = input<CompareDocumentsDialogSession | null>(null);
}

@Component({
  selector: 'spec-compare-custom-controls',
  imports: [DocxDialogApplyDirective, DocxDialogCancelDirective],
  changeDetection: ChangeDetectionStrategy.OnPush,
  template: `
    <div data-testid="state-probe">
      {{ dialog.values().authorName }}|{{ dialog.busy() }}|{{ dialog.cancelable() }}|{{
        dialog.originalHasTrackedChanges()
      }}
    </div>
    <button type="button" data-testid="strip-dates" (click)="stripDates()">Strip dates</button>
    <button docxDialogCancel data-testid="layout-cancel">Close</button>
    <button docxDialogApply data-testid="layout-apply">Go</button>
  `,
})
class CustomCompareControlsComponent {
  readonly dialog = injectCompareDocumentsDialog();
  stripDates(): void {
    this.dialog.setValue('removeDateAndTime', true);
  }
}

@Component({
  selector: 'spec-compare-custom-layout',
  imports: [
    DocxEditorCompareDocumentsDialogComponent,
    DocxDialogOutletDirective,
    CustomCompareControlsComponent,
  ],
  changeDetection: ChangeDetectionStrategy.OnPush,
  template: `<docx-editor-compare-documents-dialog [session]="session()" [preset]="false">
    <ng-container docxDialogOutlet="field:revised" />
    <ng-container docxDialogOutlet="notice" />
    <spec-compare-custom-controls />
  </docx-editor-compare-documents-dialog>`,
})
class CustomLayoutDialogComponent {
  readonly session = input<CompareDocumentsDialogSession | null>(null);
}

@Component({
  selector: 'spec-compare-composition-host',
  imports: [DocxEditorRootDirective, DocxEditorViewportComponent, DocxEditorContentComponent],
  changeDetection: ChangeDetectionStrategy.OnPush,
  template: `<ng-container
    docxEditorRoot
    [document]="bytes"
    [modules]="modules"
    [author]="'Reviewer'"
    [popups]="popups"
  >
    <docx-editor-viewport><docx-editor-content /></docx-editor-viewport>
  </ng-container>`,
})
class CompareCompositionHost {
  readonly bytes = docx(paragraph('Original text'));
  readonly modules = [reviewModule()];
  popups: DocxEditorPopups = { compareDocuments: PartOverridesDialogComponent };
  readonly root = viewChild.required(DocxEditorRootDirective);
  editor(): DocxEditorInstance {
    return engineOf(this.root().context.editor());
  }
}

let fixture: ComponentFixture<CompareCompositionHost> | undefined;

async function openCustom(
  popup: typeof PartOverridesDialogComponent | typeof CustomLayoutDialogComponent
) {
  const view = TestBed.createComponent(CompareCompositionHost);
  fixture = view;
  view.componentInstance.popups = { compareDocuments: popup };
  document.body.append(view.nativeElement as HTMLElement);
  await settle(view, 4);
  const editor = view.componentInstance.editor();
  expect(editor.exec({ type: 'openCompareDocumentsDialog' }).ok).toBe(true);
  await settle(view, 3);
  const dialog = document.querySelector<HTMLElement>('[data-docx-dialog="compareDocuments"]')!;
  return { view, editor, dialog };
}

function chooseFile(dialog: HTMLElement, bytes: Uint8Array): void {
  const input = dialog.querySelector<HTMLInputElement>('[data-docx-field="revised"] input')!;
  const file = { name: 'revised.docx', arrayBuffer: async () => bytes.slice().buffer };
  Object.defineProperty(input, 'files', { configurable: true, value: [file] });
  input.dispatchEvent(new Event('change'));
}

describe('docx-editor-compare-documents-dialog composition', () => {
  beforeEach(() => {
    configureZoneless();
    compareEngine = () => ({ ok: false, code: 'invalidRevised', message: 'not set' });
  });
  afterEach(() => {
    fixture?.destroy();
    fixture = undefined;
    document.body.replaceChildren();
    TestBed.resetTestingModule();
  });

  test('docxDialogPart replaces, restyles, hides, and wires asChild controls', async () => {
    const { view, dialog } = await openCustom(PartOverridesDialogComponent);
    expect(dialog.querySelector('[data-docx-part="title"]')?.textContent?.trim()).toBe(
      'Diff files'
    );
    expect(dialog.querySelector('[data-docx-part="title"]')?.classList.contains('host-title')).toBe(
      true
    );
    expect(dialog.querySelector('[data-docx-field="detectFormatChanges"]')).toBeNull();

    const apply = dialog.querySelector<HTMLButtonElement>('[data-testid="custom-apply"]')!;
    const cancel = dialog.querySelector<HTMLButtonElement>('[data-testid="custom-cancel"]')!;
    expect(apply.disabled).toBe(true);
    expect(apply.getAttribute('data-docx-part')).toBe('apply');
    expect(cancel.getAttribute('data-docx-part')).toBe('cancel');

    compareEngine = (original) => ({
      ok: true,
      package: original,
      revisionCount: 0,
      changed: false,
    });
    chooseFile(dialog, docx(paragraph('Original text')));
    await settle(view, 2);
    expect(apply.disabled).toBe(false);
    apply.click();
    await settle(view, 6);

    const notice = dialog.querySelector('[data-docx-part="notice"]')!;
    expect(notice.classList.contains('host-notice')).toBe(true);
    expect(notice.textContent?.trim()).toBe('The documents have no differences.');

    cancel.click();
    await settle(view, 2);
    expect(document.querySelector('[data-docx-dialog="compareDocuments"]')).toBeNull();
  });

  test('preset=false renders a custom layout with docxDialogOutlet and injectCompareDocumentsDialog', async () => {
    const calls: Array<{ removeDateAndTime?: boolean; authorName?: string }> = [];
    const { view, dialog } = await openCustom(CustomLayoutDialogComponent);
    // Without the preset description, aria-describedby points nowhere and is omitted.
    expect(dialog.getAttribute('aria-describedby')).toBeNull();
    expect(dialog.querySelector('[data-docx-part="header"]')).toBeNull();
    expect(dialog.querySelector('[data-docx-field="authorName"]')).toBeNull();
    expect(dialog.querySelector('[data-docx-field="revised"]')).not.toBeNull();
    expect(dialog.querySelector('[data-testid="state-probe"]')?.textContent?.trim()).toBe(
      'Reviewer|false|false|false'
    );

    const { readOoxmlPackage } = await import('@docx-editor.dev/core/store');
    compareEngine = (_original, revised, options) => {
      calls.push({
        removeDateAndTime: options?.removeDateAndTime,
        authorName: options?.authorName,
      });
      const read = readOoxmlPackage(revised);
      if (!read.ok) return { ok: false, code: 'invalidRevised', message: 'unreadable' };
      return { ok: true, package: read.package, revisionCount: 1, changed: true };
    };

    dialog.querySelector<HTMLButtonElement>('[data-testid="strip-dates"]')!.click();
    chooseFile(dialog, docx(paragraph('Revised text')));
    await settle(view, 2);
    const apply = dialog.querySelector<HTMLButtonElement>('[data-testid="layout-apply"]')!;
    expect(apply.disabled).toBe(false);
    apply.click();
    await settle(view, 6);

    expect(calls).toEqual([{ removeDateAndTime: true, authorName: 'Reviewer' }]);
    expect(document.querySelector('[data-docx-dialog="compareDocuments"]')).toBeNull();
  });
});
