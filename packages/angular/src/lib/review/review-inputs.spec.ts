// The `revisionMarkup` and `reviewDisplayMode` inputs of the packaged `<docx-editor>`: the
// Vue `revisionMarkup` and `reviewDisplayMode` props of `DocxEditor`.

import { ChangeDetectionStrategy, Component, signal, viewChild } from '@angular/core';
import { TestBed } from '@angular/core/testing';
import type {
  DocxEditorInstance,
  EditorModule,
  ResolvedRevisionMarkup,
  ReviewDisplayMode,
  RevisionMarkupOptions,
} from '@docx-editor.dev/core/editor';
import { afterEach, beforeEach, describe, expect, test, vi } from 'vitest';
import { docx, paragraph } from '../../testing/docx';
import { configureZoneless, engineOf, settle } from '../../testing/harness';
import { DocxEditorComponent } from '../docx-editor.component';

const REVIEW_MODULE: EditorModule = {
  id: 'review',
  review: {
    displayModes: ['all-markup', 'proposed', 'original'],
    collectReviewItems: () => [],
    revisionItemsOfParagraph: () => [],
  },
};

@Component({
  selector: 'spec-packaged-review-inputs-host',
  imports: [DocxEditorComponent],
  changeDetection: ChangeDetectionStrategy.OnPush,
  template: `<docx-editor
    [document]="bytes"
    [modules]="modules"
    [revisionMarkup]="settings()"
    [reviewDisplayMode]="display()"
    (revisionMarkupChange)="changes.push($event)"
  />`,
})
class PackagedHost {
  readonly bytes = docx(paragraph('Markup'));
  readonly modules = [REVIEW_MODULE];
  readonly settings = signal<RevisionMarkupOptions | undefined>(undefined);
  readonly display = signal<ReviewDisplayMode | undefined>(undefined);
  readonly changes: ResolvedRevisionMarkup[] = [];
  readonly packaged = viewChild.required(DocxEditorComponent);
  editor(): DocxEditorInstance {
    return engineOf(this.packaged().getEditor());
  }
}

async function mount(setup: (host: PackagedHost) => void = () => {}) {
  const fixture = TestBed.createComponent(PackagedHost);
  setup(fixture.componentInstance);
  document.body.append(fixture.nativeElement as HTMLElement);
  await settle(fixture);
  return { fixture, host: fixture.componentInstance };
}

describe('<docx-editor> review inputs', () => {
  beforeEach(() => configureZoneless());
  afterEach(() => document.body.replaceChildren());

  test('revisionMarkup applies at creation and after a change, with the same engine', async () => {
    const { fixture, host } = await mount((h) => h.settings.set({ insertions: { mark: 'bold' } }));
    const engine = host.editor();
    expect(engine.snapshot().revisionMarkup.insertions.mark).toBe('bold');
    expect(engine.snapshot().revisionMarkup.deletions.mark).toBe('strikethrough');

    host.settings.set({ insertions: { mark: 'doubleUnderline' } });
    await settle(fixture);
    expect(host.editor()).toBe(engine);
    expect(engine.snapshot().revisionMarkup.insertions.mark).toBe('doubleUnderline');
    // The input does not emit its own settings.
    expect(host.changes).toEqual([]);
  });

  test('a change from the engine emits revisionMarkupChange, and the input applies again', async () => {
    const { fixture, host } = await mount((h) => h.settings.set({ insertions: { mark: 'bold' } }));
    host.editor().setRevisionMarkup({ insertions: { mark: 'italic' } });
    await settle(fixture);
    expect(host.changes.at(-1)?.insertions.mark).toBe('italic');
    // The host did not keep the change, so the controlled value comes back.
    expect(host.editor().snapshot().revisionMarkup.insertions.mark).toBe('bold');
  });

  test('without revisionMarkup, the engine keeps the settings that it gets', async () => {
    const { fixture, host } = await mount();
    host.editor().setRevisionMarkup({ insertions: { mark: 'italic' } });
    await settle(fixture);
    expect(host.changes.at(-1)?.insertions.mark).toBe('italic');
    expect(host.editor().snapshot().revisionMarkup.insertions.mark).toBe('italic');
  });

  test('reviewDisplayMode sets the first display', async () => {
    const { host } = await mount((h) => h.display.set('original'));
    expect(host.editor().snapshot().reviewDisplayMode).toBe('original');
  });

  test('without reviewDisplayMode, a review module shows all markup', async () => {
    const { host } = await mount();
    expect(host.editor().snapshot().reviewDisplayMode).toBe('all-markup');
  });

  test('a later reviewDisplayMode change is ignored, and warns once', async () => {
    const warn = vi.spyOn(console, 'warn').mockImplementation(() => {});
    try {
      const { fixture, host } = await mount((h) => h.display.set('proposed'));
      const engine = host.editor();
      host.display.set('original');
      await settle(fixture);
      host.display.set('all-markup');
      await settle(fixture);
      expect(host.editor()).toBe(engine);
      expect(engine.snapshot().reviewDisplayMode).toBe('proposed');
      const warnings = warn.mock.calls
        .map((call) => String(call[0]))
        .filter((message) => message.includes('reviewDisplayMode'));
      expect(warnings).toHaveLength(1);
    } finally {
      warn.mockRestore();
    }
  });
});
