import {
  Directive,
  NgZone,
  effect,
  inject,
  input,
  output,
  untracked,
  type InputSignal,
  type OutputEmitterRef,
} from '@angular/core';
import type { ResolvedRevisionMarkup, RevisionMarkupOptions } from '@docx-editor.dev/core/editor';
import { injectDocxEditor } from '../context';

/**
 * Declare some revision markup settings, and leave the other settings to the viewer. Put it
 * inside `<docx-editor>` or inside a `docxEditorRoot`. Each input that has a value applies to
 * the engine when it changes. The settings that the declaration omits stay uncontrolled, so the
 * Track changes options dialog changes them freely. The declaration renders nothing.
 *
 * @example
 * ```html
 * <docx-editor [document]="bytes">
 *   <docx-editor-revision-markup [movedTo]="{ mark: 'bold' }" />
 * </docx-editor>
 * ```
 *
 * @public
 */
@Directive({
  selector: 'docx-editor-revision-markup',
  host: { hidden: '' },
})
export class DocxEditorRevisionMarkupDirective {
  /** The look of inserted text. */
  readonly insertions: InputSignal<RevisionMarkupOptions['insertions']> =
    input<RevisionMarkupOptions['insertions']>();
  /** The look of deleted text. */
  readonly deletions: InputSignal<RevisionMarkupOptions['deletions']> =
    input<RevisionMarkupOptions['deletions']>();
  /** The look of the source of a move. */
  readonly movedFrom: InputSignal<RevisionMarkupOptions['movedFrom']> =
    input<RevisionMarkupOptions['movedFrom']>();
  /** The look of the destination of a move. */
  readonly movedTo: InputSignal<RevisionMarkupOptions['movedTo']> =
    input<RevisionMarkupOptions['movedTo']>();
  /** The look of formatted text. */
  readonly formatting: InputSignal<RevisionMarkupOptions['formatting']> =
    input<RevisionMarkupOptions['formatting']>();
  /** The change bars beside changed lines. */
  readonly changedLines: InputSignal<RevisionMarkupOptions['changedLines']> =
    input<RevisionMarkupOptions['changedLines']>();
  /** The colors of inserted, deleted, merged, and split table cells. */
  readonly cells: InputSignal<RevisionMarkupOptions['cells']> =
    input<RevisionMarkupOptions['cells']>();
  /** Show moves as moves. With `false`, moves show as insertions and deletions. */
  readonly trackMoves: InputSignal<RevisionMarkupOptions['trackMoves']> = input<
    boolean | undefined
  >(undefined);
  /** Record new format changes. With `false`, only text edits are tracked. */
  readonly trackFormatting: InputSignal<RevisionMarkupOptions['trackFormatting']> = input<
    boolean | undefined
  >(undefined);

  /** Emits the resolved settings after each change of the engine's revision markup. */
  readonly revisionMarkupChange: OutputEmitterRef<ResolvedRevisionMarkup> =
    output<ResolvedRevisionMarkup>();

  constructor() {
    const editor = injectDocxEditor();
    const zone = inject(NgZone);
    effect((onCleanup) => {
      const instance = editor();
      if (!instance) return;
      const off = instance.on('revisionMarkupChange', (settings) =>
        zone.run(() => this.revisionMarkupChange.emit(settings))
      );
      onCleanup(off);
    });
    effect(() => {
      const instance = editor();
      const options = this.options();
      if (instance)
        untracked(() => zone.runOutsideAngular(() => instance.setRevisionMarkup(options)));
    });
  }

  /** The inputs that have a value. */
  private options(): RevisionMarkupOptions {
    const entries: Array<[keyof RevisionMarkupOptions, unknown]> = [
      ['insertions', this.insertions()],
      ['deletions', this.deletions()],
      ['movedFrom', this.movedFrom()],
      ['movedTo', this.movedTo()],
      ['formatting', this.formatting()],
      ['changedLines', this.changedLines()],
      ['cells', this.cells()],
      ['trackMoves', this.trackMoves()],
      ['trackFormatting', this.trackFormatting()],
    ];
    return Object.fromEntries(
      entries.filter(([, value]) => value !== undefined)
    ) as RevisionMarkupOptions;
  }
}
