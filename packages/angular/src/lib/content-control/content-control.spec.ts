// Task 9.3: the content control compound. The inspector opens from its toolbar button, shows
// the control at the caret, closes on Escape, and removes the control.
import { ChangeDetectionStrategy, Component, viewChild } from '@angular/core';
import type { DocxEditorInstance } from '@docx-editor.dev/core/editor';
import { afterEach, beforeEach, describe, expect, test } from 'vitest';
import { docx } from '../../testing/docx';
import { configureZoneless, engineOf, render, settle } from '../../testing/harness';
import { DocxEditorContentComponent } from '../content.component';
import { DocxEditorRootDirective } from '../root.directive';
import { DocxEditorViewportComponent } from '../viewport.component';
import { DocxEditorContentControlComponent } from './content-control.component';
import { DocxToolbarContentControlInspectorComponent } from './toolbar-content-control-inspector.component';

const CONTROL = docx(
  '<w:sdt><w:sdtPr><w:alias w:val="Name"/><w:tag w:val="name"/><w:id w:val="7"/></w:sdtPr>' +
    '<w:sdtContent><w:p><w:r><w:t>Ada Lovelace</w:t></w:r></w:p></w:sdtContent></w:sdt>' +
    '<w:p><w:r><w:t>After</w:t></w:r></w:p>'
);

@Component({
  selector: 'spec-cc-inspector-host',
  imports: [
    DocxEditorRootDirective,
    DocxEditorViewportComponent,
    DocxEditorContentComponent,
    DocxEditorContentControlComponent,
    DocxToolbarContentControlInspectorComponent,
  ],
  changeDetection: ChangeDetectionStrategy.OnPush,
  template: `<ng-container docxEditorRoot [document]="bytes">
    <button docxToolbarContentControlInspector></button>
    <docx-editor-viewport>
      <docx-editor-content />
      <docx-editor-content-control />
    </docx-editor-viewport>
  </ng-container>`,
})
class InspectorHost {
  readonly bytes = CONTROL;
  readonly root = viewChild.required(DocxEditorRootDirective);
  editor(): DocxEditorInstance {
    return engineOf(this.root().context.editor());
  }
}

/** Put the caret inside paragraph `index`. */
function caretIn(editor: DocxEditorInstance, index: number): void {
  const surface = editor.surface!;
  const paragraphId = surface.session.paragraphIds()[index]!;
  surface.setSelection({ anchor: { paragraphId, offset: 2 }, head: { paragraphId, offset: 2 } });
}

describe('<docx-editor-content-control>', () => {
  beforeEach(() => configureZoneless());
  afterEach(() => document.body.replaceChildren());

  test('the toolbar button opens the inspector on the control at the caret', async () => {
    const fixture = await render(InspectorHost);
    const container = fixture.nativeElement as HTMLElement;
    document.body.append(container);
    const editor = fixture.componentInstance.editor();
    const button = container.querySelector<HTMLButtonElement>(
      '[data-slot="contentControl.inspector"]'
    )!;
    caretIn(editor, 1);
    await settle(fixture);
    expect(button.disabled).toBe(true);

    caretIn(editor, 0);
    await settle(fixture);
    expect(button.disabled).toBe(false);
    expect(container.querySelector('[data-testid="content-control-inspector"]')).toBeNull();
    button.click();
    await settle(fixture);
    const panel = container.querySelector<HTMLElement>(
      '[data-testid="content-control-inspector"]'
    )!;
    expect(panel.getAttribute('role')).toBe('dialog');
    expect(button.getAttribute('aria-pressed')).toBe('true');
    expect(
      panel.querySelector('[data-testid="content-control-inspector-alias"]')?.textContent
    ).toContain('Name');
    expect(
      panel.querySelector('[data-testid="content-control-inspector-tag"]')?.textContent
    ).toContain('name');

    document.dispatchEvent(new KeyboardEvent('keydown', { key: 'Escape', bubbles: true }));
    await settle(fixture);
    expect(container.querySelector('[data-testid="content-control-inspector"]')).toBeNull();
  });

  test('Remove unwraps the control, keeps its text, and closes the inspector', async () => {
    const fixture = await render(InspectorHost);
    const container = fixture.nativeElement as HTMLElement;
    document.body.append(container);
    const editor = fixture.componentInstance.editor();
    caretIn(editor, 0);
    await settle(fixture);
    container.querySelector<HTMLButtonElement>('[data-slot="contentControl.inspector"]')!.click();
    await settle(fixture);
    const remove = container.querySelector<HTMLButtonElement>(
      '[data-testid="content-control-inspector-remove"]'
    )!;
    expect(remove.disabled).toBe(false);
    remove.click();
    await settle(fixture);
    expect(editor.query({ type: 'contentControls' })).toHaveLength(0);
    expect(editor.surface!.session.bodyText()).toContain('Ada Lovelace');
    expect(container.querySelector('[data-testid="content-control-inspector"]')).toBeNull();
  });
});
