import { ChangeDetectionStrategy, Component, signal } from '@angular/core';
import { TestBed } from '@angular/core/testing';
import { blankDocumentBytes } from '@docx-editor.dev/core/editor';
import { configureZoneless, settle } from '../testing/harness';
import { injectDocxEditor } from './context';
import { DocxEditorComponent } from './docx-editor.component';
import { DocxEditorI18nDirective } from './i18n';
import {
  DocxWorkspaceEndDirective,
  DocxWorkspaceStartDirective,
} from './workspace-slots.directive';

@Component({
  selector: 'test-editor-pane',
  changeDetection: ChangeDetectionStrategy.OnPush,
  template: `<aside data-testid="reader-pane" [attr.data-ready]="editor() ? 'yes' : 'no'"></aside>`,
})
class EditorReaderPaneComponent {
  protected readonly editor = injectDocxEditor();
}

@Component({
  selector: 'test-workspace-slots-host',
  changeDetection: ChangeDetectionStrategy.OnPush,
  imports: [
    DocxEditorComponent,
    DocxEditorI18nDirective,
    DocxWorkspaceStartDirective,
    DocxWorkspaceEndDirective,
    EditorReaderPaneComponent,
  ],
  template: `
    <section [docxEditorI18n]="undefined" [docxEditorDir]="dir()">
      <docx-editor [document]="bytes" [chrome]="chrome()">
        <ng-template docxWorkspaceStart>
          <aside data-testid="start-pane">Start</aside>
        </ng-template>
        <ng-template docxWorkspaceEnd>
          <aside data-testid="end-pane">End</aside>
          <test-editor-pane />
        </ng-template>
      </docx-editor>
    </section>
  `,
})
class SlotsHostComponent {
  readonly bytes = blankDocumentBytes();
  readonly chrome = signal(true);
  readonly dir = signal<'ltr' | 'rtl' | undefined>(undefined);
}

async function mount() {
  const fixture = TestBed.createComponent(SlotsHostComponent);
  document.body.append(fixture.nativeElement as HTMLElement);
  await settle(fixture, 4);
  const host = fixture.nativeElement as HTMLElement;
  const workspace = (): HTMLElement =>
    host.querySelector<HTMLElement>('[data-testid="docx-editor-workspace"]')!;
  return { fixture, host, workspace };
}

function childIndex(parent: HTMLElement, child: Element | null): number {
  return child ? Array.from(parent.children).indexOf(child) : -1;
}

describe('workspace slots', () => {
  beforeEach(() => configureZoneless());

  it('shows the end pane between the pages and the end edge of the workspace', async () => {
    const { fixture, workspace } = await mount();
    const area = workspace();
    const viewport = area.querySelector(':scope > docx-editor-viewport');
    const end = area.querySelector(':scope > [data-testid="end-pane"]');
    expect(viewport).not.toBeNull();
    expect(end).not.toBeNull();
    expect(childIndex(area, end)).toBeGreaterThan(childIndex(area, viewport));
    // The side panes and the pages stay inside the viewport.
    expect(viewport!.querySelector('docx-editor-side-panes')).not.toBeNull();
    expect(viewport!.querySelector('docx-editor-content')).not.toBeNull();
    expect(viewport!.querySelector('[data-testid="end-pane"]')).toBeNull();
    fixture.destroy();
  });

  it('puts the start pane first in a right-to-left workspace, so it shows at the right', async () => {
    const { fixture, workspace } = await mount();
    fixture.componentInstance.dir.set('rtl');
    await settle(fixture, 2);
    const area = workspace();
    const start = area.querySelector(':scope > [data-testid="start-pane"]');
    const viewport = area.querySelector(':scope > docx-editor-viewport');
    expect(childIndex(area, start)).toBe(0);
    expect(childIndex(area, start)).toBeLessThan(childIndex(area, viewport));
    // The workspace is a flex row in the chrome direction.
    expect(area.closest('[dir]')?.getAttribute('dir')).toBe('rtl');
    fixture.destroy();
  });

  it('shows neither pane without chrome', async () => {
    const { fixture, host } = await mount();
    expect(host.querySelector('[data-testid="start-pane"]')).not.toBeNull();
    fixture.componentInstance.chrome.set(false);
    await settle(fixture, 2);
    expect(host.querySelector('[data-testid="start-pane"]')).toBeNull();
    expect(host.querySelector('[data-testid="end-pane"]')).toBeNull();
    expect(host.querySelector('[data-testid="docx-editor-workspace"]')).not.toBeNull();
    fixture.destroy();
  });

  it('lets a pane read the editor of the component with injectDocxEditor()', async () => {
    const { fixture, host } = await mount();
    await vi.waitFor(async () => {
      await settle(fixture, 1);
      const pane = host.querySelector('[data-testid="reader-pane"]');
      expect(pane?.getAttribute('data-ready')).toBe('yes');
    });
    fixture.destroy();
  });
});
