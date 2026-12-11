// Task 2.3: the `<docx-editor-text-blocks>` pane in a composed editor. Open state, filter,
// custom card template, and click insertion. Drop-target checks are in `text-blocks.spec.ts`.
import { ChangeDetectionStrategy, Component, signal, viewChild } from '@angular/core';
import type { DocxEditorInstance } from '@docx-editor.dev/core/editor';
import { afterEach, beforeEach, describe, expect, test } from 'vitest';
import { docx, paragraph } from '../../testing/docx';
import { configureZoneless, engineOf, render, settle } from '../../testing/harness';
import { DocxEditorContentComponent } from '../content.component';
import { DocxEditorRootDirective } from '../root.directive';
import { DocxEditorViewportComponent } from '../viewport.component';
import type {
  DocxTextBlock,
  DocxTextBlockInsertEvent,
  DocxTextBlockInsertMode,
} from './text-block-insert';
import { DocxEditorTextBlocksComponent, DocxTextBlockCardDirective } from './text-blocks.component';

const BLOCKS: readonly DocxTextBlock[] = [
  { id: 'b1', name: 'Dados do cliente', text: 'Nome:\nCPF:' },
  { id: 'b2', name: 'Assinatura', text: 'Assinatura e data', category: 'Final' },
];

@Component({
  selector: 'spec-text-blocks-pane-host',
  imports: [
    DocxEditorRootDirective,
    DocxEditorViewportComponent,
    DocxEditorContentComponent,
    DocxEditorTextBlocksComponent,
    DocxTextBlockCardDirective,
  ],
  changeDetection: ChangeDetectionStrategy.OnPush,
  template: `<ng-container docxEditorRoot [document]="bytes">
    <docx-editor-viewport>
      <docx-editor-content />
      <docx-editor-text-blocks
        [blocks]="blocks()"
        [open]="open()"
        [insertMode]="mode()"
        (openChange)="changes.push($event)"
        (insertModeChange)="modes.push($event)"
        (insert)="inserts.push($event)"
      >
        @if (custom()) {
          <ng-template docxTextBlockCard let-block>
            <em class="spec-card" [textContent]="'Card ' + block.name"></em>
          </ng-template>
        }
      </docx-editor-text-blocks>
    </docx-editor-viewport>
  </ng-container>`,
})
class PaneHost {
  readonly bytes = docx(paragraph('First paragraph') + paragraph('Second paragraph'));
  readonly blocks = signal<readonly DocxTextBlock[]>(BLOCKS);
  readonly open = signal<boolean | undefined>(undefined);
  readonly custom = signal(false);
  readonly changes: boolean[] = [];
  readonly mode = signal<DocxTextBlockInsertMode | undefined>(undefined);
  readonly modes: DocxTextBlockInsertMode[] = [];
  readonly inserts: DocxTextBlockInsertEvent[] = [];
  readonly root = viewChild.required(DocxEditorRootDirective);
  editor(): DocxEditorInstance {
    return engineOf(this.root().context.editor());
  }
}

async function mount() {
  const fixture = await render(PaneHost);
  const container = fixture.nativeElement as HTMLElement;
  document.body.append(container);
  await settle(fixture);
  const pane = () => container.querySelector<HTMLElement>('docx-editor-text-blocks')!;
  return {
    fixture,
    host: fixture.componentInstance,
    pane,
    toggle: () => container.querySelector<HTMLButtonElement>('[data-docx-text-blocks-toggle]'),
    cards: () =>
      Array.from(container.querySelectorAll<HTMLButtonElement>('[data-docx-text-block-card]')),
  };
}

describe('<docx-editor-text-blocks>', () => {
  beforeEach(() => configureZoneless());
  afterEach(() => document.body.replaceChildren());

  test('an uncontrolled pane opens from its toggle and shows the host cards', async () => {
    const view = await mount();
    expect(view.pane().getAttribute('data-open')).toBe('false');
    expect(view.toggle()!.getAttribute('aria-label')).toBe('Open text blocks');

    view.toggle()!.click();
    await settle(view.fixture);
    expect(view.pane().getAttribute('data-open')).toBe('true');
    expect(view.toggle()).toBeNull();
    expect(view.host.changes).toEqual([true]);
    expect(view.cards().map((card) => card.getAttribute('data-block-id'))).toEqual(['b1', 'b2']);
    expect(view.cards()[0]!.textContent).toContain('Dados do cliente');
    expect(view.cards()[0]!.textContent).toContain('Nome:…');
    expect(view.cards()[1]!.textContent).toContain('Final');

    view.host.blocks.set([...BLOCKS, { id: 'b3', name: 'Endereço', text: 'Rua:' }]);
    await settle(view.fixture);
    expect(view.cards()).toHaveLength(3);
  });

  test('a controlled pane only emits openChange', async () => {
    const view = await mount();
    view.host.open.set(true);
    await settle(view.fixture);
    const close = view.pane().querySelector<HTMLButtonElement>('[data-docx-text-blocks-close]')!;
    close.click();
    await settle(view.fixture);
    expect(view.host.changes).toEqual([false]);
    expect(view.pane().getAttribute('data-open')).toBe('true');
  });

  test('the filter narrows the cards and names an empty result', async () => {
    const view = await mount();
    view.host.open.set(true);
    await settle(view.fixture);
    const filter = view.pane().querySelector<HTMLInputElement>('[data-docx-text-blocks-filter]')!;
    filter.value = 'final';
    filter.dispatchEvent(new Event('input'));
    await settle(view.fixture);
    expect(view.cards().map((card) => card.getAttribute('data-block-id'))).toEqual(['b2']);

    filter.value = 'nothing';
    filter.dispatchEvent(new Event('input'));
    await settle(view.fixture);
    expect(view.cards()).toHaveLength(0);
    expect(view.pane().querySelector('[data-docx-text-blocks-empty]')!.textContent).toBe(
      'No matching blocks'
    );
  });

  test('a custom card template replaces the packaged card content', async () => {
    const view = await mount();
    view.host.custom.set(true);
    view.host.open.set(true);
    await settle(view.fixture);
    expect(view.cards()[0]!.querySelector('.spec-card')!.textContent).toBe('Card Dados do cliente');
  });

  test('the insert mode switch: uncontrolled picks a mode, controlled only emits', async () => {
    const view = await mount();
    view.host.open.set(true);
    await settle(view.fixture);
    const option = (mode: string) =>
      view.pane().querySelector<HTMLButtonElement>(`[data-docx-text-blocks-mode="${mode}"]`)!;
    expect(view.pane().querySelector('[role="radiogroup"]')!.getAttribute('aria-label')).toBe(
      'Insert as'
    );
    option('textbox').click();
    await settle(view.fixture);
    expect(view.host.modes).toEqual(['textbox']);
    expect(option('textbox').getAttribute('aria-checked')).toBe('true');

    view.host.mode.set('text');
    await settle(view.fixture);
    expect(option('text').getAttribute('aria-checked')).toBe('true');
    option('textbox').click();
    await settle(view.fixture);
    expect(view.host.modes).toEqual(['textbox', 'textbox']);
    expect(option('text').getAttribute('aria-checked')).toBe('true');
  });

  test('a click in text box mode inserts a text box with the text', async () => {
    const view = await mount();
    view.host.open.set(true);
    view.host.mode.set('textbox');
    await settle(view.fixture);
    const editor = view.host.editor();
    const paragraphId = editor.surface!.session.paragraphIds()[0]!;
    editor.surface!.setSelection({
      anchor: { paragraphId, offset: 2 },
      head: { paragraphId, offset: 2 },
    });
    await settle(view.fixture);

    view.cards()[0]!.click();
    await settle(view.fixture);
    expect(view.host.inserts[0]!.mode).toBe('textbox');
    expect(view.host.inserts[0]!.result).toEqual({ ok: true });
    expect(editor.snapshot().scope.kind).toBe('frame');
  });

  test('a click inserts the block text at the caret and emits insert', async () => {
    const view = await mount();
    view.host.open.set(true);
    await settle(view.fixture);
    const editor = view.host.editor();
    const paragraphId = editor.surface!.session.paragraphIds()[0]!;
    editor.surface!.setSelection({
      anchor: { paragraphId, offset: 2 },
      head: { paragraphId, offset: 2 },
    });
    await settle(view.fixture);

    view.cards()[0]!.click();
    await settle(view.fixture);
    expect(view.host.inserts).toHaveLength(1);
    expect(view.host.inserts[0]!.block.id).toBe('b1');
    expect(view.host.inserts[0]!.result).toEqual({ ok: true });
    expect(view.host.inserts[0]!.mode).toBe('text');
    expect(editor.snapshot().scope.kind).toBe('body');
    expect(editor.surface!.session.bodyText()).toContain('Nome:');
    expect(editor.surface!.session.bodyText()).toContain('CPF:');
  });
});
