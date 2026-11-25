// The block creation form of `<docx-editor-text-blocks>`: a block from a typed text, a block from
// the selection, and a created block that the host passes back.
import { ChangeDetectionStrategy, Component, signal, viewChild } from '@angular/core';
import type { DocxEditorInstance } from '@docx-editor.dev/core/editor';
import { afterEach, beforeEach, describe, expect, test } from 'vitest';
import { docx, paragraph } from '../../testing/docx';
import { configureZoneless, engineOf, render, settle } from '../../testing/harness';
import { DocxEditorContentComponent } from '../content.component';
import { DocxEditorRootDirective } from '../root.directive';
import { DocxEditorViewportComponent } from '../viewport.component';
import type { DocxTextBlock } from './text-block-insert';
import { DocxEditorTextBlocksComponent } from './text-blocks.component';

const BLOCKS: readonly DocxTextBlock[] = [{ id: 'b1', name: 'Dados do cliente', text: 'Nome:' }];

@Component({
  selector: 'spec-text-block-create-host',
  imports: [
    DocxEditorRootDirective,
    DocxEditorViewportComponent,
    DocxEditorContentComponent,
    DocxEditorTextBlocksComponent,
  ],
  changeDetection: ChangeDetectionStrategy.OnPush,
  template: `<ng-container docxEditorRoot [document]="bytes">
    <docx-editor-viewport>
      <docx-editor-content />
      <docx-editor-text-blocks
        [blocks]="blocks()"
        [open]="true"
        [creatable]="creatable()"
        (blockCreate)="created.push($event)"
      />
    </docx-editor-viewport>
  </ng-container>`,
})
class CreateHost {
  readonly bytes = docx(paragraph('First paragraph'));
  readonly blocks = signal<readonly DocxTextBlock[]>(BLOCKS);
  readonly creatable = signal(true);
  readonly created: DocxTextBlock[] = [];
  readonly root = viewChild.required(DocxEditorRootDirective);
  editor(): DocxEditorInstance {
    return engineOf(this.root().context.editor());
  }
}

async function mount() {
  const fixture = await render(CreateHost);
  const container = fixture.nativeElement as HTMLElement;
  document.body.append(container);
  await settle(fixture);
  const part = <T extends HTMLElement>(name: string) =>
    container.querySelector<T>(`[data-docx-text-blocks-create="${name}"]`);
  const type = async (name: 'name' | 'text', value: string) => {
    const field = part<HTMLInputElement>(name)!;
    field.value = value;
    field.dispatchEvent(new Event('input'));
    await settle(fixture);
  };
  const open = async () => {
    part<HTMLButtonElement>('open')!.click();
    await settle(fixture);
  };
  return {
    fixture,
    host: fixture.componentInstance,
    part,
    type,
    open,
    cardIds: () =>
      Array.from(container.querySelectorAll('[data-docx-text-block-card]')).map((card) =>
        card.getAttribute('data-block-id')
      ),
  };
}

describe('<docx-editor-text-blocks> block creation form', () => {
  beforeEach(() => configureZoneless());
  afterEach(() => document.body.replaceChildren());

  test('the form shows only while creatable is set', async () => {
    const view = await mount();
    expect(view.part('open')).not.toBeNull();
    view.host.creatable.set(false);
    await settle(view.fixture);
    expect(view.part('open')).toBeNull();
  });

  test('the form starts collapsed, and open shows the fields and focuses the name', async () => {
    const view = await mount();
    expect(view.part('name')).toBeNull();
    expect(view.part('fromSelection')).not.toBeNull();
    await view.open();
    expect(view.part('open')).toBeNull();
    expect(view.part('fromSelection')).toBeNull();
    expect(document.activeElement).toBe(view.part('name'));
  });

  test('cancel and Escape collapse the form and clear the draft', async () => {
    const view = await mount();
    await view.open();
    await view.type('name', 'Rascunho');
    view.part<HTMLButtonElement>('cancel')!.click();
    await settle(view.fixture);
    expect(view.part('name')).toBeNull();

    await view.open();
    expect(view.part<HTMLInputElement>('name')!.value).toBe('');
    view
      .part('text')!
      .dispatchEvent(new KeyboardEvent('keydown', { key: 'Escape', bubbles: true }));
    await settle(view.fixture);
    expect(view.part('name')).toBeNull();
    expect(view.host.created).toHaveLength(0);
  });

  test('Ctrl+Enter in the text adds the block', async () => {
    const view = await mount();
    await view.open();
    await view.type('name', 'Assinatura');
    await view.type('text', 'Atenciosamente,');
    view
      .part('text')!
      .dispatchEvent(new KeyboardEvent('keydown', { key: 'Enter', ctrlKey: true, bubbles: true }));
    await settle(view.fixture);
    expect(view.host.created).toHaveLength(1);
    expect(view.host.created[0]).toMatchObject({ name: 'Assinatura', text: 'Atenciosamente,' });
  });

  test('a typed name and text become a new card and emit blockCreate', async () => {
    const view = await mount();
    await view.open();
    const add = view.part<HTMLButtonElement>('add')!;
    expect(add.disabled).toBe(true);
    await view.type('name', 'Endereço');
    expect(add.disabled).toBe(true);
    await view.type('text', 'Rua:\nCEP:');
    expect(add.disabled).toBe(false);

    add.click();
    await settle(view.fixture);
    expect(view.host.created).toHaveLength(1);
    const block = view.host.created[0]!;
    expect(block).toMatchObject({ name: 'Endereço', text: 'Rua:\nCEP:', category: 'My blocks' });
    expect(view.cardIds()).toEqual(['b1', block.id]);
    expect(view.part('name')).toBeNull();
    expect(view.part('open')).not.toBeNull();
    expect(view.part('status')!.textContent).toBe('Block added: Endereço');
  });

  test('a collapsed selection is refused and a range becomes a block', async () => {
    const view = await mount();
    const capture = view.part<HTMLButtonElement>('fromSelection')!;
    capture.click();
    await settle(view.fixture);
    expect(view.host.created).toHaveLength(0);
    expect(view.part('status')!.textContent).toBe('Select text in the document first');

    const editor = view.host.editor();
    const paragraphId = editor.surface!.session.paragraphIds()[0]!;
    editor.surface!.setSelection({
      anchor: { paragraphId, offset: 0 },
      head: { paragraphId, offset: 5 },
    });
    await settle(view.fixture);
    capture.click();
    await settle(view.fixture);
    expect(view.host.created).toHaveLength(1);
    expect(view.host.created[0]).toMatchObject({ name: 'Selection 1', text: 'First' });
    expect(view.cardIds()).toHaveLength(2);
  });

  test('a created block that the host passes back shows once', async () => {
    const view = await mount();
    await view.open();
    await view.type('name', 'Nota');
    await view.type('text', 'Observações:');
    view.part<HTMLButtonElement>('add')!.click();
    await settle(view.fixture);
    const block = view.host.created[0]!;

    view.host.blocks.set([...BLOCKS, block]);
    await settle(view.fixture);
    expect(view.cardIds()).toEqual(['b1', block.id]);
  });
});
