// Task 6.4: the split cells dialog, its root opener in the table context menu and in the
// toolbar, and the `splitCell` entry of the popup registry.
import {
  ChangeDetectionStrategy,
  Component,
  Directive,
  input,
  signal,
  viewChild,
  type Type,
} from '@angular/core';
import { TestBed, type ComponentFixture } from '@angular/core/testing';
import type { DocxEditorInstance } from '@docx-editor.dev/core/editor';
import { afterEach, beforeEach, describe, expect, test } from 'vitest';
import { contextMenuPanel, rightClick, scrollerOf } from '../../testing/context-menu';
import { docx, paragraph } from '../../testing/docx';
import { configureZoneless, engineOf, settle } from '../../testing/harness';
import { DocxEditorContentComponent } from '../content.component';
import { DocxEditorContextMenuComponent } from '../context-menu/context-menu.component';
import type { DocxEditorPopups } from '../popups/popup-config';
import { DocxEditorRootDirective } from '../root.directive';
import { DocxEditorToolbarComponent } from '../toolbar/toolbar.component';
import { DocxEditorViewportComponent } from '../viewport.component';

const TABLE_SOURCE = docx(
  paragraph('outside table') +
    '<w:tbl><w:tblGrid><w:gridCol w:w="3600"/></w:tblGrid>' +
    `<w:tr><w:tc>${paragraph('inside table')}</w:tc></w:tr></w:tbl>`
);

/** A registry dialog: it shows a button that closes it through `closeHandler`. */
@Component({
  selector: 'spec-own-split-cell',
  template: `<button type="button" data-own-split (click)="closeHandler()?.()">Done</button>`,
})
class OwnSplitCellComponent {
  readonly closeHandler = input<() => void>();
}

@Directive()
abstract class Host {
  readonly popups = signal<DocxEditorPopups | undefined>(undefined);
  readonly bytes = TABLE_SOURCE;
  readonly root = viewChild.required(DocxEditorRootDirective);

  editor(): DocxEditorInstance {
    return engineOf(this.root().context.editor());
  }
}

@Component({
  selector: 'spec-split-cell-host',
  imports: [
    DocxEditorRootDirective,
    DocxEditorViewportComponent,
    DocxEditorContentComponent,
    DocxEditorContextMenuComponent,
    DocxEditorToolbarComponent,
  ],
  changeDetection: ChangeDetectionStrategy.OnPush,
  template: `<ng-container docxEditorRoot [document]="bytes" [popups]="popups()">
    <fieldset docxEditorToolbar></fieldset>
    <docx-editor-viewport>
      <docx-editor-content />
      <div docxEditorContextMenu></div>
    </docx-editor-viewport>
  </ng-container>`,
})
class SplitHostComponent extends Host {}

interface Mounted {
  fixture: ComponentFixture<Host>;
  root: HTMLElement;
  editor: () => DocxEditorInstance;
  update: (action?: () => unknown) => Promise<void>;
}

async function mount(
  component: Type<Host> = SplitHostComponent,
  popups?: DocxEditorPopups
): Promise<Mounted> {
  const fixture = TestBed.createComponent(component);
  fixture.componentInstance.popups.set(popups);
  document.body.append(fixture.nativeElement);
  await settle(fixture);
  const editor = () => fixture.componentInstance.editor();
  // The caret in the table cell.
  const surface = editor().surface!;
  const paragraphId = surface.session.paragraphIds()[1]!;
  surface.setSelection({ anchor: { paragraphId, offset: 1 }, head: { paragraphId, offset: 1 } });
  await settle(fixture);
  const update = async (action: () => unknown = () => {}) => {
    action();
    await settle(fixture, 2);
  };
  return { fixture, root: fixture.nativeElement, editor, update };
}

/** Open the context menu and press Split cells. */
async function splitFromMenu(view: Mounted): Promise<void> {
  await rightClick(scrollerOf(view.root));
  const row = contextMenuPanel(view.root)!.querySelector<HTMLElement>(
    '[data-slot="table.splitCell"]'
  )!;
  expect(row).not.toBeNull();
  await view.update(() => row.click());
}

const dialog = () => document.querySelector('[data-docx-dialog="splitCell"]');
const field = (index: number) =>
  document.querySelectorAll<HTMLInputElement>('[data-docx-dialog="splitCell"] input')[index]!;
const part = (name: string) =>
  document.querySelector<HTMLElement>(`[data-docx-dialog="splitCell"] [data-docx-part="${name}"]`)!;

function type(node: HTMLInputElement, value: string): void {
  node.value = value;
  node.dispatchEvent(new Event('input', { bubbles: true }));
}

beforeEach(() => {
  configureZoneless();
  // jsdom has no modal dialogs.
  HTMLDialogElement.prototype.showModal ??= function showModal(this: HTMLDialogElement) {
    this.setAttribute('open', '');
  };
});
afterEach(() => document.body.replaceChildren());

describe('the split cells dialog', () => {
  test('the context menu opens it in a root, and Split divides the cell in one step', async () => {
    const view = await mount();
    const before = view.editor().surface!.session.paragraphIds().length;
    await splitFromMenu(view);
    expect(contextMenuPanel(view.root)).toBeNull();
    expect(dialog()).not.toBeNull();
    expect(dialog()!.closest('.docx-content-mount')).not.toBeNull();
    expect([field(0).value, field(1).value]).toEqual(['2', '1']);
    await view.update(() => part('apply').click());
    expect(dialog()).toBeNull();
    expect(view.editor().surface!.session.paragraphIds().length).toBe(before + 1);
    view.editor().exec({ type: 'undo' });
    expect(view.editor().surface!.session.paragraphIds().length).toBe(before);
    view.fixture.destroy();
  });

  test('a count out of range disables Split and says why', async () => {
    const view = await mount();
    await splitFromMenu(view);
    await view.update(() => type(field(0), '0'));
    expect(part('apply').hasAttribute('disabled')).toBe(true);
    expect(part('error').textContent?.trim()).toMatch(/^Enter a whole number from 1 to \d+$/);
    expect(field(0).getAttribute('aria-invalid')).toBe('true');
    await view.update(() => type(field(0), '1'));
    expect(part('error').textContent?.trim()).toBe('Split into at least two cells');
    expect(part('apply').hasAttribute('disabled')).toBe(true);
    await view.update(() => part('cancel').click());
    expect(dialog()).toBeNull();
    view.fixture.destroy();
  });

  test('the toolbar button opens the root dialog and gets the focus back', async () => {
    const view = await mount();
    const button = view.root.querySelector<HTMLButtonElement>(
      'fieldset [data-slot="table.splitCell"]'
    )!;
    expect(button).not.toBeNull();
    button.focus();
    await view.update(() => button.click());
    expect(dialog()).not.toBeNull();
    await view.update(() =>
      dialog()!.dispatchEvent(
        new KeyboardEvent('keydown', { key: 'Escape', bubbles: true, cancelable: true })
      )
    );
    expect(dialog()).toBeNull();
    expect(document.activeElement).toBe(button);
    view.fixture.destroy();
  });

  test('a registry entry replaces the dialog, and false opens nothing', async () => {
    const own = await mount(SplitHostComponent, { splitCell: OwnSplitCellComponent });
    await splitFromMenu(own);
    expect(dialog()).toBeNull();
    const done = document.querySelector<HTMLButtonElement>('[data-own-split]')!;
    expect(done).not.toBeNull();
    await own.update(() => done.click());
    expect(document.querySelector('[data-own-split]')).toBeNull();
    own.fixture.destroy();
    document.body.replaceChildren();

    const off = await mount(SplitHostComponent, { splitCell: false });
    await splitFromMenu(off);
    expect(dialog()).toBeNull();
    off.fixture.destroy();
  });
});
