// The keywords pane: the `insert.keywords` control in the Insert menu and on the toolbar, the
// `keywords` input of `<docx-editor>`, host keys and values, replace, the replace and restore
// toggle, insert, highlights, viewing mode, the controlled open state, the catalogs, and a
// composed pane. Every spec runs zoneless.
import { ChangeDetectionStrategy, Component, signal, viewChild } from '@angular/core';
import { TestBed, type ComponentFixture } from '@angular/core/testing';
import type { DocxEditorInstance } from '@docx-editor.dev/core/editor';
import { en, ptBR, type Translations } from '@docx-editor.dev/core/i18n';
import { afterEach, beforeEach, describe, expect, test, vi } from 'vitest';
import { docx, paragraph } from '../../testing/docx';
import { configureZoneless, engineOf, settle } from '../../testing/harness';
import { DocxEditorContentComponent } from '../content.component';
import { DocxEditorComponent, type DocxEditorMode } from '../docx-editor.component';
import { DocxEditorRootDirective } from '../root.directive';
import { DocxEditorToolbarComponent } from '../toolbar/toolbar.component';
import { DocxEditorViewportComponent } from '../viewport.component';
import type { DocxKeywordReplaceOutcome } from './keyword-replace';
import type { DocxKeywordRestoreOutcome } from './keyword-restore';
import { DocxEditorKeywordsComponent } from './keywords-pane.component';
import type { DocxEditorKeywordsOptions } from './keywords-pane-options';

const BYTES = docx(
  paragraph('Dear {{ person }}, from {{ company }}.') + paragraph('Signed {{ person }}')
);
const SLOT = 'insert.keywords';

type KeywordsValue = boolean | DocxEditorKeywordsOptions | undefined;

@Component({
  selector: 'spec-keywords-pane-host',
  imports: [DocxEditorComponent],
  changeDetection: ChangeDetectionStrategy.OnPush,
  template: `<docx-editor
    [document]="bytes()"
    [mode]="mode()"
    [keywords]="keywords()"
    [i18n]="i18n()"
  />`,
})
class PackagedHost {
  readonly bytes = signal<Uint8Array | undefined>(BYTES);
  readonly mode = signal<DocxEditorMode>('edit');
  readonly keywords = signal<KeywordsValue>(undefined);
  readonly i18n = signal<Translations | undefined>(en);
  readonly packaged = viewChild.required(DocxEditorComponent);
  editor(): DocxEditorInstance {
    return engineOf(this.packaged().getEditor());
  }
}

@Component({
  selector: 'spec-keywords-pane-composed-host',
  imports: [
    DocxEditorRootDirective,
    DocxEditorToolbarComponent,
    DocxEditorViewportComponent,
    DocxEditorContentComponent,
    DocxEditorKeywordsComponent,
  ],
  changeDetection: ChangeDetectionStrategy.OnPush,
  template: `<ng-container docxEditorRoot [document]="bytes">
    <fieldset docxEditorToolbar></fieldset>
    <docx-editor-viewport>
      <docx-editor-keywords [keys]="[{ key: 'person', label: 'Customer' }]" />
      <docx-editor-content />
    </docx-editor-viewport>
  </ng-container>`,
})
class ComposedHost {
  readonly bytes = BYTES;
  readonly root = viewChild.required(DocxEditorRootDirective);
  editor(): DocxEditorInstance {
    return engineOf(this.root().context.editor());
  }
}

async function mount(setup: (host: PackagedHost) => void = () => {}) {
  const fixture: ComponentFixture<PackagedHost> = TestBed.createComponent(PackagedHost);
  setup(fixture.componentInstance);
  const container = fixture.nativeElement as HTMLElement;
  document.body.append(container);
  await settle(fixture);
  return { fixture, host: fixture.componentInstance, ...queries(fixture, container) };
}

function queries(fixture: ComponentFixture<unknown>, container: HTMLElement) {
  const update = async (action: () => unknown = () => {}) => {
    action();
    await settle(fixture, 2);
  };
  const toolbarButton = () =>
    container.querySelector<HTMLButtonElement>(`fieldset [data-slot="${SLOT}"]`)!;
  return {
    container,
    update,
    toolbarButton,
    panel: () => container.querySelector<HTMLElement>('docx-keywords-panel'),
    row: (key: string) =>
      container.querySelector<HTMLElement>(`.docx-keywords__row[data-keyword="${key}"]`),
    rowKeys: () =>
      [...container.querySelectorAll<HTMLElement>('.docx-keywords__row')].map((row) =>
        row.getAttribute('data-keyword')
      ),
    count: (key: string) =>
      container
        .querySelector(`.docx-keywords__row[data-keyword="${key}"] [data-docx-keywords-count]`)
        ?.textContent?.trim(),
    valueField: (key: string) =>
      container.querySelector<HTMLInputElement>(
        `.docx-keywords__row[data-keyword="${key}"] [data-docx-keywords-value]`
      )!,
    replaceButton: () =>
      container.querySelector<HTMLButtonElement>('[data-docx-keywords-replace]')!,
    /** Open the Insert menu and return the Keywords row. */
    menuRow: async () => {
      const trigger = container.querySelector<HTMLButtonElement>(
        '[data-menu="insert"] .docx-menubar__trigger'
      )!;
      trigger.focus();
      await update(() =>
        trigger.dispatchEvent(new KeyboardEvent('keydown', { key: 'Enter', bubbles: true }))
      );
      return container.querySelector<HTMLButtonElement>(`[role^="menuitem"][data-slot="${SLOT}"]`)!;
    },
  };
}

function bodyText(editor: DocxEditorInstance): string {
  return editor.surface!.session.bodyText();
}

describe('<docx-editor-keywords>', () => {
  beforeEach(() => configureZoneless());
  afterEach(() => document.body.replaceChildren());

  test('Insert > Keywords opens the pane with no host data, and the toolbar shows it active', async () => {
    const { host, panel, toolbarButton, menuRow, update } = await mount();
    expect(panel()).toBeNull();
    expect(toolbarButton().disabled).toBe(false);
    expect(toolbarButton().getAttribute('aria-pressed')).toBe('false');

    const row = await menuRow();
    expect(row.getAttribute('aria-disabled')).toBeNull();
    await update(() => row.click());
    expect(panel()).not.toBeNull();
    expect(host.editor().snapshot().showKeywordsPane).toBe(true);
    expect(toolbarButton().getAttribute('aria-pressed')).toBe('true');
  });

  test('the toolbar control and the close button close the pane', async () => {
    const { container, panel, toolbarButton, update } = await mount();
    await update(() => toolbarButton().click());
    expect(panel()).not.toBeNull();
    await update(() => toolbarButton().click());
    expect(panel()).toBeNull();
    expect(toolbarButton().getAttribute('aria-pressed')).toBe('false');

    await update(() => toolbarButton().click());
    const close = container.querySelector<HTMLButtonElement>('[data-docx-keywords-close]')!;
    await update(() => close.click());
    expect(panel()).toBeNull();
    expect(toolbarButton().getAttribute('aria-pressed')).toBe('false');
  });

  test('with no document the control is disabled with the engine reason', async () => {
    const { toolbarButton, menuRow } = await mount((host) => host.bytes.set(undefined));
    expect(toolbarButton().disabled).toBe(true);
    expect(toolbarButton().getAttribute('title')).toMatch(/^no document is loaded$/i);
    const row = await menuRow();
    expect(row.getAttribute('aria-disabled')).toBe('true');
    expect(row.getAttribute('title')).toMatch(/^no document is loaded$/i);
  });

  test('keywords false disables the control and renders no pane', async () => {
    const { container, toolbarButton } = await mount((host) => host.keywords.set(false));
    expect(toolbarButton().disabled).toBe(true);
    expect(container.querySelector('docx-editor-keywords')).toBeNull();
  });

  test('lists the document keys with their counts, and follows edits', async () => {
    const { host, rowKeys, count, toolbarButton, update } = await mount();
    await update(() => toolbarButton().click());
    expect(rowKeys()).toEqual(['person', 'company']);
    expect(count('person')).toBe('2×');
    expect(count('company')).toBe('1×');

    const editor = host.editor();
    const paragraphId = editor.surface!.session.paragraphIds()[1]!;
    await update(() => {
      editor.surface!.setSelection({
        anchor: { paragraphId, offset: 0 },
        head: { paragraphId, offset: 0 },
      });
      editor.exec({ type: 'insertText', text: '{{ date }} ' });
    });
    expect(rowKeys()).toEqual(['person', 'company', 'date']);
  });

  test('shows host labels as text, and host keys not in the document as not found', async () => {
    const { container, row, rowKeys, count, toolbarButton, update } = await mount((host) =>
      host.keywords.set({
        keys: [
          { key: 'protocol', label: '<img src=x onerror=alert(1)>' },
          { key: 'person', label: 'Cliente', description: 'Nome completo' },
        ],
      })
    );
    await update(() => toolbarButton().click());
    expect(rowKeys()).toEqual(['protocol', 'person', 'company']);
    expect(row('person')!.querySelector('.docx-keywords__label')!.textContent).toBe('Cliente');
    expect(row('person')!.textContent).toContain('Nome completo');
    expect(row('protocol')!.getAttribute('data-found')).toBe('false');
    expect(count('protocol')).toBe('Not found');
    expect(row('protocol')!.querySelector('[data-docx-keywords-goto]')).toBeNull();
    expect(row('protocol')!.querySelector('.docx-keywords__label')!.textContent).toBe(
      '<img src=x onerror=alert(1)>'
    );
    expect(container.querySelector('docx-keywords-panel img')).toBeNull();
  });

  test('fills the fields from host values, and reports user edits with the full map', async () => {
    const changes: ReadonlyMap<string, string>[] = [];
    const { host, valueField, replaceButton, toolbarButton, update } = await mount((host) =>
      host.keywords.set({
        values: { person: 'João' },
        onValuesChange: (values) => changes.push(values),
      })
    );
    await update(() => toolbarButton().click());
    expect(valueField('person').value).toBe('João');
    expect(valueField('company').value).toBe('');
    expect(replaceButton().disabled).toBe(false);

    await update(() => {
      valueField('person').value = 'João Silva';
      valueField('person').dispatchEvent(new Event('input', { bubbles: true }));
    });
    expect(changes.at(-1)?.get('person')).toBe('João Silva');

    // A new values object replaces only the fields that the user did not change.
    await update(() => host.keywords.set({ values: { person: 'Maria', company: 'ACME' } }));
    expect(valueField('person').value).toBe('João Silva');
    expect(valueField('company').value).toBe('ACME');
  });

  test('replaces with the values in one undo step, and reports the outcome', async () => {
    const outcomes: DocxKeywordReplaceOutcome[] = [];
    const { host, container, replaceButton, toolbarButton, update } = await mount((host) =>
      host.keywords.set({ values: { person: 'João' }, onReplace: (o) => outcomes.push(o) })
    );
    await update(() => toolbarButton().click());
    await update(() => replaceButton().click());
    const editor = host.editor();
    expect(bodyText(editor)).toContain('Dear João, from {{ company }}.');
    expect(bodyText(editor)).toContain('Signed João');
    expect(outcomes).toHaveLength(1);
    expect(outcomes[0]!.replaced).toBe(2);
    expect(outcomes[0]!.missingKeys).toEqual(['company']);
    expect(container.querySelector('[data-docx-keywords-summary]')?.textContent).toContain(
      '2 replaced'
    );

    await update(() => editor.exec({ type: 'undo' }));
    expect(bodyText(editor)).toContain('Dear {{ person }}, from {{ company }}.');
    expect(bodyText(editor)).toContain('Signed {{ person }}');
  });

  test('inserts a placeholder at the caret without taking focus', async () => {
    const { host, container, toolbarButton, update } = await mount((host) =>
      host.keywords.set({ insertKeys: ['person'] })
    );
    await update(() => toolbarButton().click());
    const editor = host.editor();
    const paragraphId = editor.surface!.session.paragraphIds()[1]!;
    editor.surface!.setSelection({
      anchor: { paragraphId, offset: 0 },
      head: { paragraphId, offset: 0 },
    });
    const buttons = container.querySelectorAll<HTMLButtonElement>('[data-docx-keywords-insert]');
    expect([...buttons].map((button) => button.textContent)).toEqual(['{{ person }}']);
    const mousedown = new MouseEvent('mousedown', { bubbles: true, cancelable: true });
    buttons[0]!.dispatchEvent(mousedown);
    expect(mousedown.defaultPrevented).toBe(true);
    await update(() => buttons[0]!.click());
    expect(bodyText(editor)).toContain('{{ person }}Signed {{ person }}');
  });

  test('marks the placeholders while open, and removes the marks on close', async () => {
    const { host, toolbarButton, update } = await mount();
    const editor = host.editor();
    const set = vi.spyOn(editor, 'setHighlights');
    const clear = vi.spyOn(editor, 'clearHighlights');
    await update(() => toolbarButton().click());
    const marked = set.mock.calls.filter(([name]) => name === 'docx-keywords-pane');
    expect(marked.at(-1)?.[1]).toHaveLength(3);
    await update(() => toolbarButton().click());
    expect(clear).toHaveBeenCalledWith('docx-keywords-pane');
  });

  test('in viewing mode the pane lists keys and goes to them, but insert and replace are off', async () => {
    const { host, row, container, replaceButton, toolbarButton, update } = await mount((host) => {
      host.mode.set('view');
      host.keywords.set({ values: { person: 'João' }, insertKeys: ['person'] });
    });
    await update(() => toolbarButton().click());
    expect(row('person')).not.toBeNull();
    const select = vi.spyOn(host.editor(), 'selectMatch');
    const goTo = row('person')!.querySelector<HTMLButtonElement>('[data-docx-keywords-goto]')!;
    await update(() => goTo.click());
    expect(select).toHaveBeenCalledTimes(1);
    const insert = container.querySelector<HTMLButtonElement>('[data-docx-keywords-insert]')!;
    expect(insert.disabled).toBe(true);
    expect(replaceButton().disabled).toBe(true);
    expect(replaceButton().getAttribute('title')).toBe(en.keywords.viewingMode);
  });

  test('a controlled pane reports requests and keeps its state until the host changes it', async () => {
    const requests: boolean[] = [];
    const onOpenChange = (open: boolean) => requests.push(open);
    const { host, panel, toolbarButton, update } = await mount((host) =>
      host.keywords.set({ open: true, onOpenChange })
    );
    expect(panel()).not.toBeNull();
    expect(toolbarButton().getAttribute('aria-pressed')).toBe('true');

    await update(() => toolbarButton().click());
    expect(requests).toEqual([false]);
    expect(panel()).not.toBeNull();
    expect(host.editor().snapshot().showKeywordsPane).toBe(true);
    expect(toolbarButton().getAttribute('aria-pressed')).toBe('true');

    await update(() => host.keywords.set({ open: false, onOpenChange }));
    expect(panel()).toBeNull();
    expect(host.editor().snapshot().showKeywordsPane).toBe(false);
    expect(requests).toEqual([false]);
  });

  test('defaultOpen opens the pane once the document loads', async () => {
    const { panel } = await mount((host) => host.keywords.set({ defaultOpen: true }));
    expect(panel()).not.toBeNull();
  });

  test('reads the viewport size, so the panel fits the scrollport', async () => {
    const { container } = await mount((host) => host.keywords.set({ defaultOpen: true }));
    const pane = container.querySelector<HTMLElement>('docx-editor-keywords')!;
    expect(pane.style.getPropertyValue('--docx-nav-block-size')).toMatch(/^\d+px$/);
    expect(pane.style.getPropertyValue('--docx-nav-inline-size')).toMatch(/^\d+px$/);
  });

  test('takes its labels from the catalogs', async () => {
    const { container, toolbarButton, update, host } = await mount((host) => host.i18n.set(ptBR));
    await update(() => toolbarButton().click());
    const title = () => container.querySelector('.docx-keywords__title')?.textContent;
    expect(title()).toBe('Palavras-chave');
    await update(() => host.i18n.set(en));
    expect(title()).toBe('Keywords');
  });
});

describe('<docx-editor-keywords> replace and restore toggle', () => {
  beforeEach(() => configureZoneless());
  afterEach(() => document.body.replaceChildren());

  /** Mount with `person: 'João'`, open the pane, and replace once. */
  async function replaced(setup: (host: PackagedHost) => void = () => {}) {
    const mounted = await mount((host) => {
      host.keywords.set({ values: { person: 'João' } });
      setup(host);
    });
    await mounted.update(() => mounted.toolbarButton().click());
    await mounted.update(() => mounted.replaceButton().click());
    return { ...mounted, editor: mounted.host.editor() };
  }

  const summary = (container: HTMLElement) =>
    container.querySelector('[data-docx-keywords-summary]')?.textContent;

  test('replaces, restores, and replaces again with the current value', async () => {
    const restores: DocxKeywordRestoreOutcome[] = [];
    const { container, editor, replaceButton, valueField, update } = await replaced((host) =>
      host.keywords.set({ values: { person: 'João' }, onRestore: (o) => restores.push(o) })
    );
    expect(bodyText(editor)).toContain('Dear João, from {{ company }}.');
    expect(bodyText(editor)).toContain('Signed João');
    expect(replaceButton().textContent).toBe(en.keywords.restore);
    expect(replaceButton().getAttribute('data-mode')).toBe('values');
    expect(replaceButton().disabled).toBe(false);

    await update(() => replaceButton().click());
    expect(bodyText(editor)).toContain('Dear {{ person }}, from {{ company }}.');
    expect(bodyText(editor)).toContain('Signed {{ person }}');
    expect(summary(container)).toBe('2 restored');
    expect(restores).toHaveLength(1);
    expect(restores[0]!.restored).toBe(2);
    expect(replaceButton().textContent).toBe(en.keywords.replace);
    expect(replaceButton().getAttribute('data-mode')).toBe('keys');
    expect(valueField('person').value).toBe('João');

    await update(() => {
      valueField('person').value = 'Maria';
      valueField('person').dispatchEvent(new Event('input', { bubbles: true }));
    });
    await update(() => replaceButton().click());
    expect(bodyText(editor)).toContain('Dear Maria, from {{ company }}.');
    expect(bodyText(editor)).toContain('Signed Maria');
  });

  test('each toggle is one undo step', async () => {
    const { editor, replaceButton, update } = await replaced();
    await update(() => replaceButton().click());
    expect(bodyText(editor)).toContain('Signed {{ person }}');

    await update(() => editor.exec({ type: 'undo' }));
    expect(bodyText(editor)).toContain('Dear João, from {{ company }}.');
    expect(bodyText(editor)).toContain('Signed João');
    expect(replaceButton().textContent).toBe(en.keywords.restore);
  });

  test('a value changed in the document stays, and the summary reports it', async () => {
    const { container, editor, replaceButton, update } = await replaced();
    const paragraphId = editor.surface!.session.paragraphIds()[0]!;
    await update(() => {
      editor.surface!.setSelection({
        anchor: { paragraphId, offset: 5 },
        head: { paragraphId, offset: 9 },
      });
      editor.exec({ type: 'insertText', text: 'José' });
    });
    expect(bodyText(editor)).toContain('Dear José, from {{ company }}.');

    await update(() => replaceButton().click());
    expect(bodyText(editor)).toContain('Dear José, from {{ company }}.');
    expect(bodyText(editor)).toContain('Signed {{ person }}');
    expect(summary(container)).toBe('1 restored · 1 not restored');
  });

  test('undo of the replacement resets the button', async () => {
    const { editor, replaceButton, update } = await replaced();
    expect(replaceButton().textContent).toBe(en.keywords.restore);
    await update(() => editor.exec({ type: 'undo' }));
    expect(bodyText(editor)).toContain('Signed {{ person }}');
    expect(replaceButton().textContent).toBe(en.keywords.replace);
    expect(replaceButton().getAttribute('data-mode')).toBe('keys');
  });

  test('viewing mode disables the restore with the viewing-mode reason', async () => {
    const { host, replaceButton, update } = await replaced();
    await update(() => host.mode.set('view'));
    expect(replaceButton().textContent).toBe(en.keywords.restore);
    expect(replaceButton().disabled).toBe(true);
    expect(replaceButton().getAttribute('title')).toBe(en.keywords.viewingMode);
  });

  test('rows count the replaced values, and go-to selects the next value', async () => {
    const { editor, row, count, update } = await replaced();
    expect(row('person')!.getAttribute('data-found')).toBe('true');
    expect(count('person')).toBe('2× replaced');
    expect(count('company')).toBe('1×');

    const select = vi.spyOn(editor, 'selectMatch');
    const goTo = row('person')!.querySelector<HTMLButtonElement>('[data-docx-keywords-goto]')!;
    await update(() => goTo.click());
    const [first, second] = editor.surface!.session.paragraphIds();
    expect(select).toHaveBeenLastCalledWith(
      expect.objectContaining({ blockId: first, start: 5, length: 4 })
    );
    await update(() => goTo.click());
    expect(select).toHaveBeenLastCalledWith(
      expect.objectContaining({ blockId: second, start: 7, length: 4 })
    );
  });

  test('highlights mark the values in the values mode', async () => {
    const mounted = await mount((host) => host.keywords.set({ values: { person: 'João' } }));
    const set = vi.spyOn(mounted.host.editor(), 'setHighlights');
    await mounted.update(() => mounted.toolbarButton().click());
    await mounted.update(() => mounted.replaceButton().click());
    const marked = set.mock.calls.filter(([name]) => name === 'docx-keywords-pane');
    const ranges = marked.at(-1)![1];
    expect(ranges).toHaveLength(2);
    expect(ranges.map((range) => range.length)).toEqual([4, 4]);
  });

  test('a close and a reopen keep the values mode', async () => {
    const { panel, replaceButton, toolbarButton, update } = await replaced();
    await update(() => toolbarButton().click());
    expect(panel()).toBeNull();
    await update(() => toolbarButton().click());
    expect(replaceButton().textContent).toBe(en.keywords.restore);
    expect(replaceButton().getAttribute('data-mode')).toBe('values');
  });

  test('the toggle takes its Portuguese label from the catalog', async () => {
    const { replaceButton } = await replaced((host) => host.i18n.set(ptBR));
    expect(replaceButton().textContent).toBe('Voltar às palavras-chave');
  });
});

describe('composed <docx-editor-keywords>', () => {
  beforeEach(() => configureZoneless());
  afterEach(() => document.body.replaceChildren());

  test('the toolbar control opens the composed pane', async () => {
    const fixture = TestBed.createComponent(ComposedHost);
    const container = fixture.nativeElement as HTMLElement;
    document.body.append(container);
    await settle(fixture);
    const { panel, toolbarButton, update, row } = queries(fixture, container);
    expect(toolbarButton().disabled).toBe(false);
    await update(() => toolbarButton().click());
    expect(panel()).not.toBeNull();
    expect(row('person')!.querySelector('.docx-keywords__label')!.textContent).toBe('Customer');
    expect(fixture.componentInstance.editor().snapshot().showKeywordsPane).toBe(true);
  });
});
