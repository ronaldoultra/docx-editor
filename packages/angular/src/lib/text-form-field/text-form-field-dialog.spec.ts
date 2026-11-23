// Task 6.4: the field options dialog and the invalid value message. The dialog claims of
// packages/vue/test/context-menu.test.ts and packages/vue/test/form-field-i18n.test.ts, and the
// acknowledgement claim of packages/vue/test/engine-popup-renderers.test.ts.
import {
  ChangeDetectionStrategy,
  Component,
  input,
  signal,
  viewChild,
  type Type,
} from '@angular/core';
import { TestBed } from '@angular/core/testing';
import type {
  DocxEditorInstance,
  InvalidTextFormFieldSession,
  TextFormFieldDialogSession,
} from '@docx-editor.dev/core/editor';
import {
  createT,
  deepMerge,
  en,
  type LocaleStrings,
  type Translations,
} from '@docx-editor.dev/core/i18n';
import { afterEach, beforeEach, describe, expect, test } from 'vitest';
import { rightClick } from '../../testing/context-menu';
import { docx, formFieldDocx } from '../../testing/docx';
import { configureZoneless, engineOf, settle } from '../../testing/harness';
import { DocxEditorContentComponent } from '../content.component';
import { DocxEditorContextMenuComponent } from '../context-menu/context-menu.component';
import { DocxEditorComponent } from '../docx-editor.component';
import { DocxEditorI18nDirective } from '../i18n';
import type { DocxEditorPopups } from '../popups/popup-config';
import { DocxEditorRootDirective, type DocxEditorTranslate } from '../root.directive';
import { DocxEditorViewportComponent } from '../viewport.component';
import { DocxEditorInvalidTextFormFieldDialogComponent } from './invalid-text-form-field-dialog.component';

const FIELD_SOURCE = docx(
  '<w:p><w:r><w:fldChar w:fldCharType="begin"><w:ffData><w:textInput><w:default w:val="Sample"/></w:textInput></w:ffData></w:fldChar></w:r><w:r><w:instrText> FORMTEXT </w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r><w:r><w:t>Sample</w:t></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r></w:p>'
);

/** Copies of the core form field catalogs, so that the specs do not import core test files. */
const FIRST: Translations = {
  textFormField: {
    title: 'Pole daty',
    defaultText: 'Wartość',
    selected: 'Wybrane pole',
    invalidTitle: 'Błąd daty',
    invalidDate: 'Podaj poprawną datę.',
  },
};
const NEXT: Translations = {
  textFormField: {
    title: 'Date field',
    defaultText: 'Value',
    selected: 'Field selected',
    invalidTitle: 'Date error',
    invalidDate: 'Enter a valid date.',
  },
};

/** A registry dialog: it shows the default text of its session, and cancels it. */
@Component({
  selector: 'spec-own-field-options',
  template: `<button type="button" data-own-field (click)="session().cancel()">
    {{ session().field.defaultText }}
  </button>`,
})
class OwnFieldOptionsComponent {
  readonly session = input.required<TextFormFieldDialogSession>();
}

@Component({
  selector: 'spec-field-root',
  imports: [
    DocxEditorI18nDirective,
    DocxEditorRootDirective,
    DocxEditorViewportComponent,
    DocxEditorContentComponent,
    DocxEditorContextMenuComponent,
  ],
  changeDetection: ChangeDetectionStrategy.OnPush,
  template: `<section [docxEditorI18n]="catalog()">
    <ng-container
      docxEditorRoot
      [document]="bytes()"
      locale="pl-PL"
      [translate]="translate()"
      [popups]="popups()"
    >
      <docx-editor-viewport>
        <docx-editor-content />
        <div docxEditorContextMenu></div>
      </docx-editor-viewport>
    </ng-container>
  </section>`,
})
class RootHostComponent {
  readonly bytes = signal<Uint8Array>(FIELD_SOURCE);
  readonly catalog = signal<Translations | undefined>(undefined);
  readonly translate = signal<DocxEditorTranslate | undefined>(undefined);
  readonly popups = signal<DocxEditorPopups | undefined>(undefined);
  readonly root = viewChild.required(DocxEditorRootDirective);

  editor(): DocxEditorInstance {
    return engineOf(this.root().context.editor());
  }
}

@Component({
  selector: 'spec-field-packaged',
  imports: [DocxEditorComponent],
  changeDetection: ChangeDetectionStrategy.OnPush,
  template: `<docx-editor
    [document]="bytes()"
    locale="pl-PL"
    [i18n]="catalog()"
    [translate]="translate()"
    (ready)="ready = $event"
  />`,
})
class PackagedHostComponent {
  readonly bytes = signal<Uint8Array>(FIELD_SOURCE);
  readonly catalog = signal<Translations | undefined>(undefined);
  readonly translate = signal<DocxEditorTranslate | undefined>(undefined);
  ready: unknown = null;

  editor(): DocxEditorInstance {
    return engineOf(this.ready as DocxEditorInstance | null);
  }
}

type Host = RootHostComponent | PackagedHostComponent;

async function mount<T extends Host>(component: Type<T>, setup: (host: T) => void = () => {}) {
  const fixture = TestBed.createComponent(component);
  setup(fixture.componentInstance);
  document.body.append(fixture.nativeElement);
  await settle(fixture);
  return { fixture, root: fixture.nativeElement as HTMLElement, host: fixture.componentInstance };
}

const dialog = () => document.querySelector<HTMLElement>('[data-docx-dialog="textFormField"]');

beforeEach(() => {
  configureZoneless();
  // jsdom has no modal dialogs.
  HTMLDialogElement.prototype.showModal ??= function showModal(this: HTMLDialogElement) {
    this.setAttribute('open', '');
  };
});
afterEach(() => document.body.replaceChildren());

describe('the field options dialog', () => {
  test('the field context row opens the dialog, and Apply saves the field', async () => {
    const { fixture, root } = await mount(RootHostComponent);
    const field = root.querySelector<HTMLElement>('[data-field-atom="form"]')!;
    await rightClick(field, { x: 30, y: 30 });
    await settle(fixture);
    root.querySelector<HTMLElement>('[data-slot="field.edit"]')!.click();
    await settle(fixture);
    const panel = dialog()!;
    expect(panel).not.toBeNull();
    expect(panel.closest('.docx-content-mount')).not.toBeNull();
    const [type, format] = panel.querySelectorAll('select');
    const [text, max, enabled] = panel.querySelectorAll('input');
    type!.value = 'regular';
    type!.dispatchEvent(new Event('change'));
    text!.value = 'hello';
    text!.dispatchEvent(new Event('input', { bubbles: true }));
    max!.value = '5';
    max!.dispatchEvent(new Event('input', { bubbles: true }));
    await settle(fixture);
    format!.value = 'Uppercase';
    format!.dispatchEvent(new Event('change', { bubbles: true }));
    enabled!.checked = false;
    enabled!.dispatchEvent(new Event('change', { bubbles: true }));
    await settle(fixture);
    panel.querySelectorAll('button')[1]!.click();
    await settle(fixture);
    expect(dialog()).toBeNull();
    expect(root.querySelector('[data-field-atom="form"]')?.textContent).toBe('HELLO');
    fixture.destroy();
  });

  test('Cancel ends the session without a write', async () => {
    const { fixture, host } = await mount(RootHostComponent);
    const editor = host.editor();
    const revision = editor.getDocumentHandle().revision;
    expect(editor.exec({ type: 'editTextFormField' }).ok).toBe(true);
    await settle(fixture);
    dialog()!.querySelector<HTMLButtonElement>('[data-docx-part="cancel"]')!.click();
    await settle(fixture);
    expect(dialog()).toBeNull();
    expect(editor.getDocumentHandle().revision).toBe(revision);
    fixture.destroy();
  });

  test('a registry entry renders the session, and false cancels it', async () => {
    const own = await mount(RootHostComponent, (host) =>
      host.popups.set({ textFormField: OwnFieldOptionsComponent })
    );
    own.host.editor().exec({ type: 'editTextFormField' });
    await settle(own.fixture);
    expect(dialog()).toBeNull();
    const button = document.querySelector<HTMLButtonElement>('[data-own-field]')!;
    expect(button.textContent?.trim()).toBe('Sample');
    button.click();
    await settle(own.fixture);
    expect(document.querySelector('[data-own-field]')).toBeNull();
    own.fixture.destroy();
    document.body.replaceChildren();

    const off = await mount(RootHostComponent, (host) => host.popups.set({ textFormField: false }));
    off.host.editor().exec({ type: 'editTextFormField' });
    await settle(off.fixture);
    expect(document.querySelector('dialog')).toBeNull();
    off.fixture.destroy();
  });
});

describe('form labels (form-field-i18n.test.ts)', () => {
  for (const explicitTranslate of [false, true]) {
    for (const packaged of [false, true]) {
      test(`${packaged ? '<docx-editor>' : 'the root'} keeps ${explicitTranslate ? 'explicit translate' : 'catalog'} form labels live without new controls`, async () => {
        const fallback: Translations = { textFormField: { maxLength: 'Catalogue length' } };
        const explicit = (catalog: Translations): DocxEditorTranslate => {
          const t = createT(
            deepMerge(en as unknown as Record<string, unknown>, catalog) as unknown as LocaleStrings
          );
          return (key, params) =>
            key === 'textFormField.maxLength' ? key : t(key as Parameters<typeof t>[0], params);
        };
        const apply = (host: Host, catalog: Translations) => {
          host.bytes.set(formFieldDocx());
          host.catalog.set(explicitTranslate ? fallback : catalog);
          if (explicitTranslate) host.translate.set(explicit(catalog));
        };
        const { fixture, root, host } = await mount<Host>(
          packaged ? PackagedHostComponent : RootHostComponent,
          (h) => apply(h, FIRST)
        );
        const editor = host.editor();
        const paragraphId = editor.surface!.session.paragraphIds()[0]!;
        editor.surface!.setSelection({
          anchor: { paragraphId, offset: 0 },
          head: { paragraphId, offset: 10 },
        });
        expect(editor.surface!.editTextFormField()).toBe(true);
        await settle(fixture);
        const panel = root.querySelector('dialog')!;
        expect(panel.getAttribute('aria-label')).toBe('Pole daty');
        expect(panel.textContent).toContain('Wartość');
        expect(panel.textContent).toContain(
          explicitTranslate ? 'Catalogue length' : 'Maximum length'
        );
        const input = panel.querySelector('input')!;
        input.value = 'unfinished';
        input.dispatchEvent(new Event('input', { bubbles: true }));
        input.focus();
        host.catalog.set(explicitTranslate ? fallback : NEXT);
        if (explicitTranslate) host.translate.set(explicit(NEXT));
        await settle(fixture);
        expect(host.editor()).toBe(editor);
        expect(root.querySelector('dialog')).toBe(panel);
        expect(panel.getAttribute('aria-label')).toBe('Date field');
        expect(input.value).toBe('unfinished');
        expect(document.activeElement).toBe(input);
        expect(root.querySelector('.docx-text-form-status')?.textContent).toBe('Field selected');
        fixture.destroy();
      });
    }
  }
});

@Component({
  selector: 'spec-invalid-field',
  imports: [DocxEditorInvalidTextFormFieldDialogComponent],
  template: `<docx-editor-invalid-text-form-field-dialog [session]="session" />`,
})
class InvalidHostComponent {
  session!: InvalidTextFormFieldSession;
}

describe('the invalid value message', () => {
  test('OK closes the modal before the engine restores the focus, then the dialog goes', async () => {
    const abort = new AbortController();
    let closedDuringAcknowledge = false;
    const fixture = TestBed.createComponent(InvalidHostComponent);
    fixture.componentInstance.session = {
      type: 'number',
      signal: abort.signal,
      cancel: () => abort.abort(),
      acknowledge: () => {
        abort.abort();
        closedDuringAcknowledge = !fixture.nativeElement.querySelector('dialog')?.open;
      },
    };
    document.body.append(fixture.nativeElement);
    await settle(fixture);
    const alert = fixture.nativeElement.querySelector('[role="alertdialog"]') as HTMLElement;
    expect(alert).not.toBeNull();
    expect(alert.textContent).toContain('A valid number is required.');
    fixture.nativeElement.querySelector('button')!.click();
    expect(closedDuringAcknowledge).toBe(true);
    await settle(fixture);
    expect(fixture.nativeElement.querySelector('dialog')).toBeNull();
    fixture.destroy();
  });
});
