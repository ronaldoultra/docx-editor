// The `angular-client-brand` claims of the brand control in the `<docx-editor>` toolbar.
import { ChangeDetectionStrategy, Component, signal, viewChild } from '@angular/core';
import { TestBed, type ComponentFixture } from '@angular/core/testing';
import { blankDocumentBytes, type DocxEditorInstance } from '@docx-editor.dev/core/editor';
import { afterEach, beforeEach, describe, expect, test } from 'vitest';
import { editorBrandTags, sampleBrand } from '../../testing/brand';
import { configureZoneless, engineOf, settle } from '../../testing/harness';
import { DocxEditorComponent, type DocxEditorMode } from '../docx-editor.component';
import type { DocxEditorBrandInput } from './brand-options';

const A = sampleBrand('a');
const B = sampleBrand('b');
const C = sampleBrand('c');

@Component({
  selector: 'spec-brand-picker-host',
  imports: [DocxEditorComponent],
  changeDetection: ChangeDetectionStrategy.OnPush,
  template: `<docx-editor
    [document]="bytes"
    [brand]="brand()"
    [mode]="mode()"
    (brandActiveChange)="picks.push($event)"
  />`,
})
class BrandPickerHostComponent {
  readonly bytes = blankDocumentBytes();
  readonly brand = signal<DocxEditorBrandInput>(undefined);
  readonly mode = signal<DocxEditorMode>('edit');
  readonly picks: (string | null)[] = [];
  readonly editor = viewChild.required(DocxEditorComponent);

  engine(): DocxEditorInstance {
    return engineOf(this.editor().getEditor());
  }
}

async function mount(setup: (host: BrandPickerHostComponent) => void): Promise<{
  fixture: ComponentFixture<BrandPickerHostComponent>;
  host: BrandPickerHostComponent;
  element: HTMLElement;
}> {
  const fixture = TestBed.createComponent(BrandPickerHostComponent);
  setup(fixture.componentInstance);
  document.body.append(fixture.nativeElement);
  await settle(fixture);
  return { fixture, host: fixture.componentInstance, element: fixture.nativeElement };
}

function trigger(element: HTMLElement): HTMLButtonElement | null {
  return element.querySelector<HTMLButtonElement>('[data-testid="docx-brand-trigger"]');
}

async function pick(
  fixture: ComponentFixture<unknown>,
  element: HTMLElement,
  id: string
): Promise<void> {
  trigger(element)!.click();
  await settle(fixture, 2);
  element.querySelector<HTMLButtonElement>(`[role="option"][data-brand-id="${id}"]`)!.click();
  await settle(fixture);
}

beforeEach(() => configureZoneless());
afterEach(() => document.body.replaceChildren());

describe('the brand control', () => {
  test('it lists None and each brand name, and a pick applies the brand', async () => {
    const { fixture, host, element } = await mount((h) =>
      h.brand.set({ brands: [A, B, C], picker: true })
    );
    trigger(element)!.click();
    await settle(fixture, 2);
    const names = [...element.querySelectorAll('[data-slot="design.brand"] [role="option"]')].map(
      (option) => option.querySelector('span')?.textContent?.trim()
    );
    expect(names).toEqual(['None', 'Brand A', 'Brand B', 'Brand C']);
    element.querySelector<HTMLButtonElement>('[role="option"][data-brand-id="c"]')!.click();
    await settle(fixture);

    expect(editorBrandTags(host.engine())).toEqual(['docx-brand:c', 'docx-brand:c']);
    expect(host.picks).toEqual(['c']);
    expect(trigger(element)!.textContent?.trim()).toBe('Brand C');
    host.engine().exec({ type: 'undo' });
    await settle(fixture);
    expect(editorBrandTags(host.engine())).toEqual([]);
    fixture.destroy();
  });

  test('None removes the brand', async () => {
    const { fixture, host, element } = await mount((h) =>
      h.brand.set({ brands: [A, B], picker: true })
    );
    await pick(fixture, element, 'a');
    await pick(fixture, element, '');
    expect(editorBrandTags(host.engine())).toEqual([]);
    expect(host.picks).toEqual(['a', null]);
    fixture.destroy();
  });

  test('a controlled active only emits the choice', async () => {
    const { fixture, host, element } = await mount((h) =>
      h.brand.set({ brands: [A, B], active: null, picker: true })
    );
    await pick(fixture, element, 'b');
    expect(host.picks).toEqual(['b']);
    expect(editorBrandTags(host.engine())).toEqual([]);

    host.brand.set({ brands: [A, B], active: 'b', picker: true });
    await settle(fixture);
    expect(editorBrandTags(host.engine())).toEqual(['docx-brand:b', 'docx-brand:b']);
    fixture.destroy();
  });

  test('a controlled choice of the active brand applies it after an undo', async () => {
    const { fixture, host, element } = await mount((h) =>
      h.brand.set({ brands: [A, B], active: 'a', picker: true })
    );
    host.brand.set({ brands: [A, B], active: 'b', picker: true });
    await settle(fixture);
    host.engine().exec({ type: 'undo' });
    await settle(fixture);
    expect(editorBrandTags(host.engine())).toEqual(['docx-brand:a', 'docx-brand:a']);

    await pick(fixture, element, 'b');
    expect(editorBrandTags(host.engine())).toEqual(['docx-brand:b', 'docx-brand:b']);
    expect(host.picks).toEqual(['b']);
    fixture.destroy();
  });

  test('it is disabled with the engine reason in view mode', async () => {
    const { fixture, host, element } = await mount((h) => {
      h.brand.set({ brands: [A, B], picker: true });
      h.mode.set('view');
    });
    const button = trigger(element)!;
    expect(button.disabled).toBe(true);
    const reason = host.engine().can({ type: 'applyBrand', brand: null });
    expect(reason.ok).toBe(false);
    expect(button.title).not.toBe('');
    fixture.destroy();
  });

  test('it does not render without a picker, with one brand, or without a brand input', async () => {
    for (const brand of [
      undefined,
      { brands: [A, B] },
      { brands: [A], picker: true },
    ] satisfies DocxEditorBrandInput[]) {
      const { fixture, element } = await mount((h) => h.brand.set(brand));
      expect(element.querySelector('[data-slot="design.brand"]')).toBeNull();
      fixture.destroy();
      document.body.replaceChildren();
    }
  });
});
