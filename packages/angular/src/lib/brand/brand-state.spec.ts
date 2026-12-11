// The `angular-client-brand` claims of the `brand` input: the apply policy, the active brand,
// the `brandApply` output, and the `applyBrand` method.
import { ChangeDetectionStrategy, Component, signal, viewChild } from '@angular/core';
import { TestBed, type ComponentFixture } from '@angular/core/testing';
import type { DocumentChange } from '@docx-editor.dev/core/contracts/editor';
import {
  blankDocumentBytes,
  brandDocumentBytes,
  type DocxEditorInstance,
} from '@docx-editor.dev/core/editor';
import { afterEach, beforeEach, describe, expect, test } from 'vitest';
import { editorBrandTags, partXml, sampleBrand } from '../../testing/brand';
import { configureZoneless, engineOf, settle } from '../../testing/harness';
import { DocxEditorComponent } from '../docx-editor.component';
import type { DocxEditorBrandInput } from './brand-options';
import type { DocxBrandApplyEvent } from './brand-state';

const A = sampleBrand('a');
const B = sampleBrand('b', { fonts: { headings: 'Georgia', body: 'Verdana' } });

@Component({
  selector: 'spec-brand-state-host',
  imports: [DocxEditorComponent],
  changeDetection: ChangeDetectionStrategy.OnPush,
  template: `<docx-editor
    [document]="bytes()"
    [brand]="brand()"
    [chrome]="false"
    (change)="changes.push($event)"
    (brandApply)="applies.push($event)"
  />`,
})
class BrandStateHostComponent {
  readonly bytes = signal<Uint8Array>(blankDocumentBytes());
  readonly brand = signal<DocxEditorBrandInput>(undefined);
  readonly changes: DocumentChange[] = [];
  readonly applies: DocxBrandApplyEvent[] = [];
  readonly editor = viewChild.required(DocxEditorComponent);

  engine(): DocxEditorInstance {
    return engineOf(this.editor().getEditor());
  }
}

async function mount(
  setup: (host: BrandStateHostComponent) => void
): Promise<{ fixture: ComponentFixture<BrandStateHostComponent>; host: BrandStateHostComponent }> {
  const fixture = TestBed.createComponent(BrandStateHostComponent);
  setup(fixture.componentInstance);
  document.body.append(fixture.nativeElement);
  await settle(fixture);
  return { fixture, host: fixture.componentInstance };
}

/** Bytes of a blank document with `brand` already applied. */
function branded(brand = A): Uint8Array {
  const result = brandDocumentBytes(blankDocumentBytes(), brand, 'open');
  if (!result.ok) throw new Error(result.reason);
  return result.bytes;
}

beforeEach(() => configureZoneless());
afterEach(() => document.body.replaceChildren());

describe('the brand input', () => {
  test('one brand applies to a new document with its body font', async () => {
    const { fixture, host } = await mount((h) => h.brand.set(A));
    expect(editorBrandTags(host.engine())).toEqual(['docx-brand:a', 'docx-brand:a']);
    const styles = partXml(host.engine().surface!.session.currentPackage(), /styles\.xml$/u);
    expect(styles.join('')).toContain('Arial');
    fixture.destroy();
  });

  test('without a brand input, the document does not change', async () => {
    const { fixture, host } = await mount(() => {});
    expect(editorBrandTags(host.engine())).toEqual([]);
    fixture.destroy();
  });

  test("'blank' keeps the brand of an opened document", async () => {
    const { fixture, host } = await mount((h) => {
      h.bytes.set(branded(A));
      h.brand.set({ brands: [A, B], active: 'b', apply: 'blank' });
    });
    expect(editorBrandTags(host.engine())).toEqual(['docx-brand:a', 'docx-brand:a']);
    fixture.destroy();
  });

  test("'open' replaces the brand of an opened document", async () => {
    const { fixture, host } = await mount((h) => {
      h.bytes.set(branded(A));
      h.brand.set({ brands: [A, B], active: 'b', apply: 'open' });
    });
    expect(editorBrandTags(host.engine())).toEqual(['docx-brand:b', 'docx-brand:b']);
    fixture.destroy();
  });

  test("'manual' does not apply automatically", async () => {
    const { fixture, host } = await mount((h) =>
      h.brand.set({ brands: [A], active: 'a', apply: 'manual' })
    );
    expect(editorBrandTags(host.engine())).toEqual([]);
    fixture.destroy();
  });

  test('the automatic apply is not an undo step and emits no extra change', async () => {
    const plain = await mount(() => {});
    const plainChanges = plain.host.changes.length;
    plain.fixture.destroy();

    const { fixture, host } = await mount((h) => h.brand.set(A));
    expect(editorBrandTags(host.engine())).toHaveLength(2);
    expect(host.engine().snapshot().canUndo).toBe(false);
    expect(host.changes).toHaveLength(plainChanges);
    expect(host.applies).toEqual([]);
    fixture.destroy();
  });

  test('a change of the input does not create a new engine', async () => {
    const { fixture, host } = await mount((h) => h.brand.set({ brands: [A, B], active: 'a' }));
    const engine = host.engine();
    host.brand.set({ brands: [A, B], active: 'b' });
    await settle(fixture);
    expect(host.engine()).toBe(engine);
    fixture.destroy();
  });
});

describe('the active brand', () => {
  test('the host switches the client, and one undo shows the earlier brand', async () => {
    const { fixture, host } = await mount((h) => h.brand.set({ brands: [A, B], active: 'a' }));
    expect(editorBrandTags(host.engine())).toEqual(['docx-brand:a', 'docx-brand:a']);

    host.brand.set({ brands: [A, B], active: 'b' });
    await settle(fixture);
    expect(editorBrandTags(host.engine())).toEqual(['docx-brand:b', 'docx-brand:b']);
    expect(host.applies).toEqual([{ id: 'b', ok: true, changed: true }]);

    host.engine().exec({ type: 'undo' });
    await settle(fixture);
    expect(editorBrandTags(host.engine())).toEqual(['docx-brand:a', 'docx-brand:a']);
    fixture.destroy();
  });

  test('active: null removes the brand content', async () => {
    const { fixture, host } = await mount((h) => h.brand.set({ brands: [A, B], active: 'a' }));
    host.brand.set({ brands: [A, B], active: null });
    await settle(fixture);
    expect(editorBrandTags(host.engine())).toEqual([]);
    fixture.destroy();
  });

  test("'manual' does not apply a change of active", async () => {
    const { fixture, host } = await mount((h) =>
      h.brand.set({ brands: [A, B], active: 'a', apply: 'manual' })
    );
    host.brand.set({ brands: [A, B], active: 'b', apply: 'manual' });
    await settle(fixture);
    expect(editorBrandTags(host.engine())).toEqual([]);
    expect(host.applies).toEqual([]);
    fixture.destroy();
  });
});

describe('applyBrand', () => {
  test('an unknown id returns notFound and changes nothing', async () => {
    const { fixture, host } = await mount((h) => h.brand.set({ brands: [A, B] }));
    const result = host.editor().applyBrand('x');
    expect(result).toMatchObject({ ok: false, code: 'notFound' });
    expect(editorBrandTags(host.engine())).toEqual([]);
    expect(host.applies).toEqual([{ ...result, id: 'x' }]);
    fixture.destroy();
  });

  test('a known id applies as one undo step and emits brandApply', async () => {
    const { fixture, host } = await mount((h) => h.brand.set({ brands: [A, B], apply: 'manual' }));
    expect(host.editor().applyBrand('b')).toEqual({ ok: true, changed: true });
    expect(editorBrandTags(host.engine())).toEqual(['docx-brand:b', 'docx-brand:b']);
    expect(host.applies).toEqual([{ id: 'b', ok: true, changed: true }]);
    host.engine().exec({ type: 'undo' });
    expect(editorBrandTags(host.engine())).toEqual([]);
    fixture.destroy();
  });

  test('a refused brand at open reports the reason and opens the document', async () => {
    const bad = sampleBrand('bad', { colors: { primary: 'red; }' } });
    const { fixture, host } = await mount((h) => h.brand.set(bad));
    await settle(fixture);
    expect(editorBrandTags(host.engine())).toEqual([]);
    expect(host.applies).toEqual([
      expect.objectContaining({ id: 'bad', ok: false, code: 'invalidArgs' }),
    ]);
    fixture.destroy();
  });
});
