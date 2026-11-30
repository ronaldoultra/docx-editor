// The `document-brand` claims: the `applyBrand` command and `brandDocumentBytes`.
import { ChangeDetectionStrategy, Component, signal, viewChild } from '@angular/core';
import { TestBed, type ComponentFixture } from '@angular/core/testing';
import type { DocxBrand } from '@docx-editor.dev/core/contracts/editor';
import {
  blankDocumentBytes,
  brandDocumentBytes,
  runToolbarCommand,
  toolbarCommandState,
  type DocxEditorInstance,
} from '@docx-editor.dev/core/editor';
import {
  canonicalOoxmlFingerprint,
  readOoxmlPackage,
  diffSemanticDigests,
  semanticDigest,
  type OoxmlPackage,
} from '@docx-editor.dev/core/store';
import {
  PNG_1X1,
  bytesBrandTags,
  bytesXml,
  headerDocx,
  packageBrandTags,
} from '../../testing/brand';
import { afterEach, beforeEach, describe, expect, test } from 'vitest';
import { configureZoneless, engineOf, settle } from '../../testing/harness';
import { DocxEditorContentComponent } from '../content.component';
import { DocxEditorRootDirective, type DocxEditorRootMode } from '../root.directive';
import { DocxEditorViewportComponent } from '../viewport.component';

const BRAND: DocxBrand = {
  id: 'aurora',
  name: 'Clínica Aurora',
  colors: { primary: '1F3A5F', hyperlink: '0563C1' },
  fonts: { headings: 'Cambria', body: 'Arial' },
  header: { lines: ['Clínica Aurora', 'Rua das Flores, 100'], rule: true },
  footer: { lines: ['Atendimento'], pageNumber: 'page-of-pages' },
};

@Component({
  selector: 'spec-brand-root',
  imports: [DocxEditorRootDirective, DocxEditorViewportComponent, DocxEditorContentComponent],
  changeDetection: ChangeDetectionStrategy.OnPush,
  template: `<ng-container docxEditorRoot [document]="bytes()" [mode]="mode()">
    <docx-editor-viewport><docx-editor-content /></docx-editor-viewport>
  </ng-container>`,
})
class BrandHostComponent {
  readonly bytes = signal<Uint8Array>(blankDocumentBytes());
  readonly mode = signal<DocxEditorRootMode | undefined>(undefined);
  readonly root = viewChild.required(DocxEditorRootDirective);

  editor(): DocxEditorInstance {
    return engineOf(this.root().context.editor());
  }
}

async function mount(
  setup: (host: BrandHostComponent) => void = () => {}
): Promise<{ fixture: ComponentFixture<BrandHostComponent>; editor: () => DocxEditorInstance }> {
  const fixture = TestBed.createComponent(BrandHostComponent);
  setup(fixture.componentInstance);
  document.body.append(fixture.nativeElement);
  await settle(fixture);
  return { fixture, editor: () => fixture.componentInstance.editor() };
}

/** Each part of the editor's current package, by name, as its canonical fingerprint. */
function packageFingerprint(editor: DocxEditorInstance): Record<string, string> {
  const pkg = editor.surface!.session.currentPackage();
  const parts: Record<string, string> = {};
  for (const [name, part] of pkg.parts) parts[name] = canonicalOoxmlFingerprint(part);
  return parts;
}

/** The brand content control tags in a package's header and footer parts. */
function brandTags(bytes: Uint8Array): string[] {
  const read = readOoxmlPackage(bytes);
  if (!read.ok) throw new Error('unreadable package');
  const tags: string[] = [];
  for (const [name, part] of read.package.parts) {
    if (!/^\/?word\/(header|footer)\d*\.xml$/u.test(name)) continue;
    const xml = canonicalOoxmlFingerprint(part);
    for (const match of xml.matchAll(/docx-brand:[a-z0-9-]+/gu)) tags.push(match[0]);
  }
  return tags;
}

beforeEach(() => configureZoneless());
afterEach(() => document.body.replaceChildren());

describe('the applyBrand command', () => {
  test('it applies a brand, and one undo restores the earlier package', async () => {
    const { fixture, editor } = await mount();
    const before = packageFingerprint(editor());

    expect(editor().exec({ type: 'applyBrand', brand: BRAND })).toEqual({
      ok: true,
      changed: true,
    });
    const after = packageFingerprint(editor());
    expect(after).not.toEqual(before);
    expect(Object.keys(after).some((name) => /theme1\.xml$/u.test(name))).toBe(true);

    editor().exec({ type: 'undo' });
    expect(packageFingerprint(editor())).toEqual(before);
    fixture.destroy();
  });

  test('null on a document without a brand changes nothing', async () => {
    const { fixture, editor } = await mount();
    expect(editor().exec({ type: 'applyBrand', brand: null })).toEqual({
      ok: true,
      changed: false,
    });
    fixture.destroy();
  });

  test('a bad color refuses the brand and changes nothing', async () => {
    const { fixture, editor } = await mount();
    const before = packageFingerprint(editor());
    const result = editor().exec({
      type: 'applyBrand',
      brand: { ...BRAND, colors: { primary: 'red; }' } },
    });
    expect(result).toMatchObject({ ok: false, code: 'invalidArgs' });
    expect(packageFingerprint(editor())).toEqual(before);
    fixture.destroy();
  });

  test('view mode refuses the brand', async () => {
    const { fixture, editor } = await mount((host) => host.mode.set('view'));
    const before = packageFingerprint(editor());
    const result = editor().exec({ type: 'applyBrand', brand: BRAND });
    expect(result.ok).toBe(false);
    expect(packageFingerprint(editor())).toEqual(before);
    fixture.destroy();
  });
});

describe('brandDocumentBytes', () => {
  test('the result opens with the brand and no undo step', async () => {
    const branded = brandDocumentBytes(blankDocumentBytes(), BRAND, 'blank');
    if (!branded.ok) throw new Error(branded.reason);
    expect(branded.applied).toBe(true);
    expect(brandTags(branded.bytes)).toEqual(['docx-brand:aurora', 'docx-brand:aurora']);

    const { fixture, editor } = await mount((host) => host.bytes.set(branded.bytes));
    expect(editor().snapshot().canUndo).toBe(false);
    fixture.destroy();
  });

  test("'blank' keeps the brand of a branded document, and 'open' replaces it", () => {
    const first = brandDocumentBytes(blankDocumentBytes(), BRAND, 'open');
    if (!first.ok) throw new Error(first.reason);
    const other: DocxBrand = { ...BRAND, id: 'horizonte', name: 'Construtora Horizonte' };

    const kept = brandDocumentBytes(first.bytes, other, 'blank');
    expect(kept).toEqual({ ok: true, bytes: first.bytes, applied: false });

    const replaced = brandDocumentBytes(first.bytes, other, 'open');
    if (!replaced.ok) throw new Error(replaced.reason);
    expect(brandTags(replaced.bytes)).toEqual(['docx-brand:horizonte', 'docx-brand:horizonte']);
  });

  test("'manual' and a null brand return the same bytes", () => {
    const bytes = blankDocumentBytes();
    expect(brandDocumentBytes(bytes, BRAND, 'manual')).toEqual({ ok: true, bytes, applied: false });
    expect(brandDocumentBytes(bytes, null, 'open')).toEqual({ ok: true, bytes, applied: false });
  });

  test('a bad brand is refused', () => {
    const result = brandDocumentBytes(
      blankDocumentBytes(),
      { ...BRAND, fonts: { headings: '', body: 'Arial' } },
      'open'
    );
    expect(result).toMatchObject({ ok: false, code: 'invalidArgs' });
  });
});

describe('locked brand content', () => {
  /** Open branded bytes, edit the header, and put the caret in the first brand line. */
  async function editBrandHeader(brand: DocxBrand) {
    const branded = brandDocumentBytes(blankDocumentBytes(), brand, 'open');
    if (!branded.ok) throw new Error(branded.reason);
    const view = await mount((host) => host.bytes.set(branded.bytes));
    expect(view.editor().exec({ type: 'editHeaderFooter', position: 'header' }).ok).toBe(true);
    await settle(view.fixture, 2);
    const surface = view.editor().surface!;
    const paragraphId = surface.state().selection.head.paragraphId;
    surface.setSelection({ anchor: { paragraphId, offset: 3 }, head: { paragraphId, offset: 3 } });
    return view;
  }

  test('typing and deleting in locked brand text change nothing', async () => {
    const { fixture, editor } = await editBrandHeader(BRAND);
    const before = packageFingerprint(editor());
    // A refused edit reports no change and names the lock.
    expect(editor().exec({ type: 'insertText', text: 'X' })).toEqual({ ok: true, changed: false });
    expect(editor().surface!.state().lastRejection).toBe('this content is locked');
    const surface = editor().surface!;
    surface.deleteBackward();
    surface.deleteForward();
    surface.deleteWordBackward();
    const paragraphId = surface.state().selection.head.paragraphId;
    expect(paragraphId).toMatch(/^\/word\/header\d*\.xml#/u);
    surface.setSelection({ anchor: { paragraphId, offset: 1 }, head: { paragraphId, offset: 5 } });
    surface.deleteSelection();
    expect(packageFingerprint(editor())).toEqual(before);
    fixture.destroy();
  });

  test('a brand with locked: false can be edited', async () => {
    const { fixture, editor } = await editBrandHeader({ ...BRAND, locked: false });
    const before = packageFingerprint(editor());
    expect(editor().exec({ type: 'insertText', text: 'X' })).toMatchObject({ ok: true });
    expect(packageFingerprint(editor())).not.toEqual(before);
    fixture.destroy();
  });
});

describe('the design.brand control', () => {
  const OTHER: DocxBrand = { ...BRAND, id: 'horizonte', name: 'Construtora Horizonte' };

  test('it is disabled with a reason while no brand list is registered', async () => {
    const { fixture, editor } = await mount();
    const state = toolbarCommandState(editor(), 'design.brand');
    expect(state).toMatchObject({
      enabled: false,
      disabledReason: 'No client brands are available.',
    });
    const empty = editor().setBrandChrome({ brands: [] });
    expect(toolbarCommandState(editor(), 'design.brand').enabled).toBe(false);
    empty();
    fixture.destroy();
  });

  test('a pick applies the brand, an unknown id is refused, and none removes it', async () => {
    const { fixture, editor } = await mount();
    const dispose = editor().setBrandChrome({ brands: [BRAND, OTHER] });
    expect(toolbarCommandState(editor(), 'design.brand')).toMatchObject({ enabled: true });
    expect(toolbarCommandState(editor(), 'design.brand').value).toBeUndefined();

    expect(runToolbarCommand(editor(), 'design.brand', 'horizonte')).toEqual({
      ok: true,
      changed: true,
    });
    expect(toolbarCommandState(editor(), 'design.brand').value).toBe('horizonte');

    const before = packageFingerprint(editor());
    expect(runToolbarCommand(editor(), 'design.brand', 'x')).toMatchObject({
      ok: false,
      code: 'notFound',
    });
    expect(packageFingerprint(editor())).toEqual(before);

    expect(runToolbarCommand(editor(), 'design.brand', '')).toEqual({ ok: true, changed: true });
    expect(toolbarCommandState(editor(), 'design.brand').value).toBeUndefined();

    dispose();
    expect(toolbarCommandState(editor(), 'design.brand').enabled).toBe(false);
    fixture.destroy();
  });

  test('it is disabled with the engine reason in view mode', async () => {
    const { fixture, editor } = await mount((host) => host.mode.set('view'));
    editor().setBrandChrome({ brands: [BRAND] });
    const state = toolbarCommandState(editor(), 'design.brand');
    expect(state.enabled).toBe(false);
    const engine = editor().can({ type: 'applyBrand', brand: null });
    expect(engine.ok).toBe(false);
    expect(state.disabledReason).toBe(engine.ok ? null : engine.reason);
    expect(runToolbarCommand(editor(), 'design.brand', 'aurora').ok).toBe(false);
    fixture.destroy();
  });
});

describe('the document-brand scenarios', () => {
  /** The package of `bytes`. */
  function packageOf(bytes: Uint8Array): OoxmlPackage {
    const read = readOoxmlPackage(bytes);
    if (!read.ok) throw new Error('unreadable package');
    return read.package;
  }

  function apply(bytes: Uint8Array, brand: DocxBrand): Uint8Array {
    const result = brandDocumentBytes(bytes, brand, 'open');
    if (!result.ok) throw new Error(result.reason);
    return result.bytes;
  }

  const xmlOf = bytesXml;

  test('body text and headings take the brand fonts and colors', () => {
    const bytes = apply(blankDocumentBytes(), BRAND);
    const styles = xmlOf(bytes, /styles\.xml$/u);
    expect(styles).toMatch(/docDefaults[\s\S]*Arial/u);
    const heading = /styleId="Heading1"[\s\S]*?<\/w:style>/u.exec(styles)?.[0] ?? '';
    expect(heading).toContain('Cambria');
    expect(heading).toContain('1F3A5F');
  });

  test('the theme part is created and saved with accent1 equal to the primary color', async () => {
    const { fixture, editor } = await mount((host) =>
      host.bytes.set(apply(blankDocumentBytes(), BRAND))
    );
    const saved = new Uint8Array(await editor().save());
    const theme = xmlOf(saved, /theme\/theme1\.xml$/u);
    expect(theme).toMatch(/accent1>[\s\S]*?1F3A5F/u);
    fixture.destroy();
  });

  test('user header content stays after the brand content', () => {
    const bytes = apply(headerDocx('Confidencial'), BRAND);
    const header = xmlOf(bytes, /header1\.xml$/u);
    const brandAt = header.indexOf('docx-brand:aurora');
    expect(brandAt).toBeGreaterThanOrEqual(0);
    expect(header.indexOf('Confidencial')).toBeGreaterThan(brandAt);
  });

  test('a page-of-pages footer writes the PAGE and NUMPAGES fields', () => {
    const footer = xmlOf(apply(blankDocumentBytes(), BRAND), /footer\d*\.xml$/u);
    expect(footer).toMatch(/\bPAGE\b/u);
    expect(footer).toMatch(/\bNUMPAGES\b/u);
  });

  test('the logo is one media part, at its size, right-aligned, with alternative text', () => {
    const bytes = apply(blankDocumentBytes(), {
      ...BRAND,
      logo: {
        data: PNG_1X1,
        widthPt: 120,
        heightPt: 40,
        placement: 'header-right',
        altText: 'Aurora',
      },
    });
    const media = [...packageOf(bytes).partBytes.keys()].filter((name) =>
      /word\/media\//u.test(name)
    );
    expect(media).toHaveLength(1);
    const header = xmlOf(bytes, /header\d*\.xml$/u);
    // 120 pt and 40 pt in EMU.
    expect(header).toContain('cx="1524000"');
    expect(header).toContain('cy="508000"');
    expect(header).toContain('Aurora');
    // With header text, the logo goes after a right tab stop at the content width (design D4).
    expect(header).toMatch(
      /<w:tab w:pos="\d+" w:val="right"\/>[\s\S]*?<w:tab\/>[\s\S]*?<w:drawing/u
    );
  });

  test('a logo that is not an image refuses the brand', () => {
    const svg = new TextEncoder().encode('<svg xmlns="http://www.w3.org/2000/svg"/>');
    const result = brandDocumentBytes(
      blankDocumentBytes(),
      { ...BRAND, logo: { data: svg, widthPt: 10, heightPt: 10 } },
      'open'
    );
    expect(result).toMatchObject({ ok: false, code: 'invalidArgs' });
  });

  test('brand B replaces brand A and keeps the user paragraph', () => {
    const other: DocxBrand = { ...BRAND, id: 'horizonte', name: 'Construtora Horizonte' };
    const bytes = apply(apply(headerDocx('Confidencial'), BRAND), other);
    expect(bytesBrandTags(bytes)).toEqual(['docx-brand:horizonte', 'docx-brand:horizonte']);
    expect(xmlOf(bytes, /header1\.xml$/u)).toContain('Confidencial');
  });

  test('null removes the brand content and keeps the theme', async () => {
    const { fixture, editor } = await mount((host) =>
      host.bytes.set(apply(blankDocumentBytes(), BRAND))
    );
    expect(editor().exec({ type: 'applyBrand', brand: null })).toEqual({ ok: true, changed: true });
    expect(packageBrandTags(editor().surface!.session.currentPackage())).toEqual([]);
    const saved = new Uint8Array(await editor().save());
    expect(xmlOf(saved, /theme\/theme1\.xml$/u)).toMatch(/accent1>[\s\S]*?1F3A5F/u);
    fixture.destroy();
  });

  test('save and open keep the semantic digest, and the brand can be replaced again', async () => {
    const first = await mount((host) => host.bytes.set(apply(blankDocumentBytes(), BRAND)));
    const saved = new Uint8Array(await first.editor().save());
    first.fixture.destroy();
    const { fixture, editor } = await mount((host) => host.bytes.set(saved));
    const again = new Uint8Array(await editor().save());
    expect(
      diffSemanticDigests(
        semanticDigest(packageOf(saved).parts.values()),
        semanticDigest(packageOf(again).parts.values())
      )
    ).toEqual([]);
    expect(bytesBrandTags(again)).toEqual(['docx-brand:aurora', 'docx-brand:aurora']);
    const other: DocxBrand = { ...BRAND, id: 'horizonte', name: 'Construtora Horizonte' };
    expect(bytesBrandTags(apply(saved, other))).toEqual([
      'docx-brand:horizonte',
      'docx-brand:horizonte',
    ]);
    fixture.destroy();
  });
});
