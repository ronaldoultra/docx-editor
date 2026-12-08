// `<docx-report-designer>` forwards the `<docx-editor>` inputs and outputs
// (`angular-report-designer`: "Designer forwards the editor inputs" and "Editor parity is
// checked"; `report-designer-editor-parity` design D3).
import {
  ChangeDetectionStrategy,
  Component,
  reflectComponentType,
  signal,
  viewChild,
} from '@angular/core';
import { TestBed, type ComponentFixture } from '@angular/core/testing';
import type { DocxEditorInstance, FontResolver } from '@docx-editor.dev/core/editor';
import { serializeOoxmlPart } from '@docx-editor.dev/core/store';
import { afterEach, beforeEach, describe, expect, test } from 'vitest';
import { docx, paragraph } from '../../testing/docx';
import { configureZoneless, engineOf, settle } from '../../testing/harness';
import { DocxEditorComponent, type DocxEditorMenuOptions } from '../docx-editor.component';
import type { DocxEditorFonts } from '../root.directive';
import { DocxReportDesignerComponent } from './report-designer.component';

/**
 * The `<docx-editor>` inputs and outputs that the designer does not forward, with the reason.
 * A new entry needs a reason in review.
 */
const EXCLUSIONS: Readonly<Record<string, string>> = {
  document: 'The designer opens `template`.',
  template: 'The designer fills only in preview, with `sampleData` and `schema`.',
  reportData: 'The designer fills only in preview, with `sampleData` and `schema`.',
  reportSchema: 'The designer fills only in preview, with `sampleData` and `schema`.',
  reportOptions: 'The designer fills only in preview, with `sampleData` and `schema`.',
  reportFilled: 'The designer fills only in preview, with `sampleData` and `schema`.',
  reportFailed: 'The designer fills only in preview, with `sampleData` and `schema`.',
  mode: 'Design view is always `edit`, and preview is always `view`.',
  chrome: 'The designer needs the chrome for its panes.',
};

const SOURCE = docx(paragraph('hello world'));

@Component({
  selector: 'spec-report-designer-parity-host',
  imports: [DocxReportDesignerComponent],
  changeDetection: ChangeDetectionStrategy.OnPush,
  template: `<docx-report-designer
    [template]="template()"
    [fonts]="fonts()"
    [author]="author()"
    [menu]="menu()"
    (ready)="readies.push($event)"
  />`,
})
class ParityHost {
  readonly template = signal<Uint8Array | undefined>(SOURCE);
  readonly fonts = signal<DocxEditorFonts | undefined>(undefined);
  readonly author = signal<string | undefined>(undefined);
  readonly menu = signal<boolean | DocxEditorMenuOptions>(true);
  readonly readies: unknown[] = [];
  readonly designer = viewChild.required(DocxReportDesignerComponent);
}

async function mount(
  setup: (host: ParityHost) => void = () => {}
): Promise<{ fixture: ComponentFixture<ParityHost>; host: ParityHost }> {
  const fixture = TestBed.createComponent(ParityHost);
  setup(fixture.componentInstance);
  document.body.append(fixture.nativeElement as HTMLElement);
  await settle(fixture);
  return { fixture, host: fixture.componentInstance };
}

function inner(host: ParityHost): DocxEditorComponent {
  return (host.designer() as unknown as { editorRef(): DocxEditorComponent }).editorRef();
}

function engine(host: ParityHost): DocxEditorInstance {
  return engineOf(inner(host).getEditor());
}

/** A resolver that records each request under `name` and supplies nothing. */
function resolver(name: string, calls: string[]): FontResolver {
  return async () => {
    calls.push(name);
    return undefined;
  };
}

function select(editor: DocxEditorInstance, start: number, end: number): void {
  const paragraphId = editor.surface!.session.paragraphIds()[0]!;
  editor.surface!.setSelection({
    anchor: { paragraphId, offset: start },
    head: { paragraphId, offset: end },
  });
}

/** The template names of the inputs and outputs of a component. */
function members(type: Parameters<typeof reflectComponentType>[0]) {
  const mirror = reflectComponentType(type)!;
  return {
    inputs: new Map(mirror.inputs.map((input) => [input.templateName, input.propName])),
    outputs: new Map(mirror.outputs.map((output) => [output.templateName, output.propName])),
  };
}

describe('docx-report-designer forwarded inputs', () => {
  beforeEach(() => configureZoneless());
  afterEach(() => document.body.replaceChildren());

  test('host fonts reach the design editor, and a new value keeps its engine', async () => {
    const calls: string[] = [];
    const { fixture, host } = await mount((h) => h.fonts.set(resolver('first', calls)));
    await settle(fixture);
    const editor = engine(host);
    expect(inner(host).fonts()).toBe(host.fonts());
    expect(calls).toContain('first');

    host.fonts.set(resolver('second', calls));
    await settle(fixture, 8);
    expect(engine(host)).toBe(editor);
    expect(calls).toContain('second');
    fixture.destroy();
  });

  test('a tracked change in the template has the author of the designer', async () => {
    const { fixture, host } = await mount((h) => h.author.set('Template Author'));
    const editor = engine(host);
    expect(editor.getConfiguredAuthor()).toBe('Template Author');
    select(editor, 0, 1);
    expect(editor.exec({ type: 'proposeReplacement', replaceWith: 'X' })).toMatchObject({
      ok: true,
      changed: true,
    });
    const xml = serializeOoxmlPart(editor.surface!.session.part());
    expect(xml).toMatch(/w:author="Template Author"/);
    expect(xml).not.toMatch(/w:author="(?!Template Author)/);
    fixture.destroy();
  });

  test('outputs of the design editor emit from the designer', async () => {
    const { fixture, host } = await mount();
    expect(host.readies).toHaveLength(1);
    fixture.destroy();
  });

  test('menu false removes the menu bar, and a host saveHandler replaces save()', async () => {
    let saves = 0;
    const { fixture, host } = await mount((h) => h.menu.set({ saveHandler: () => (saves += 1) }));
    const options = (
      host.designer() as unknown as { menuOptions(): DocxEditorMenuOptions }
    ).menuOptions();
    options.saveHandler?.();
    expect(saves).toBe(1);

    host.menu.set(false);
    await settle(fixture);
    expect(inner(host).menu()).toBeNull();
    fixture.destroy();
  });
});

describe('docx-report-designer parity with docx-editor', () => {
  const editor = members(DocxEditorComponent);
  const designer = members(DocxReportDesignerComponent);

  test('each docx-editor input is forwarded with the same name, or is excluded', () => {
    const missing = [...editor.inputs.keys()].filter(
      (name) => !designer.inputs.has(name) && !(name in EXCLUSIONS)
    );
    expect(missing).toEqual([]);
  });

  test('each docx-editor output is forwarded with the same name, or is excluded', () => {
    const missing = [...editor.outputs.keys()].filter(
      (name) => !designer.outputs.has(name) && !(name in EXCLUSIONS)
    );
    expect(missing).toEqual([]);
  });

  test('a forwarded input keeps the property name of docx-editor', () => {
    const renamed = [...editor.inputs]
      .filter(([name]) => !(name in EXCLUSIONS))
      .filter(([name, prop]) => designer.inputs.get(name) !== prop);
    expect(renamed).toEqual([]);
  });

  test('each exclusion names a docx-editor member and gives a reason', () => {
    for (const [name, reason] of Object.entries(EXCLUSIONS)) {
      expect(editor.inputs.has(name) || editor.outputs.has(name), name).toBe(true);
      expect(reason.length, name).toBeGreaterThan(0);
    }
  });
});
