// Adapter rules of `<docx-report-designer>` (`angular-report-designer`: "Zoneless host", and the
// rule that the template lane loads only when the designer is created).
import { ChangeDetectionStrategy, Component, signal, viewChild } from '@angular/core';
import { TestBed, type ComponentFixture } from '@angular/core/testing';
import type { DocxEditorInstance } from '@docx-editor.dev/core/editor';
import { afterEach, beforeEach, describe, expect, test } from 'vitest';
import { docx } from '../../testing/docx';
import { configureZoneless, engineOf, settle } from '../../testing/harness';
import { DocxReportDesignerComponent } from './report-designer.component';

interface NodeFs {
  readFileSync(path: string, encoding: 'utf8'): string;
  readdirSync(path: string, options: { recursive: true }): string[];
}

/** `node:fs` loads at run time, where specs run in Node. */
async function nodeFs(): Promise<NodeFs> {
  return (await import(/* @vite-ignore */ ['node', 'fs'].join(':'))) as NodeFs;
}

/** The `src` folder of the Angular package. */
function angularSource(): string {
  const cwd = (globalThis as unknown as { process: { cwd(): string } }).process.cwd();
  const base = cwd.replaceAll('\\', '/').replace(/\/packages\/angular\/?$/, '');
  return `${base}/packages/angular/src`;
}

const PLAIN = docx('<w:p><w:r><w:t>Report for </w:t></w:r></w:p>');
const SCHEMA = { version: 1, fields: { company: { type: 'text' } } };

@Component({
  selector: 'spec-report-designer-zoneless-host',
  imports: [DocxReportDesignerComponent],
  changeDetection: ChangeDetectionStrategy.OnPush,
  template: `<docx-report-designer [template]="template()" [schema]="schema()" />`,
})
class ZonelessHost {
  readonly template = signal<Uint8Array>(PLAIN);
  readonly schema = signal<unknown>(SCHEMA);
  readonly designer = viewChild.required(DocxReportDesignerComponent);
}

async function waitFor(
  fixture: ComponentFixture<unknown>,
  condition: () => boolean,
  rounds = 40
): Promise<void> {
  for (let round = 0; round < rounds && !condition(); round += 1) await settle(fixture, 1);
  expect(condition()).toBe(true);
}

function structureRow(kind: string, path: string): HTMLElement | null {
  return document.querySelector<HTMLElement>(
    `[data-testid=docx-report-structure-pane] [role=treeitem][data-kind="${kind}"][data-path="${path}"]`
  );
}

const TEMPLATE_LANE = /['"]@docx-editor\.dev\/core\/template['"]/;
// Imports and exports of types only. TypeScript erases them, so they load nothing.
const TYPE_ONLY =
  /(?:import|export)\s+type\s+(?:\*\s+as\s+\w+|\{[^}]*\})\s+from\s+['"]@docx-editor\.dev\/core\/template['"]/g;
const LAZY_IMPORT = /\bimport\(\s*['"]@docx-editor\.dev\/core\/template['"]\s*\)/g;

describe('docx-report-designer adapter rules', () => {
  beforeEach(() => configureZoneless());
  afterEach(() => document.body.replaceChildren());

  test('a zoneless host inserts a field and sees it in the Structure pane', async () => {
    // The specs run without zone.js.
    expect((globalThis as { Zone?: unknown }).Zone).toBeUndefined();

    const fixture = TestBed.createComponent(ZonelessHost);
    document.body.append(fixture.nativeElement as HTMLElement);
    await settle(fixture);
    const host = fixture.componentInstance;
    await waitFor(
      fixture,
      () => host.designer().state.designer() !== null && host.designer().state.catalog() !== null
    );
    await settle(fixture);
    const editor = engineOf(
      (host.designer() as unknown as { root(): { context: { editor(): DocxEditorInstance } } })
        .root()
        .context.editor()
    );
    const surface = editor.surface!;
    const paragraphId = surface.session.paragraphIds()[0]!;
    const offset = 'Report'.length;
    surface.setSelection({ anchor: { paragraphId, offset }, head: { paragraphId, offset } });
    await settle(fixture);
    expect(structureRow('field', 'company')).toBeNull();

    document
      .querySelector<HTMLElement>(
        '[data-testid=docx-report-fields-pane] [role=treeitem][data-key="company"]'
      )!
      .click();
    // No manual change detection: the engine change alone must render the new row.
    await waitFor(fixture, () => structureRow('field', 'company') !== null);
    expect(structureRow('field', 'company')!.getAttribute('aria-level')).toBe('1');
  });

  test('only the designer and the report filler load the template lane, and only with import()', async () => {
    const fs = await nodeFs();
    const root = angularSource();
    const files = fs
      .readdirSync(root, { recursive: true })
      .map((file) => file.replaceAll('\\', '/'))
      .filter((file) => file.endsWith('.ts') && !file.endsWith('.spec.ts'));
    expect(files.length).toBeGreaterThan(0);

    const lazyLoaders: string[] = [];
    const staticLoaders: string[] = [];
    for (const file of files) {
      const source = fs.readFileSync(`${root}/${file}`, 'utf8');
      if (!TEMPLATE_LANE.test(source)) continue;
      const withoutTypes = source.replace(TYPE_ONLY, '');
      if (LAZY_IMPORT.test(withoutTypes)) lazyLoaders.push(file);
      LAZY_IMPORT.lastIndex = 0;
      if (TEMPLATE_LANE.test(withoutTypes.replace(LAZY_IMPORT, ''))) staticLoaders.push(file);
    }

    // A static import or re-export would load the lane in every host, with or without the
    // designer. The two lazy loaders run only when a designer or a report fill is created.
    expect(staticLoaders).toEqual([]);
    expect(lazyLoaders.sort()).toEqual([
      'lib/report-designer/report-designer-state.ts',
      'lib/report/report-filler.ts',
    ]);
  });
});
