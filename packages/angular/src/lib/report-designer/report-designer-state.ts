// The state of `<docx-report-designer>` (`report-template-designer` design D8 and D9): signals
// over the core designer facade of one editor.
//
// The component owns no editing state. The document lives in the engine; the outline, the scope
// at the caret, and the problems are read from the facade after each engine change. The schema
// is the one piece of state that the component holds: an immutable JSON object in a signal, so
// that each format change gives a new object and validation runs again with it.
//
// The template lane loads with `import()` when the designer is created, so a host that never
// renders the designer does not load `@docx-editor.dev/core/template`.

import {
  DestroyRef,
  NgZone,
  computed,
  effect,
  inject,
  linkedSignal,
  signal,
  untracked,
  type Signal,
  type WritableSignal,
} from '@angular/core';
import {
  createTemplateDesigner,
  type DocxEditorInstance,
  type EditorPointPosition,
  type SemanticSelection,
  type TemplateDesigner,
  type TemplateDesignerProblem,
  type TemplateDesignerResult,
  type TemplateDesignerValidation,
  type TemplateFieldBoxAt,
  type TemplateDropResult,
  type TemplateListTableInsert,
  type TemplateMarkerChange,
  type TemplateOutlineEntry,
  type TemplateSystemField,
  type TemplateSystemFieldRefusal,
} from '@docx-editor.dev/core/editor';
import type * as TemplateLane from '@docx-editor.dev/core/template';
import type { DrawingColumnGrid } from '@docx-editor.dev/core';
import type { TFunction } from '@docx-editor.dev/core/i18n';
import { snapOption, type DocxEditorSnapInput } from '../snap/snap-options';

/** The template lane module, as `import()` gives it. */
type TemplateModule = typeof TemplateLane;

/**
 * A template schema in its JSON form: the form that `fillTemplate` and `validateTemplate` read,
 * and that a host saves beside the template.
 *
 * @public
 */
export interface DocxReportSchemaJson {
  readonly version: 1;
  readonly locale?: string;
  /** The format of each data path, by schema key, such as `dias[].vendas[].TOTAL`. */
  readonly fields: Readonly<Record<string, DocxReportFieldDefinition>>;
}

/**
 * The format of one schema field, in its JSON form, such as
 * `{ "type": "currency", "currency": "BRL" }`.
 *
 * @public
 */
export type DocxReportFieldDefinition = Readonly<Record<string, unknown>>;

/**
 * What `save()` of `<docx-report-designer>` returns, and what `templateChange` emits.
 *
 * @public
 */
export interface DocxReportTemplateChange {
  /** The template DOCX bytes. They hold no design view label or bracket. */
  readonly template: Uint8Array;
  /** The schema: the formats set in the designer, and an inferred type for each used path. */
  readonly schema: DocxReportSchemaJson;
  /** The `error` problems of the saved template. A template with errors is still saved. */
  readonly problems: readonly TemplateLane.TemplateProblem[];
}

/** What the state reads from the component. */
export interface ReportDesignerSources {
  /** The engine of the designer's root, or null before it exists. */
  readonly editor: () => DocxEditorInstance | null;
  /** The change counter of the root: it moves after each engine change and selection change. */
  readonly revision: () => number;
  /** The `schema` input. */
  readonly schema: () => unknown;
  /** The `sampleData` input. */
  readonly sampleData: () => unknown;
  /** The active translation function. */
  readonly t: () => TFunction;
  /** The `snap` input, as the host gave it. */
  readonly snap: () => DocxEditorSnapInput;
  /** The `showGrid` input: the state of the **Grid** toggle. */
  readonly showGrid: () => boolean;
  /** True in design view, false while the preview shows. */
  readonly designView: () => boolean;
}

/**
 * The grid that design view shows when the `snap` input sets no column grid: 12 columns, a
 * 12 pt gutter, and an 18 pt row pitch.
 *
 * @internal
 */
export const DEFAULT_DESIGN_GRID: DrawingColumnGrid = Object.freeze({
  columns: 12,
  gutterPt: 12,
  rowPitchPt: 18,
});

const EMPTY_SCHEMA: DocxReportSchemaJson = Object.freeze({ version: 1, fields: Object.freeze({}) });

/** The control and label kinds that have a catalog entry, and so a schema format, of their own. */
export const VALUE_KINDS: ReadonlySet<string> = new Set(['field', 'keyword', 'image']);

/** A plain object with no prototype tricks: own enumerable keys only. */
function isPlainRecord(value: unknown): value is Record<string, unknown> {
  if (value === null || typeof value !== 'object' || Array.isArray(value)) return false;
  const proto = Object.getPrototypeOf(value) as unknown;
  return proto === Object.prototype || proto === null;
}

/** Keys that never become an object key of a copied schema. */
const FORBIDDEN_KEYS: ReadonlySet<string> = new Set(['__proto__', 'constructor', 'prototype']);

/**
 * The schema input as a JSON schema object. A value that is not a schema object gives the empty
 * schema; validation then reports the entries it refuses.
 */
export function schemaJsonOf(value: unknown): DocxReportSchemaJson {
  if (!isPlainRecord(value)) return EMPTY_SCHEMA;
  const fields: Record<string, DocxReportFieldDefinition> = Object.create(null) as Record<
    string,
    DocxReportFieldDefinition
  >;
  const source = value['fields'];
  if (isPlainRecord(source)) {
    for (const key of Object.keys(source)) {
      const definition = source[key];
      // Kept as given, even when malformed: validation reports it, and the host's schema
      // loses no entry.
      if (FORBIDDEN_KEYS.has(key) || !isPlainRecord(definition)) continue;
      fields[key] = definition as DocxReportFieldDefinition;
    }
  }
  const locale = value['locale'];
  return Object.freeze({
    version: 1,
    ...(typeof locale === 'string' ? { locale } : {}),
    fields: Object.freeze({ ...fields }),
  });
}

/** The catalog key of a written marker path at its scope, such as `dias[].vendas[].TOTAL`. */
export function catalogKeyOfEntry(entry: Pick<TemplateOutlineEntry, 'path' | 'scope'>): string {
  if (entry.path.startsWith('$.')) return entry.path.slice(2);
  return entry.scope === '' ? entry.path : `${entry.scope}.${entry.path}`;
}

/**
 * The state of one report designer. Create it in an injection context: it runs effects, and it
 * cancels the pending validation when the component goes away.
 */
export class ReportDesignerState {
  private readonly zone = inject(NgZone);
  private readonly templateModule = signal<TemplateModule | null>(null);
  private readonly designerSignal = signal<TemplateDesigner | null>(null);
  private readonly validationSignal = signal<TemplateDesignerValidation | null>(null);
  private designedSurface: unknown = null;
  private griddedSurface: unknown = null;
  private griddedValue: DrawingColumnGrid | null = null;
  private destroyed = false;

  /** The core designer facade, or null until the template lane loaded and the engine exists. */
  readonly designer: Signal<TemplateDesigner | null> = this.designerSignal.asReadonly();

  /**
   * The schema that the designer edits: the `schema` input, until the person changes a format.
   * A new `schema` input reference replaces it.
   */
  readonly schema: WritableSignal<DocxReportSchemaJson>;

  /** The schema as the template lane reads it, or null before the lane loads. */
  readonly schemaRead: Signal<TemplateLane.TemplateSchemaRead | null>;

  /** The field catalog of the schema and the sample data. Null before the lane loads. */
  readonly catalog: Signal<TemplateLane.TemplateFieldCatalog | null>;

  /** The marker outline of the open document, refreshed after each engine change. */
  readonly markers: Signal<readonly TemplateOutlineEntry[]>;

  /** The list scope at the caret, such as `dias[].vendas[]`, or `''` at the root. */
  readonly scope: Signal<string>;

  /** The marker at the caret: the innermost one that holds it, or null. */
  readonly markerAtCaret: Signal<TemplateOutlineEntry | null>;

  /**
   * Why each page field cannot go at the caret, or null when it can: a page field goes only in a
   * header or a footer. The issue time goes in every story, so it is never listed here.
   */
  readonly pageFieldRefusal: Signal<TemplateSystemFieldRefusal | null>;

  /** The pattern of the issue time when the schema has no `@now` key. `''` before the lane loads. */
  readonly defaultIssuedAtPattern: Signal<string>;

  /**
   * True while the **Insert list table** dialog is open. The `report.insertListTable` control
   * opens it; the dialog closes it.
   */
  readonly listTableOpen: WritableSignal<boolean> = signal(false);

  /**
   * The catalog key of the list that the **Insert list table** dialog chooses when it opens, or
   * null for the first list. A list drop sets it; the dialog clears it when it closes.
   */
  readonly listTableInitialList: WritableSignal<string | null> = signal(null);

  /** The latest live validation, or null before the first one completes. */
  readonly validation: Signal<TemplateDesignerValidation | null> =
    this.validationSignal.asReadonly();

  /** True when the `snap` input is `false`: no grid shows, and the **Grid** toggle is disabled. */
  readonly snapOff: Signal<boolean>;

  /**
   * The grid while the **Grid** toggle is on, in either view: the `columnGrid` of the `snap`
   * input, or `DEFAULT_DESIGN_GRID`. Null when the toggle is off or `snap` is `false`.
   */
  readonly toggledGrid: Signal<DrawingColumnGrid | null>;

  /** The grid that the design pages paint: `toggledGrid` in design view, null in preview. */
  readonly shownGrid: Signal<DrawingColumnGrid | null>;

  /**
   * The `snap` value of the design editor. While the toggle is on, it is the host value with
   * `columnGrid` set to the grid, so what shows is what snaps. Otherwise it is the host value
   * unchanged.
   */
  readonly effectiveSnap: Signal<DocxEditorSnapInput>;

  constructor(private readonly sources: ReportDesignerSources) {
    // A new `schema` input reference replaces the edited schema.
    this.schema = linkedSignal(() => schemaJsonOf(sources.schema()));

    this.schemaRead = computed(() => {
      const template = this.templateModule();
      return template ? template.readTemplateSchema(this.schema()) : null;
    });
    this.catalog = computed(() => {
      const template = this.templateModule();
      if (!template) return null;
      return template.fieldCatalog(this.schemaRead()?.schema ?? null, sources.sampleData());
    });
    this.markers = computed(() => {
      sources.revision();
      const designer = this.designerSignal();
      return designer ? untracked(() => designer.templateMarkers()) : [];
    });
    this.scope = computed(() => {
      sources.revision();
      const designer = this.designerSignal();
      return designer ? untracked(() => designer.scopeAt()) : '';
    });
    this.markerAtCaret = computed(() => {
      sources.revision();
      const designer = this.designerSignal();
      return designer ? untracked(() => designer.markerAt()) : null;
    });

    this.pageFieldRefusal = computed(() => {
      sources.revision();
      const designer = this.designerSignal();
      if (!designer) return null;
      const refusal = untracked(() => designer.systemFieldRefusal('page'));
      // A range selection is no reason to show the entry as unavailable: a click places the
      // caret first.
      return refusal?.code === 'not-collapsed' ? null : refusal;
    });
    this.defaultIssuedAtPattern = computed(
      () => this.templateModule()?.DEFAULT_ISSUED_AT_PATTERN ?? ''
    );

    this.snapOff = computed(() => snapOption(sources.snap()) === null);
    this.toggledGrid = computed(() => {
      if (!sources.showGrid()) return null;
      const snap = snapOption(sources.snap());
      return snap ? (snap.columnGrid ?? DEFAULT_DESIGN_GRID) : null;
    });
    this.shownGrid = computed(() => (sources.designView() ? this.toggledGrid() : null));
    this.effectiveSnap = computed(() => {
      const snap = sources.snap();
      const grid = this.toggledGrid();
      if (!grid) return snap;
      return { ...(snap !== null && typeof snap === 'object' ? snap : {}), columnGrid: grid };
    });

    void import('@docx-editor.dev/core/template').then((template) => {
      if (!this.destroyed) this.templateModule.set(template);
    });

    effect(() => this.createDesigner(sources.editor()));
    // The `report.*` controls are enabled only while a designer chrome is registered. A press of
    // `report.insertListTable` opens the dialog.
    effect((onCleanup) => {
      const editor = sources.editor();
      if (!editor) return;
      const dispose = this.zone.runOutsideAngular(() =>
        editor.setReportChrome({
          onRequest: (slot) => {
            if (slot === 'report.insertListTable')
              this.zone.run(() => this.listTableOpen.set(true));
          },
        })
      );
      onCleanup(dispose);
    });
    // The design view and typed fields belong to a surface. A new document can bring a new
    // surface, so they are set again whenever the surface changes. With typed fields on, a
    // `{{ path }}` keyword that the person types becomes a field.
    effect(() => {
      sources.revision();
      const designer = this.designerSignal();
      const surface = sources.editor()?.surface ?? null;
      if (!designer || !surface || surface === this.designedSurface) return;
      this.designedSurface = surface;
      this.zone.runOutsideAngular(() => {
        designer.setDesignView(true);
        designer.setTypedFields(true);
      });
    });
    // The grid also belongs to a surface: it is set again on a new surface, and after each
    // change of the shown grid. A change repaints and does not touch the document.
    effect(() => {
      sources.revision();
      const designer = this.designerSignal();
      const surface = sources.editor()?.surface ?? null;
      const grid = this.shownGrid();
      if (!designer || !surface) return;
      if (surface === this.griddedSurface && grid === this.griddedValue) return;
      this.griddedSurface = surface;
      this.griddedValue = grid;
      this.zone.runOutsideAngular(() => designer.setDesignGrid(grid));
    });
    // Live validation: after each change of the document or the schema. The facade waits for
    // a quiet time and drops a stale result.
    effect(() => {
      sources.revision();
      const designer = this.designerSignal();
      const schema = this.fillSchema();
      if (!designer) return;
      void this.zone
        .runOutsideAngular(() => designer.validateOpenTemplate(schema))
        .then((result) => {
          if (result && !this.destroyed) this.zone.run(() => this.validationSignal.set(result));
        });
    });

    inject(DestroyRef).onDestroy(() => {
      this.destroyed = true;
      untracked(this.designerSignal)?.cancelValidation();
    });
  }

  /**
   * The schema that validation and the preview fill read: the edited schema, or `undefined` when
   * it has no field. A schema with no field is not matched, so a template without a schema does
   * not report each marker as an unknown field.
   */
  fillSchema(): DocxReportSchemaJson | undefined {
    const current = this.schema();
    return Object.keys(current.fields).length === 0 ? undefined : current;
  }

  /**
   * Insert a field or aggregate marker for a catalog key at the caret, or at `at` when given
   * (a drop), or wrap the selection as a list or an image. On success the keyboard focus goes
   * back to the document. A refusal changes nothing, and keeps the previous selection.
   */
  placeMarker(
    kind: 'field' | 'list' | 'image' | TemplateLane.TemplateAggregateKind,
    key: string,
    at?: EditorPointPosition
  ): TemplateDesignerResult {
    const designer = this.designerSignal();
    if (!designer) return { ok: false, code: 'no-document', reason: 'no document is open' };
    const result = this.zone.runOutsideAngular(() =>
      kind === 'list' || kind === 'image'
        ? designer.wrapTemplateMarker({ kind, path: kind === 'list' ? `${key}[]` : key })
        : designer.insertTemplateMarker({ kind, path: key }, at)
    );
    if (result.ok) this.focusDocument();
    return result;
  }

  /**
   * Insert a floating text box that holds a field for a catalog key, at a drop point and a
   * margin-relative place (`TemplateFieldBoxAt`), as one undo step. On success the keyboard focus
   * goes back to the document. A refusal changes nothing.
   */
  placeFieldBox(key: string, at: TemplateFieldBoxAt): TemplateDesignerResult {
    const designer = this.designerSignal();
    if (!designer) return { ok: false, code: 'no-document', reason: 'no document is open' };
    const result = this.zone.runOutsideAngular(() => designer.insertTemplateFieldBox(key, at));
    if (result.ok) this.focusDocument();
    return result;
  }

  /**
   * Move the caret to a drop position and open the **Insert list table** dialog with `list`
   * chosen. The designer drop check runs first; a refusal changes nothing.
   */
  openListTableAt(list: string, at: EditorPointPosition): TemplateDropResult {
    const designer = this.designerSignal();
    const surface = this.sources.editor()?.surface;
    if (!designer || !surface) {
      return { ok: false, code: 'no-document', reason: 'no document is open' };
    }
    const check = this.zone.runOutsideAngular(() =>
      designer.templateDropCheck({ key: list, kind: 'list' }, at)
    );
    if (!check.ok) return check;
    const caret = { paragraphId: at.paragraphId, offset: at.offset };
    this.zone.runOutsideAngular(() => {
      // Typing still in the buffer lands first, so the position names committed text.
      surface.flushPendingInput();
      surface.setSelection({ anchor: caret, head: caret });
    });
    this.listTableInitialList.set(list);
    this.listTableOpen.set(true);
    return check;
  }

  /**
   * Insert a system field at the caret: the issue time, the page number, or the total page count.
   * On success the keyboard focus goes back to the document. A refusal changes nothing.
   */
  placeSystemField(field: TemplateSystemField): TemplateDesignerResult {
    const designer = this.designerSignal();
    if (!designer) return { ok: false, code: 'no-document', reason: 'no document is open' };
    const result = this.zone.runOutsideAngular(() => designer.insertSystemField(field));
    if (result.ok) this.focusDocument();
    return result;
  }

  /**
   * Insert a list table at the caret, in one undo step. On success the keyboard focus goes back
   * to the document. A refusal changes nothing.
   */
  insertListTable(table: TemplateListTableInsert): TemplateDesignerResult {
    const designer = this.designerSignal();
    if (!designer) return { ok: false, code: 'no-document', reason: 'no document is open' };
    const result = this.zone.runOutsideAngular(() => designer.insertListTable(table));
    if (result.ok) this.focusDocument();
    return result;
  }

  /**
   * Select a marker of the outline in the document and move the keyboard focus there. False
   * when the marker holds no paragraph or no surface is mounted.
   */
  selectMarker(entry: TemplateOutlineEntry): boolean {
    return this.selectRange(entry.selection);
  }

  /**
   * Select the control or the keyword text of a validation problem and move the keyboard focus
   * there. False when the problem has no position, such as a schema problem, or no surface is
   * mounted.
   */
  selectProblem(problem: TemplateDesignerProblem): boolean {
    return this.selectRange(problem.selection);
  }

  /** Give a marker of the outline a new kind or written path, in one undo step. */
  retagMarker(entry: TemplateOutlineEntry, change: TemplateMarkerChange): TemplateDesignerResult {
    const designer = this.designerSignal();
    if (!designer) return { ok: false, code: 'no-document', reason: 'no document is open' };
    return this.zone.runOutsideAngular(() => designer.retagTemplateMarker(entry, change));
  }

  /** Remove a marker of the outline, in one undo step. A control's content stays. */
  removeMarker(entry: TemplateOutlineEntry): TemplateDesignerResult {
    const designer = this.designerSignal();
    if (!designer) return { ok: false, code: 'no-document', reason: 'no document is open' };
    return this.zone.runOutsideAngular(() => designer.removeTemplateMarker(entry));
  }

  private selectRange(selection: SemanticSelection | null): boolean {
    const surface = this.sources.editor()?.surface;
    if (!surface || !selection) return false;
    this.zone.runOutsideAngular(() => surface.setSelection(selection));
    this.focusDocument();
    return true;
  }

  /** Move the keyboard focus to the pages. */
  focusDocument(): void {
    const editor = this.sources.editor();
    if (editor) this.zone.runOutsideAngular(() => editor.focus());
  }

  /**
   * Set the format of one schema key, or remove it with `null`. The schema changes only when the
   * template lane reads the new schema with no problem; otherwise the problems come back and the
   * schema stays.
   */
  setFieldFormat(
    key: string,
    definition: DocxReportFieldDefinition | null
  ): readonly TemplateLane.TemplateSchemaProblem[] {
    if (FORBIDDEN_KEYS.has(key)) {
      return [{ code: 'invalid-schema', severity: 'error', path: key, detail: 'forbidden key' }];
    }
    const current = this.schema();
    const fields: Record<string, DocxReportFieldDefinition> = { ...current.fields };
    if (definition === null) delete fields[key];
    else fields[key] = Object.freeze({ ...definition });
    const next: DocxReportSchemaJson = Object.freeze({ ...current, fields: Object.freeze(fields) });
    const template = this.templateModule();
    if (template) {
      const problems = template
        .readTemplateSchema(next)
        .problems.filter((problem) => problem.path === key || problem.path === '');
      if (problems.length > 0) return problems;
    }
    this.schema.set(next);
    return [];
  }

  /**
   * The template bytes, the schema with an inferred type for each used path that has no format,
   * and the `error` problems of the saved template.
   */
  async save(): Promise<DocxReportTemplateChange> {
    const editor = this.sources.editor();
    if (!editor) throw new Error('docx-report-designer: no document is open.');
    const template = await this.loadTemplate();
    const bytes = new Uint8Array(await this.zone.runOutsideAngular(() => editor.save()));
    const schema = this.savedSchema(template);
    const validation = template.validateTemplate(bytes, schema);
    return {
      template: bytes,
      schema,
      problems: validation.problems.filter((problem) => problem.severity === 'error'),
    };
  }

  private savedSchema(template: TemplateModule): DocxReportSchemaJson {
    const current = this.schema();
    const inferred = template.inferSchema(untracked(this.sources.sampleData)).schema.fields;
    const fields: Record<string, DocxReportFieldDefinition> = { ...current.fields };
    const designer = this.designerSignal();
    const markers = designer ? designer.templateMarkers() : [];
    for (const marker of markers) {
      if (!VALUE_KINDS.has(marker.kind)) continue;
      const key = catalogKeyOfEntry(marker);
      if (FORBIDDEN_KEYS.has(key) || Object.hasOwn(fields, key)) continue;
      const definition = Object.hasOwn(inferred, key) ? inferred[key] : undefined;
      if (definition) fields[key] = definition;
    }
    return Object.freeze({ ...current, fields: Object.freeze(fields) });
  }

  private async loadTemplate(): Promise<TemplateModule> {
    const loaded = this.templateModule();
    if (loaded) return loaded;
    const template = await import('@docx-editor.dev/core/template');
    if (!this.destroyed) this.templateModule.set(template);
    return template;
  }

  private createDesigner(editor: DocxEditorInstance | null): void {
    untracked(() => this.designerSignal.set(null));
    this.designedSurface = null;
    this.griddedSurface = null;
    if (!editor) return;
    const t = (): TFunction => untracked(this.sources.t);
    void this.zone
      .runOutsideAngular(() =>
        createTemplateDesigner(editor, {
          // The issue time has a name of its own, not a kind and a path.
          title: (kind, path) =>
            kind === 'sys'
              ? t()('report.system.now')
              : t()('report.controlTitle', { kind: t()(`report.kinds.${kind}`), path }),
          designLabel: (kind, path) => {
            if (kind === 'sys') return t()('report.system.now');
            // A sum shows the sign Σ, which reads the same in every language.
            const kindText = kind === 'sum' ? 'Σ' : t()(`report.kinds.${kind}`);
            return path === '' ? kindText : t()('report.designLabel', { kind: kindText, path });
          },
          catalog: () => untracked(this.catalog),
        })
      )
      .then((designer) => {
        if (this.destroyed || this.sources.editor() !== editor) return;
        this.zone.run(() => this.designerSignal.set(designer));
      });
  }
}
