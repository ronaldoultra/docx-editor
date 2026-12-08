// The report template designer facade (`report-template-designer` §3, design D2).
//
// The designer places, lists, changes, and removes `dx:` markers in the open editor. It reads
// the live package of the session store, so it needs no save and reread. The pure template
// logic stays in the `template` lane; this facade reaches that lane only through `import()`,
// the same pattern as the `pdf` lane in `runChromeExport`. A host that never opens the
// designer never loads the template lane.

import type {
  EditorCommand,
  EditorExecOptions,
  EditorPointPosition,
  HistoryGroup,
} from '../contracts/editor.ts';
import type { DrawingColumnGrid } from '../contracts/drawing-snap.ts';
import type { ExecErrorCode, ExecResult } from '../contracts/types.ts';
import type { SemanticSelection } from '../layout/semantic-interaction.ts';
import {
  contentControlLevelOf,
  contentControlPropertiesOf,
} from '../store/package/content-control-nodes.ts';
import { findNode, parentNodeOf } from '../store/package/ooxml-edit.ts';
import type { OoxmlPart } from '../store/package/ooxml-tree.ts';
import type * as TemplateLane from '../template/index.ts';
import type { OoxmlPackage } from '../store/package/ooxml-package.ts';
import type { PaginatedSurface, SurfaceTypedText } from './paginated-surface-contract.ts';
import { partOfNodeId } from './surface-scope.ts';
import { textboxAnchorAt } from './textbox-commands.ts';
import {
  joinListScope,
  templateOutline,
  type TemplateOutlineEntry,
} from './template-designer-outline.ts';
import { hostElementOfEditor } from './host-realm.ts';
import {
  aggregatePathAt,
  writtenPathAt,
  type TemplateDesignerRefusalCode,
} from './template-designer-paths.ts';
import {
  TEMPLATE_VALIDATION_DELAY_MS,
  TemplateValidationScheduler,
  type TemplateDesignerProblem,
  type TemplateDesignerValidation,
} from './template-designer-validate.ts';
import { catalogKeyOf, wrapLevelOf, type TemplateWrapLevel } from './template-designer-wrap.ts';
import {
  dropSiteRefusal,
  templateDropCheck,
  type TemplateDropEntry,
  type TemplateDropResult,
} from './template-designer-drop.ts';
import {
  landListTable,
  planListTable,
  type TemplateListTableColumn,
  type TemplateListTableInsert,
} from './template-designer-list-table.ts';
import {
  templateDesignView,
  type TemplateDesignLabel,
  type TemplateDesignLabelKind,
} from './template-designer-design-view.ts';
import type { TemplateDesignView } from './surface-template-design.ts';
import {
  TEMPLATE_SYSTEM_FIELDS,
  systemFieldCommand,
  systemFieldPath,
  systemFieldRefusal,
  type TemplateSystemField,
  type TemplateSystemFieldRefusal,
} from './template-designer-system.ts';

export {
  joinListScope,
  TEMPLATE_SYSTEM_FIELDS,
  type TemplateSystemField,
  type TemplateSystemFieldRefusal,
  type TemplateDesignLabel,
  type TemplateDesignLabelKind,
  TEMPLATE_VALIDATION_DELAY_MS,
  type TemplateDesignerProblem,
  type TemplateDesignerRefusalCode,
  type TemplateDesignerValidation,
  type TemplateListTableColumn,
  type TemplateListTableInsert,
  type TemplateDropEntry,
  type TemplateDropResult,
  type TemplateOutlineEntry,
  type TemplateWrapLevel,
};

/** The template lane module, as `import()` gives it. */
type TemplateModule = typeof TemplateLane;

/**
 * What the designer reads from an editor. A `DocxEditorInstance` satisfies it. The surface is
 * read at each use, because an editor can open a new document or remount its surface.
 */
export interface TemplateDesignerHost {
  readonly surface: PaginatedSurface | null;
  /** The editor's own command path, so mode, protection, locks, and undo apply as usual. */
  exec(command: EditorCommand, options?: EditorExecOptions): ExecResult;
  /**
   * Open a history group, so the steps of `insertTemplateFieldBox` are one undo step. Without
   * it, the box and the field are two undo steps.
   */
  beginHistoryGroup?(): HistoryGroup;
}

/**
 * Where `insertTemplateFieldBox` puts a box: the drop point, which names the page and the body
 * paragraph under it, and the top-left corner of the box on that page.
 */
export interface TemplateFieldBoxAt {
  /** The drop point, in client pixels. */
  readonly clientX: number;
  readonly clientY: number;
  /** The left edge of the box, in points from the left edge of the margin box of the page. */
  readonly leftPt: number;
  /** The top edge of the box, in points from the top edge of the margin box of the page. */
  readonly topPt: number;
}

/** The marker kinds that `insertTemplateMarker` places at the selection. */
export type TemplateInsertKind = 'field' | 'keyword' | TemplateLane.TemplateAggregateKind;

/** A marker to insert: the kind and the catalog key of its data path. */
export interface TemplateMarkerInsert {
  readonly kind: TemplateInsertKind;
  /**
   * The catalog key, such as `dias[].vendas[].TOTAL`, or a root path with `$.`, such as
   * `$.company`. The designer writes it relative to the list scope at the caret.
   */
  readonly path: string;
}

/** The marker kinds that `wrapTemplateMarker` places around the selection. */
export type TemplateWrapKind = 'list' | 'if' | 'unless' | 'image';

/** A marker to wrap around the selection: the kind and the catalog key of its data path. */
export interface TemplateMarkerWrap {
  readonly kind: TemplateWrapKind;
  /**
   * The catalog key, such as `dias[].vendas` or `dias[].vendas[]` for a list, or a root path
   * with `$.`. The designer writes it relative to the list scope at the selection.
   */
  readonly path: string;
}

/** A change of a marker: a new kind, a new written path, or both. An omitted one stays. */
export interface TemplateMarkerChange {
  /** The new kind of a control marker. A keyword keeps its form and takes no kind. */
  readonly kind?: TemplateLane.TemplateMarkerKind;
  /**
   * The new path as the tag writes it: relative to the list scope of the marker, or with
   * `$.`. It is written as given, so a path that validation refuses still shows as a problem.
   */
  readonly path?: string;
  /**
   * The new comparison of a `dx:if` or `dx:unless` marker as the tag writes it, such as `<0`
   * or `="CANCELADA"`, or `null` for the truthy test. Omitted, a condition keeps its
   * comparison. A comparison that does not parse, or one on another kind, is refused with
   * `invalid-comparison`.
   */
  readonly comparison?: string | null;
}

/** The result of a designer action. A refusal leaves the document unchanged. */
export type TemplateDesignerResult =
  | { readonly ok: true; readonly changed: boolean; readonly path: string }
  | {
      readonly ok: false;
      readonly code: TemplateDesignerRefusalCode | ExecErrorCode;
      readonly reason: string;
    };

export interface TemplateDesignerOptions {
  /**
   * The control title (`w:alias`) for a marker, such as `Lista: vendas` in `pt-BR`. The host
   * passes a translated label. The default is the written path.
   */
  readonly title?: (kind: TemplateLane.TemplateMarkerKind, path: string) => string;
  /**
   * The current field catalog, read at each wrap, so a schema that changes in the host applies
   * at once. A list path must be a `list` entry, and an image path an `image` entry or a key
   * with no entry. With no catalog, a list key must end with `[]`.
   */
  readonly catalog?: () => TemplateLane.TemplateFieldCatalog | null | undefined;
  /** The quiet time that `validateOpenTemplate` waits for, in milliseconds. Default 500. */
  readonly validationDelayMs?: number;
  /**
   * The design view label of a marker, such as `Lista dias` in `pt-BR`. The default is the
   * kind keyword and the written path, such as `list dias`.
   */
  readonly designLabel?: TemplateDesignLabel;
}

export interface TemplateDesigner {
  /**
   * The list scope at a selection: the `dx:list` paths of the controls that hold the head of
   * the selection, outermost first, joined with `[]`, such as `dias[].vendas[]`. A list path
   * with `$.` starts again from the root. `''` outside every list, and when no document is
   * open. The default selection is the live selection of the editor.
   */
  scopeAt(selection?: SemanticSelection): string;
  /**
   * The markers of the open document, in document order over the body, then the headers and
   * footers. Each call reads the current revision, so the outline follows every change; the
   * same revision returns the same array. Empty when no document is open.
   */
  templateMarkers(): readonly TemplateOutlineEntry[];
  /**
   * The marker of the current outline at a selection: the innermost inline marker (field,
   * keyword, or inline control) whose content holds the head, else the nearest control that
   * holds the head's paragraph. Null outside every marker and when no document is open. The
   * default selection is the live selection of the editor.
   */
  markerAt(selection?: SemanticSelection): TemplateOutlineEntry | null;
  /**
   * Check whether a catalog entry can drop at `at`, a position of the active story, such as
   * `Editor.positionAtPoint` gives. A field is valid where `insertTemplateMarker` at a
   * collapsed caret is valid, and a list where `insertListTable` is valid. The check changes
   * neither the selection nor the document. A position that is not a paragraph of the active
   * story is refused with `notFound`; one inside another control, or inside content that the
   * user cannot edit, with `locked`.
   */
  templateDropCheck(entry: TemplateDropEntry, at: EditorPointPosition): TemplateDropResult;
  /**
   * Insert a field or keyword marker at the selection. A field at a collapsed caret is an empty
   * plain text control; over a selection inside one paragraph it wraps the selected text. A
   * keyword is the text `{{ path }}`, which replaces the selection. A key outside the list
   * scope at the caret is refused with `out-of-scope`.
   *
   * An aggregate (`sum`, `count`, `avg`, `min`, `max`) goes in as a field does, with its path
   * written through the lists of the key, such as `vendas.TOTAL` for the key
   * `dias[].vendas[].TOTAL` in the `dias` band. A key that reaches no list from the caret is
   * refused with `aggregate-without-list`, and a numeric aggregate of a catalog entry that is
   * not a `number` or `currency` with `aggregate-type`.
   *
   * With `at`, a position of the active story such as `Editor.positionAtPoint` gives, the
   * marker goes there instead, as at a collapsed caret at `at`. A field runs
   * `templateDropCheck` first, so a drop and its check agree. The selection moves to `at`
   * only for the insert, and a refused insert puts back the selection from before the call.
   */
  insertTemplateMarker(
    marker: TemplateMarkerInsert,
    at?: EditorPointPosition
  ): TemplateDesignerResult;
  /**
   * Insert a floating text box that holds one field for the catalog key `path`, as one undo
   * step. The box anchors to the body paragraph under the drop point of `at`, as
   * `insertTextBox` with `at` anchors it, and it goes at `leftPt` and `topPt` from the margin
   * box of that page. It fits its text (`a:spAutoFit`). The field is written as
   * `insertTemplateMarker` writes it at a collapsed caret in the anchor paragraph, so a key
   * outside the list scope of the anchor is refused with `out-of-scope`. The caret goes after
   * the field, in the box.
   *
   * Where `insertTextBox` refuses (a header, a footer, a note, a table cell, a viewing editor,
   * or suggesting mode), the command is refused with the code of that refusal. A refusal
   * changes neither the document nor the selection.
   */
  insertTemplateFieldBox(path: string, at: TemplateFieldBoxAt): TemplateDesignerResult;
  /**
   * Wrap the selection in a `dx:list`, `dx:if`, `dx:unless`, or `dx:image` control. Text in one
   * paragraph gives an inline control (refused for a list with `invalid-level`). Rows of one
   * table give a row-level control, and other blocks a block-level control. A selection that
   * is part rows and part blocks outside the table is refused with `invalid-level`. An image
   * wraps the one inline picture of the selection. A list path that is not a catalog list is
   * refused with `not-a-list`, and an image path of another type with `not-an-image`.
   */
  wrapTemplateMarker(marker: TemplateMarkerWrap): TemplateDesignerResult;
  /**
   * Insert a list table at a collapsed caret, in one undo step: a header row that repeats on
   * each page, one `dx:list` row band with one `dx:field` control for each column, and an
   * optional totals row with `dx:sum` controls. The list and the columns are catalog keys,
   * written relative to the scope at the caret. The caret goes to the paragraph after the
   * table. A list key that is not a list is refused with `not-a-list`, a column outside the
   * list item with `out-of-scope`, a range selection with `not-collapsed`, and a caret where a
   * table cannot go with `no-table-here`.
   */
  insertListTable(table: TemplateListTableInsert): TemplateDesignerResult;
  /**
   * Insert a system field at a collapsed caret. `now` is a `dx:sys:now` control, in any story.
   * `page` and `numPages` are Word `PAGE` and `NUMPAGES` fields, refused outside a header or a
   * footer with `not-in-header-footer`. A range selection is refused with `not-collapsed`.
   */
  insertSystemField(field: TemplateSystemField): TemplateDesignerResult;
  /**
   * Why `insertSystemField(field)` would be refused at the selection, or null when it would
   * not. The fields pane reads it to show an entry as unavailable, with the reason. The default
   * selection is the live selection of the editor.
   */
  systemFieldRefusal(
    field: TemplateSystemField,
    selection?: SemanticSelection
  ): TemplateSystemFieldRefusal | null;
  /**
   * Change the kind or the path of a marker of the current outline. A control gets its new tag
   * and title in one undo step, and keeps its type, so a Word repeating section stays one. A
   * kind that the control type or level does not allow is refused with `invalid-level`. A
   * keyword gets its new `{{ path }}` text. An `invalid` entry takes the kind of its tag when
   * that kind is known, else the change must give one (`invalid-level`). An entry of an older
   * outline that no longer names a marker is refused with `unknown-marker`. A `comparison`
   * sets or removes the comparison of a condition, such as `<0` for `dx:if:valor<0`.
   */
  retagTemplateMarker(
    marker: TemplateOutlineEntry,
    change: TemplateMarkerChange
  ): TemplateDesignerResult;
  /**
   * Remove a marker of the current outline in one undo step. A control goes and its content
   * stays; a repeating section takes its items with it. A keyword's text is deleted.
   */
  removeTemplateMarker(marker: TemplateOutlineEntry): TemplateDesignerResult;
  /**
   * Validate the open document with an optional schema, once it has not changed for the
   * validation delay (500 ms). Call it after each change and each schema change. A newer call
   * drops the pending one, which resolves `null`, so a stale result never arrives. Each problem
   * keeps its code and severity, and carries the selection of its control or keyword.
   */
  validateOpenTemplate(schema?: unknown): Promise<TemplateDesignerValidation | null>;
  /** Drop the pending validation, such as when the designer closes. It resolves `null`. */
  cancelValidation(): void;
  /**
   * Turn the design view of the current surface on or off: a kind and path label on each
   * `dx:` control, and a bracket in the page margin beside each row-level band. The labels
   * and brackets are page furniture; they are not saved and not exported. A surface that the
   * editor mounts later starts with the design view off. False when no surface is mounted.
   */
  setDesignView(on: boolean): boolean;
  /**
   * Show a column grid on the pages of the current surface, or hide it with `null`. The
   * grid is clamped as the snap column grid is, and its lines are the snap points of that
   * grid. It is page furniture: it changes no document, no selection, and no undo history,
   * and it is not saved, copied, or exported. A surface that the editor mounts later starts
   * with no grid. False when no surface is mounted.
   */
  setDesignGrid(grid: DrawingColumnGrid | null): boolean;
  /**
   * Turn typed fields on or off for the current surface. With typed fields on, a `{{ path }}`
   * keyword that the person closes by typing `}}` becomes an empty `dx:field` control with
   * that path, in its own undo step, so undo gives the keyword text back. A keyword that is
   * pasted, written by a command, or refused by the store stays text. A surface that the
   * editor mounts later starts with typed fields off. False when no surface is mounted.
   */
  setTypedFields(on: boolean): boolean;
}

/** The deepest ancestry the scope walk follows. A deeper tree gives the root scope. */
const MAX_ANCESTRY = 256;

/** The list paths that hold a node, outermost first. Null when the walk passes its cap. */
function listPathsAbove(
  template: TemplateModule,
  part: OoxmlPart,
  nodeId: string
): TemplateLane.TemplateDataPath[] | null {
  const paths: TemplateLane.TemplateDataPath[] = [];
  let id = nodeId;
  for (let depth = 0; depth <= MAX_ANCESTRY; depth += 1) {
    const parent = parentNodeOf(part, id);
    if (!parent) return paths.reverse();
    if (parent.kind === 'contentControl') {
      const parse = template.parseTemplateTag(contentControlPropertiesOf(parent).tag ?? '');
      if (parse.status === 'marker' && parse.kind === 'list') paths.push(parse.path);
    }
    id = parent.id;
  }
  return null;
}

/** The inline marker with the shortest content range that holds a position in its paragraph. */
function innermostInlineAt(
  entries: readonly TemplateOutlineEntry[],
  at: SemanticSelection['head']
): TemplateOutlineEntry | null {
  let best: TemplateOutlineEntry | null = null;
  let bestSpan = Number.POSITIVE_INFINITY;
  for (const entry of entries) {
    const range = entry.selection;
    if (entry.level !== 'inline' || !range) continue;
    if (range.anchor.paragraphId !== at.paragraphId) continue;
    if (range.head.paragraphId !== at.paragraphId) continue;
    const from = Math.min(range.anchor.offset, range.head.offset);
    const to = Math.max(range.anchor.offset, range.head.offset);
    if (at.offset < from || at.offset > to || to - from > bestSpan) continue;
    best = entry;
    bestSpan = to - from;
  }
  return best;
}

class SurfaceTemplateDesigner implements TemplateDesigner {
  private outline: { pkg: OoxmlPackage; entries: readonly TemplateOutlineEntry[] } | null = null;
  private readonly validation: TemplateValidationScheduler;
  private designView: TemplateDesignView | null = null;

  constructor(
    private readonly host: TemplateDesignerHost,
    private readonly template: TemplateModule,
    private readonly options: TemplateDesignerOptions
  ) {
    this.validation = new TemplateValidationScheduler(
      template,
      {
        currentPackage: () => host.surface?.session.currentPackage() ?? null,
        hostNode: () => hostElementOfEditor(host),
      },
      Math.max(0, options.validationDelayMs ?? TEMPLATE_VALIDATION_DELAY_MS)
    );
  }

  validateOpenTemplate(schema?: unknown): Promise<TemplateDesignerValidation | null> {
    return this.validation.request(schema);
  }

  cancelValidation(): void {
    this.validation.cancel();
  }

  setDesignView(on: boolean): boolean {
    const surface = this.host.surface;
    if (!surface) return false;
    this.designView ??= templateDesignView(this.template, this.options.designLabel);
    surface.setTemplateDesign(on ? this.designView : null);
    return true;
  }

  setDesignGrid(grid: DrawingColumnGrid | null): boolean {
    const surface = this.host.surface;
    if (!surface) return false;
    surface.setDesignGrid(grid);
    return true;
  }

  setTypedFields(on: boolean): boolean {
    const surface = this.host.surface;
    if (!surface) return false;
    surface.setTypedTextListener(
      on
        ? (typed) => {
            // The listener runs inside the typing commit. The field waits for the commit to
            // end, so it is its own undo step and not a part of the typed text.
            if (typed.text.endsWith('}')) {
              globalThis.queueMicrotask(() => this.fieldFromTypedKeyword(surface, typed));
            }
          }
        : null
    );
    return true;
  }

  /** Replace the keyword that ends at the caret, where the typed text ended, with a field. */
  private fieldFromTypedKeyword(surface: PaginatedSurface, typed: SurfaceTypedText): void {
    if (this.host.surface !== surface) return;
    const selection = surface.state().selection;
    const { anchor, head } = selection;
    // Something moved the caret after the typing: the person did not just close a keyword.
    if (anchor.paragraphId !== typed.paragraphId || head.paragraphId !== typed.paragraphId) return;
    if (anchor.offset !== typed.offset || head.offset !== typed.offset) return;
    const part = partOfNodeId(surface.session, typed.paragraphId);
    const paragraph = part ? findNode(part, typed.paragraphId) : null;
    if (paragraph?.kind !== 'paragraph') return;
    const keyword = this.template
      .scanParagraphKeywords(paragraph)
      .keywords.find((candidate) => candidate.end === typed.offset);
    if (!keyword) return;
    const path = keyword.path.text;
    const scope = this.scopeAt(selection);
    const key = keyword.path.root || scope === '' ? path : `${scope}.${path}`;
    surface.setSelection({
      anchor: { paragraphId: typed.paragraphId, offset: keyword.start },
      head: { paragraphId: typed.paragraphId, offset: keyword.end },
    });
    const result = this.run(
      {
        type: 'insertContentControl',
        subtype: 'plainText',
        tag: `${this.template.TEMPLATE_TAG_PREFIX}field:${path}`,
        title: this.titleOf('field', path),
        placeholder: this.fieldNameOf(key),
        replace: true,
        ...FIELD_INSERT,
      },
      path
    );
    // A refused field leaves the keyword as text, and the caret where the person typed.
    if (!result.ok) surface.setSelection(selection);
  }

  scopeAt(selection?: SemanticSelection): string {
    const surface = this.host.surface;
    if (!surface) return '';
    const head = (selection ?? surface.state().selection).head;
    const part = partOfNodeId(surface.session, head.paragraphId);
    if (!part) return '';
    const paths = listPathsAbove(this.template, part, head.paragraphId);
    return paths ? joinListScope(paths) : '';
  }

  templateMarkers(): readonly TemplateOutlineEntry[] {
    const surface = this.host.surface;
    if (!surface) return [];
    const pkg = surface.session.currentPackage();
    let outline = this.outline;
    if (outline?.pkg !== pkg) {
      outline = { pkg, entries: templateOutline(pkg, this.template.collectTemplateMarkers(pkg)) };
      this.outline = outline;
    }
    return outline.entries;
  }

  markerAt(selection?: SemanticSelection): TemplateOutlineEntry | null {
    const surface = this.host.surface;
    if (!surface) return null;
    const head = (selection ?? surface.state().selection).head;
    const entries = this.templateMarkers();
    const inline = innermostInlineAt(entries, head);
    if (inline) return inline;
    const part = partOfNodeId(surface.session, head.paragraphId);
    if (!part) return null;
    const controls = new Map<string, TemplateOutlineEntry>();
    for (const entry of entries) if (entry.form === 'control') controls.set(entry.nodeId, entry);
    let id = head.paragraphId;
    for (let depth = 0; depth <= MAX_ANCESTRY; depth += 1) {
      const parent = parentNodeOf(part, id);
      if (!parent) return null;
      const found = controls.get(parent.id);
      if (found) return found;
      id = parent.id;
    }
    return null;
  }

  templateDropCheck(entry: TemplateDropEntry, at: EditorPointPosition): TemplateDropResult {
    const catalog = this.options.catalog?.();
    return templateDropCheck(
      {
        surface: this.host.surface,
        scopeAt: (selection) => this.scopeAt(selection),
        isValidPath: (path) => this.template.parseTemplateDataPath(path).ok,
        typeOf: (key) => catalog?.entries.get(key)?.type,
      },
      entry,
      at
    );
  }

  insertTemplateMarker(
    marker: TemplateMarkerInsert,
    at?: EditorPointPosition
  ): TemplateDesignerResult {
    const surface = this.host.surface;
    if (!surface) return { ok: false, code: 'no-document', reason: 'no document is open' };
    if (!at) return this.insertMarkerAtSelection(marker);
    // Typing still in the buffer lands first, so the position names committed text.
    surface.flushPendingInput();
    const check =
      marker.kind === 'field'
        ? this.templateDropCheck({ key: marker.path, kind: 'field' }, at)
        : dropSiteRefusal(surface, at, 'field');
    if (check && !check.ok) return check;
    const previous = surface.state().selection;
    const caret = { paragraphId: at.paragraphId, offset: at.offset };
    // A selection change is not an undo step, so the insert stays one undo step.
    surface.setSelection({ anchor: caret, head: caret });
    const result = this.insertMarkerAtSelection(marker);
    if (!result.ok) surface.setSelection(previous);
    return result;
  }

  insertTemplateFieldBox(path: string, at: TemplateFieldBoxAt): TemplateDesignerResult {
    const surface = this.host.surface;
    if (!surface) return { ok: false, code: 'no-document', reason: 'no document is open' };
    surface.flushPendingInput();
    const point = { clientX: at.clientX, clientY: at.clientY };
    const position = { leftPt: at.leftPt, topPt: at.topPt };
    const anchor = textboxAnchorAt(surface, point, 'text', position);
    if ('ok' in anchor) return { ok: false, code: anchor.code, reason: anchor.reason };
    const part = surface.session.part().name;
    const check = this.templateDropCheck({ key: path, kind: 'field' }, { part, ...anchor });
    if (!check.ok) return check;
    const previous = { selection: surface.state().selection, scope: surface.activeScope() };
    const group = this.host.beginHistoryGroup?.();
    const options = group ? { historyGroup: group } : undefined;
    try {
      const box = this.host.exec(
        { type: 'insertTextBox', at: point, position, fit: 'text' },
        options
      );
      if (!box.ok) {
        surface.setSelection(previous.selection);
        return { ok: false, code: box.code, reason: box.reason };
      }
      const field = this.insertMarkerAtSelection({ kind: 'field', path }, options);
      if (!field.ok) {
        group?.end();
        this.host.exec({ type: 'undo' });
        surface.setActiveScope(previous.scope);
        surface.setSelection(previous.selection);
      }
      return field;
    } finally {
      group?.end();
    }
  }

  /** Insert a field, keyword, or aggregate marker at the live selection. */
  private insertMarkerAtSelection(
    marker: TemplateMarkerInsert,
    options?: EditorExecOptions
  ): TemplateDesignerResult {
    if (this.template.isTemplateAggregateKind(marker.kind)) {
      return this.insertAggregate(marker.kind, marker.path);
    }
    if (marker.kind !== 'field' && marker.kind !== 'keyword') {
      return { ok: false, code: 'invalid-level', reason: 'only a field or a keyword is inserted' };
    }
    const written = writtenPathAt(marker.path, this.scopeAt(), (path) => {
      return this.template.parseTemplateDataPath(path).ok;
    });
    if (!written.ok) return written;
    if (written.list) {
      return { ok: false, code: 'invalid-level', reason: 'a list is wrapped, not inserted' };
    }
    const command: EditorCommand =
      marker.kind === 'keyword'
        ? { type: 'replaceText', text: `{{ ${written.path} }}` }
        : {
            type: 'insertContentControl',
            subtype: 'plainText',
            tag: `${this.template.TEMPLATE_TAG_PREFIX}field:${written.path}`,
            title: this.titleOf('field', written.path),
            // The empty field shows its name, as the fields pane shows it, not Word's
            // "Click here to enter text.".
            placeholder: this.fieldNameOf(marker.path),
            ...FIELD_INSERT,
          };
    return this.run(command, written.path, options);
  }

  /** Insert an aggregate control at the selection, after the catalog checks. */
  private insertAggregate(
    kind: TemplateLane.TemplateAggregateKind,
    key: string
  ): TemplateDesignerResult {
    const catalog = this.options.catalog?.();
    const written = aggregatePathAt(
      key,
      this.scopeAt(),
      (path) => this.template.parseTemplateDataPath(path).ok,
      (candidate) => catalog?.entries.get(candidate)?.type === 'list'
    );
    if (!written.ok) return written;
    if (kind !== 'count') {
      const type = catalog?.entries.get(catalogKeyOf(key))?.type;
      if (type !== undefined && type !== 'number' && type !== 'currency') {
        return { ok: false, code: 'aggregate-type', reason: `"${key}" is a ${type}, not a number` };
      }
    }
    const title = this.titleOf(kind, written.path);
    return this.run(
      {
        type: 'insertContentControl',
        subtype: 'plainText',
        tag: `${this.template.TEMPLATE_TAG_PREFIX}${kind}:${written.path}`,
        title,
        placeholder: title,
        ...FIELD_INSERT,
      },
      written.path
    );
  }

  insertSystemField(field: TemplateSystemField): TemplateDesignerResult {
    const refusal = this.systemFieldRefusal(field);
    if (refusal) return refusal;
    const title = this.titleOf('sys', 'now');
    const command = systemFieldCommand(field, this.template.TEMPLATE_TAG_PREFIX, title);
    return this.run(command, systemFieldPath(field));
  }

  systemFieldRefusal(
    field: TemplateSystemField,
    selection?: SemanticSelection
  ): TemplateSystemFieldRefusal | null {
    return systemFieldRefusal(this.host.surface, field, selection);
  }

  wrapTemplateMarker(marker: TemplateMarkerWrap): TemplateDesignerResult {
    const surface = this.host.surface;
    if (!surface) return { ok: false, code: 'no-document', reason: 'no document is open' };
    const kind = marker.kind;
    if (kind !== 'list' && kind !== 'if' && kind !== 'unless' && kind !== 'image') {
      return { ok: false, code: 'invalid-level', reason: 'a field or a keyword is inserted' };
    }
    const selection = surface.state().selection;
    const written = writtenPathAt(marker.path, this.scopeAt(selection), (path) => {
      return this.template.parseTemplateDataPath(path).ok;
    });
    if (!written.ok) return written;
    const typeRefusal = this.typeRefusal(kind, marker.path, written.list);
    if (typeRefusal) return typeRefusal;

    const tag = `${this.template.TEMPLATE_TAG_PREFIX}${kind}:${written.path}`;
    const title = this.titleOf(kind, written.path);
    if (kind === 'image') {
      return this.run(
        { type: 'insertContentControl', subtype: 'picture', tag, title },
        written.path
      );
    }
    const part = partOfNodeId(surface.session, selection.head.paragraphId);
    if (!part) return { ok: false, code: 'no-document', reason: 'the selection is not in a story' };
    const level = wrapLevelOf(part, selection);
    if (!level.ok) return level;
    if (level.level === 'inline' && kind === 'list') {
      return { ok: false, code: 'invalid-level', reason: 'a list wraps blocks or table rows' };
    }
    const command: EditorCommand =
      level.level === 'inline'
        ? { type: 'insertContentControl', subtype: 'richText', tag, title }
        : {
            type:
              level.level === 'rows' ? 'wrapRowsInContentControl' : 'wrapBlocksInContentControl',
            tag,
            title,
          };
    return this.run(command, written.path);
  }

  insertListTable(table: TemplateListTableInsert): TemplateDesignerResult {
    const surface = this.host.surface;
    if (!surface) return { ok: false, code: 'no-document', reason: 'no document is open' };
    // Typing still in the buffer lands first, so the caret names committed text.
    surface.flushPendingInput();
    const selection = surface.state().selection;
    const { anchor, head } = selection;
    if (anchor.paragraphId !== head.paragraphId || anchor.offset !== head.offset) {
      return { ok: false, code: 'not-collapsed', reason: 'a list table goes at the caret' };
    }
    const catalog = this.options.catalog?.();
    const plan = planListTable(table, this.scopeAt(selection), {
      tagPrefix: this.template.TEMPLATE_TAG_PREFIX,
      isValidPath: (path) => this.template.parseTemplateDataPath(path).ok,
      typeOf: (key) => catalog?.entries.get(key)?.type,
      title: (kind, path) => this.titleOf(kind, path),
      fieldName: (key) => this.fieldNameOf(key),
    });
    if (!plan.ok) return plan;
    return landListTable(surface, selection, plan);
  }

  /** The refusal when the catalog type of the key does not fit the marker kind. */
  private typeRefusal(
    kind: TemplateWrapKind,
    key: string,
    listForm: boolean
  ): TemplateDesignerResult | null {
    if (kind !== 'list' && kind !== 'image') return null;
    const entry = this.options.catalog?.()?.entries.get(catalogKeyOf(key));
    if (kind === 'list') {
      const isList = entry ? entry.type === 'list' : listForm;
      return isList ? null : { ok: false, code: 'not-a-list', reason: `"${key}" is not a list` };
    }
    const isImage = entry ? entry.type === 'image' : !listForm;
    return isImage ? null : { ok: false, code: 'not-an-image', reason: `"${key}" is not an image` };
  }

  retagTemplateMarker(
    marker: TemplateOutlineEntry,
    change: TemplateMarkerChange
  ): TemplateDesignerResult {
    const found = this.currentEntry(marker);
    if (!found.ok) return found;
    const { entry, surface } = found;
    const path = change.path ?? entry.path;
    if (path.trim() === '' || /[{}]/.test(path) || [...path].some((char) => char < ' ')) {
      return { ok: false, code: 'invalid-path', reason: 'a path is not empty and has no braces' };
    }
    if (entry.form === 'keyword') {
      if (change.kind !== undefined) {
        return { ok: false, code: 'invalid-level', reason: 'a keyword holds a path, not a kind' };
      }
      if (!entry.selection) return unknownMarker();
      surface.setSelection(entry.selection);
      return this.run({ type: 'replaceText', text: `{{ ${path} }}` }, path);
    }
    const kind =
      change.kind ??
      (entry.kind === 'invalid'
        ? entry.taggedKind
        : (entry.kind as TemplateLane.TemplateMarkerKind));
    if (!kind) {
      return { ok: false, code: 'invalid-level', reason: 'the tag names no known kind; give one' };
    }
    if (kind !== entry.kind) {
      const part = surface.session.currentPackage().parts.get(entry.partName);
      const node = part ? findNode(part, entry.nodeId) : null;
      if (!node) return unknownMarker();
      const type = contentControlPropertiesOf(node).type;
      const mismatch = this.template.templateKindMismatch(kind, type, contentControlLevelOf(node));
      if (mismatch) return { ok: false, code: 'invalid-level', reason: mismatch };
    }
    const comparison = this.comparisonOf(kind, entry, change);
    if (!comparison.ok) return comparison;
    // A field shows its name while it is empty, so a new path gives it the new name too.
    const key = path.startsWith('$.') || entry.scope === '' ? path : `${entry.scope}.${path}`;
    const command: EditorCommand = {
      type: 'setContentControlProperties',
      target: { controlId: entry.nodeId },
      tag: `${this.template.TEMPLATE_TAG_PREFIX}${kind}:${path}${comparison.tail}`,
      title: this.titleOf(kind, comparison.label(path)),
      ...(kind === 'field' ? { placeholder: this.fieldNameOf(key) } : {}),
    };
    return this.run(command, path);
  }

  /**
   * The comparison tail that a retag writes, and the title text of the path with it. A
   * condition keeps its comparison unless the change gives one; other kinds take none.
   */
  private comparisonOf(
    kind: TemplateLane.TemplateMarkerKind,
    entry: TemplateOutlineEntry,
    change: TemplateMarkerChange
  ):
    | { ok: true; tail: string; label: (path: string) => string }
    | Extract<TemplateDesignerResult, { ok: false }> {
    const plain = { ok: true as const, tail: '', label: (path: string) => path };
    const isCondition = kind === 'if' || kind === 'unless';
    if (change.comparison === undefined) {
      if (!isCondition || !entry.comparison) return plain;
      const kept = this.template.parseTemplateComparison(entry.comparison);
      // A kept comparison that does not parse is written back as it is, so it stays a problem.
      if (!kept.ok) return { ok: true, tail: entry.comparison, label: (path) => path };
      return this.comparisonResult(kept.comparison);
    }
    if (change.comparison === null || change.comparison === '') return plain;
    if (!isCondition) {
      return {
        ok: false,
        code: 'invalid-comparison',
        reason: 'only an if or unless marker takes a comparison',
      };
    }
    const parsed = this.template.parseTemplateComparison(change.comparison);
    if (!parsed.ok) return { ok: false, code: 'invalid-comparison', reason: parsed.reason };
    return this.comparisonResult(parsed.comparison);
  }

  private comparisonResult(comparison: TemplateLane.TemplateComparison): {
    ok: true;
    tail: string;
    label: (path: string) => string;
  } {
    return {
      ok: true,
      tail: this.template.templateComparisonText(comparison),
      label: (path) => this.template.templateComparisonLabel(path, comparison),
    };
  }

  removeTemplateMarker(marker: TemplateOutlineEntry): TemplateDesignerResult {
    const found = this.currentEntry(marker);
    if (!found.ok) return found;
    const { entry, surface } = found;
    if (entry.form === 'control') {
      return this.run(
        { type: 'removeContentControl', target: { controlId: entry.nodeId } },
        entry.path
      );
    }
    if (!entry.selection) return unknownMarker();
    surface.setSelection(entry.selection);
    return this.run({ type: 'deleteText' }, entry.path);
  }

  /** The entry of the current outline that `marker` names, with the surface that holds it. */
  private currentEntry(
    marker: TemplateOutlineEntry
  ):
    | { ok: true; entry: TemplateOutlineEntry; surface: PaginatedSurface }
    | Extract<TemplateDesignerResult, { ok: false }> {
    const surface = this.host.surface;
    if (!surface) return { ok: false, code: 'no-document', reason: 'no document is open' };
    const entry = this.templateMarkers().find(
      (current) =>
        current.form === marker.form &&
        current.nodeId === marker.nodeId &&
        current.path === marker.path &&
        (current.form === 'control' || sameSelection(current.selection, marker.selection))
    );
    return entry ? { ok: true, entry, surface } : unknownMarker();
  }

  /** The field name the fields pane shows: the catalog name, or the last path segment. */
  private fieldNameOf(path: string): string {
    const key = catalogKeyOf(path);
    const entry = this.options.catalog?.()?.entries.get(key);
    if (entry) return entry.name;
    return key.split('.').pop()!.replace(/\[\]/g, '') || path;
  }

  private titleOf(kind: TemplateLane.TemplateMarkerKind, path: string): string {
    return this.options.title?.(kind, path) ?? path;
  }

  private run(
    command: EditorCommand,
    path: string,
    options?: EditorExecOptions
  ): TemplateDesignerResult {
    const result = this.host.exec(command, options);
    if (!result.ok) return { ok: false, code: result.code, reason: result.reason };
    return { ok: true, changed: result.changed, path };
  }
}

/**
 * A new field is content-locked, so typing cannot change its prompt by mistake. Report fill
 * unlocks it to write the value. The caret lands after it, where the person goes on typing.
 */
const FIELD_INSERT = { lock: 'contentLocked', caret: 'after' } as const;

function unknownMarker(): Extract<TemplateDesignerResult, { ok: false }> {
  return { ok: false, code: 'unknown-marker', reason: 'the marker is not in the current outline' };
}

function sameSelection(a: SemanticSelection | null, b: SemanticSelection | null): boolean {
  if (!a || !b) return a === b;
  return (
    a.anchor.paragraphId === b.anchor.paragraphId &&
    a.anchor.offset === b.anchor.offset &&
    a.head.paragraphId === b.head.paragraphId &&
    a.head.offset === b.head.offset
  );
}

/**
 * Create a template designer over an editor. The first call loads the template lane.
 */
export async function createTemplateDesigner(
  editor: TemplateDesignerHost,
  options: TemplateDesignerOptions = {}
): Promise<TemplateDesigner> {
  const template = await import('../template/index.ts');
  return new SurfaceTemplateDesigner(editor, template, options);
}
