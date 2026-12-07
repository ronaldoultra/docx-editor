// `validateTemplate` (`report-template-model`, requirements "Validate a template" and
// "Structural template errors").
//
// Validation reads a template and an optional schema and changes neither. It runs the marker
// collector that fill runs (design D7), so a template that validates cannot fill differently,
// and adds the rules that read the collected facts: control kinds and levels, list depth and
// prototypes, markers inside fields, and the match between markers and schema fields.

import { readOoxmlPackage, type OoxmlPackage } from '../store/package/ooxml-package.ts';
import type {
  ContentControlKind,
  ContentControlLevel,
} from '../store/package/content-control-nodes.ts';
import { templateFonts } from './template-fonts.ts';
import { unsupportedPrototypeContent } from './template-prototype-content.ts';
import {
  collectTemplateMarkers,
  type CollectTemplateMarkersOptions,
  type TemplateControlMarker,
  type TemplateMarker,
} from './template-markers.ts';
import { schemaCatalog, templateAggregateKey } from './template-aggregate.ts';
import type { TemplateComparisonLiteral } from './template-condition.ts';
import {
  readTemplateSchema,
  type TemplateFieldType,
  type TemplateSchema,
} from './template-schema.ts';
import { isTemplateAggregateKind, type TemplateMarkerKind } from './template-tag.ts';

/** The deepest list nesting a template can have. */
export const MAX_TEMPLATE_LIST_DEPTH = 4;

/** Every problem code that validation reports. */
export type TemplateProblemCode =
  | 'invalid-template'
  | 'invalid-tag'
  | 'invalid-path'
  | 'invalid-comparison'
  | 'unknown-system-field'
  | 'system-field-type'
  | 'invalid-keyword'
  | 'invalid-schema'
  | 'too-many-markers'
  | 'marker-control-mismatch'
  | 'marker-inside-field'
  | 'list-too-deep'
  | 'empty-list-prototype'
  | 'extra-list-items'
  | 'unsupported-prototype-content'
  | 'unknown-field'
  | 'unused-field'
  | 'aggregate-without-list'
  | 'aggregate-type';

/** One validation problem. */
export interface TemplateProblem {
  readonly code: TemplateProblemCode;
  readonly severity: 'error' | 'warning';
  /** The `index` of the marker the problem concerns. */
  readonly marker?: number;
  /** The marker path, or the schema path, the problem concerns. */
  readonly path?: string;
  /** The tag of the control the problem concerns. */
  readonly tag?: string;
  /** The node id of the control the problem concerns, so an editor can select it. */
  readonly nodeId?: string;
  /** The part that holds the marker or control. */
  readonly partName?: string;
  /** The paragraph and model offsets of an `invalid-keyword` candidate. */
  readonly paragraphId?: string;
  readonly start?: number;
  readonly end?: number;
  /** A short reason. Not a user-facing message. */
  readonly detail?: string;
}

export interface TemplateValidation {
  readonly markers: readonly TemplateMarker[];
  /** Every font the template names. */
  readonly fonts: readonly string[];
  readonly problems: readonly TemplateProblem[];
}

export type ValidateTemplateOptions = CollectTemplateMarkersOptions;

const RICH_TEXT = new Set(['richText', 'untyped']);

/** Why a control cannot carry its marker kind, or null when it can. */
function controlMismatch(marker: TemplateControlMarker): string | null {
  return templateKindMismatch(marker.kind, marker.controlType, marker.level);
}

/**
 * Why a control of `controlType` at `level` cannot carry a marker of `kind`, such as
 * `list-level`, or null when it can. The designer reads the same rule before a change of kind.
 */
export function templateKindMismatch(
  kind: TemplateMarkerKind,
  controlType: ContentControlKind,
  level: ContentControlLevel
): string | null {
  switch (kind) {
    case 'field':
    case 'sys':
      // A system field fills like a field: one text value, at the levels of a field.
      if (controlType !== 'plainText' && !RICH_TEXT.has(controlType)) return 'field-control-type';
      return level === 'inline' || level === 'block' || level === 'empty' ? null : 'field-level';
    case 'list':
      if (controlType !== 'repeatingSection' && !RICH_TEXT.has(controlType)) {
        return 'list-control-type';
      }
      return level === 'block' || level === 'row' || level === 'empty' ? null : 'list-level';
    case 'if':
    case 'unless':
      if (!RICH_TEXT.has(controlType)) return 'condition-control-type';
      return level === 'cell' ? 'condition-level' : null;
    case 'image':
      return controlType === 'picture' ? null : 'image-control-type';
    case 'sum':
    case 'count':
    case 'avg':
    case 'min':
    case 'max':
      // An aggregate fills like a field: one text value.
      if (controlType !== 'plainText' && !RICH_TEXT.has(controlType)) {
        return 'aggregate-control-type';
      }
      return level === 'inline' || level === 'block' || level === 'empty'
        ? null
        : 'aggregate-level';
  }
}

/**
 * The schema key of a value marker: its path from the root, with each enclosing list marked
 * `[]`, such as `dias[].vendas[].TOTAL`. A `$.` path starts again at the root.
 */
function schemaKeyOf(marker: TemplateMarker, markers: readonly TemplateMarker[]): string {
  const keyOf = (current: TemplateMarker): string => {
    const own = current.path.segments.join('.') + (current.kind === 'list' ? '[]' : '');
    if (current.path.root) return own;
    // The nearest enclosing list sets the context of a relative path.
    let parent = current.parent === null ? null : markers[current.parent];
    while (parent && parent.kind !== 'list') {
      parent = parent.parent === null ? null : markers[parent.parent];
    }
    return parent ? `${keyOf(parent)}.${own}` : own;
  };
  return keyOf(marker);
}

/** The list key of the nearest enclosing list, such as `dias[].vendas[]`, or `''`. */
function listScopeOf(marker: TemplateMarker, markers: readonly TemplateMarker[]): string {
  let parent = marker.parent === null ? null : markers[marker.parent];
  while (parent && parent.kind !== 'list') {
    parent = parent.parent === null ? null : markers[parent.parent];
  }
  return parent ? schemaKeyOf(parent, markers) : '';
}

/** The field types that a comparison literal can match. */
function literalMatches(literal: TemplateComparisonLiteral, type: TemplateFieldType): boolean {
  switch (literal.type) {
    case 'number':
      return type === 'number' || type === 'currency';
    case 'string':
      return type !== 'number' && type !== 'currency' && type !== 'boolean';
    case 'boolean':
      return type === 'boolean';
  }
}

function isInsideField(marker: TemplateMarker, markers: readonly TemplateMarker[]): boolean {
  let parent = marker.parent === null ? null : markers[marker.parent];
  while (parent) {
    if (parent.kind === 'field') return true;
    parent = parent.parent === null ? null : markers[parent.parent];
  }
  return false;
}

/**
 * Validate a template package that is already read. Fill calls this, so its rules and the
 * rules of `validateTemplate` are the same.
 */
export function validateTemplatePackage(
  pkg: OoxmlPackage,
  schemaValue?: unknown,
  options: ValidateTemplateOptions = {}
): TemplateValidation {
  const collection = collectTemplateMarkers(pkg, options);
  const { markers } = collection;
  const problems: TemplateProblem[] = collection.problems.map((problem) => ({
    ...problem,
    ...(problem.marker === undefined ? {} : { path: markers[problem.marker]?.path.text }),
  }));
  const at = (marker: TemplateMarker) => ({
    marker: marker.index,
    path: marker.path.text,
    partName: marker.partName,
    ...(marker.form === 'control' ? { tag: marker.tag, nodeId: marker.node.id } : {}),
  });

  const unsupportedContent = unsupportedPrototypeContent(markers);
  for (const marker of markers) {
    if (
      (marker.kind === 'list' || marker.kind === 'if' || marker.kind === 'unless') &&
      isInsideField(marker, markers)
    ) {
      problems.push({ code: 'marker-inside-field', severity: 'error', ...at(marker) });
    }
    if (marker.form !== 'control') continue;

    const mismatch = controlMismatch(marker);
    if (mismatch) {
      problems.push({
        code: 'marker-control-mismatch',
        severity: 'error',
        ...at(marker),
        detail: mismatch,
      });
    }
    if (marker.kind !== 'list' || !marker.prototype) continue;

    if (marker.listDepth > MAX_TEMPLATE_LIST_DEPTH) {
      problems.push({ code: 'list-too-deep', severity: 'error', ...at(marker) });
    }
    const { prototype } = marker;
    if (prototype.itemCount === 0 || prototype.nodes.length === 0) {
      problems.push({ code: 'empty-list-prototype', severity: 'error', ...at(marker) });
    }
    if (prototype.itemCount > 1) {
      problems.push({
        code: 'extra-list-items',
        severity: 'warning',
        ...at(marker),
        detail: String(prototype.itemCount),
      });
    }
    const unsupported = unsupportedContent.get(marker);
    if (unsupported) {
      problems.push({
        code: 'unsupported-prototype-content',
        severity: 'error',
        ...at(marker),
        detail: unsupported,
      });
    }
  }

  if (schemaValue !== undefined) {
    const read = readTemplateSchema(schemaValue);
    problems.push(...read.problems);
    if (read.schema) matchSchema(read.schema, markers, problems, at);
  }

  return Object.freeze({
    markers,
    fonts: templateFonts(pkg),
    problems: Object.freeze(problems.map((problem) => Object.freeze(problem))),
  });
}

function matchSchema(
  schema: TemplateSchema,
  markers: readonly TemplateMarker[],
  problems: TemplateProblem[],
  at: (marker: TemplateMarker) => Partial<TemplateProblem>
): void {
  const used = new Set<string>();
  for (const marker of markers) {
    if (marker.form === 'control' && isTemplateAggregateKind(marker.kind)) {
      matchAggregate(schema, marker, markers, problems, at, used);
      continue;
    }
    if (marker.form === 'control' && marker.comparison) {
      // A comparison reads its path as a value, so the schema type must fit the literal.
      const key = schemaKeyOf(marker, markers);
      used.add(key);
      const field = schema.fields.get(key);
      if (field && !literalMatches(marker.comparison.literal, field.format.type)) {
        problems.push({
          code: 'invalid-comparison',
          severity: 'error',
          ...at(marker),
          detail: `${marker.comparison.literal.type}-against-${field.format.type}`,
        });
      }
      continue;
    }
    if (marker.kind !== 'field' && marker.kind !== 'keyword' && marker.kind !== 'image') continue;
    const key = schemaKeyOf(marker, markers);
    used.add(key);
    if (!schema.fields.has(key)) {
      problems.push({
        code: 'unknown-field',
        severity: 'warning',
        ...at(marker),
        detail: key,
      });
    }
  }
  for (const key of schema.fields.keys()) {
    if (!used.has(key)) problems.push({ code: 'unused-field', severity: 'warning', path: key });
  }
}

/**
 * Check an aggregate marker against the schema catalog: its path must reach a list, and a
 * numeric aggregate must read a `number` or `currency` field.
 */
function matchAggregate(
  schema: TemplateSchema,
  marker: TemplateControlMarker,
  markers: readonly TemplateMarker[],
  problems: TemplateProblem[],
  at: (marker: TemplateMarker) => Partial<TemplateProblem>,
  used: Set<string>
): void {
  const resolved = templateAggregateKey(
    schemaCatalog(schema),
    listScopeOf(marker, markers),
    marker.path
  );
  if (resolved.status === 'unknown') {
    problems.push({
      code: 'unknown-field',
      severity: 'warning',
      ...at(marker),
      detail: resolved.key,
    });
    return;
  }
  used.add(resolved.key);
  if (!resolved.reachesList) {
    problems.push({
      code: 'aggregate-without-list',
      severity: 'error',
      ...at(marker),
      detail: resolved.key,
    });
    return;
  }
  if (marker.kind !== 'count' && resolved.type !== 'number' && resolved.type !== 'currency') {
    problems.push({
      code: 'aggregate-type',
      severity: 'error',
      ...at(marker),
      detail: resolved.type,
    });
  }
}

/**
 * Validate a template and an optional schema. Reads the template through the bounded package
 * reader and changes neither input. A package that cannot be read gives one
 * `invalid-template` error.
 */
export function validateTemplate(
  template: Uint8Array,
  schema?: unknown,
  options: ValidateTemplateOptions = {}
): TemplateValidation {
  const read = readOoxmlPackage(template);
  if (!read.ok) {
    return Object.freeze({
      markers: [],
      fonts: [],
      problems: [
        Object.freeze({
          code: 'invalid-template' as const,
          severity: 'error' as const,
          detail: read.reason,
        }),
      ],
    });
  }
  return validateTemplatePackage(read.package, schema, options);
}
