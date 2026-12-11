// The walk of one story during fill (design D4).
//
// The walk reads the working story part of the open transaction, finds each `dx:` control,
// and stages the tree op that fills it. Ids of nodes outside an op's control stay the same,
// so the walk can keep the nodes it read before the op.
//
// Every value is host data and every tag comes from the template, so both are untrusted. A
// lookup reads own data properties only, a value is cut of control characters before it is
// written, and a string over the limit refuses the fill.

import { contentControlPropertiesOf } from '../store/package/content-control-nodes.ts';
import { findNode } from '../store/package/ooxml-edit.ts';
import type { SupportedImageMime } from '../store/package/image-resources.ts';
import type { OoxmlNode, OoxmlPart } from '../store/package/ooxml-tree.ts';
import type { TreeDocOp } from '../store/store/tree-op-types.ts';
import { formatTemplateValue } from './template-format.ts';
import { firstDrawingId, readFillImage } from './template-fill-images.ts';
import {
  expandedListCopies,
  fillListElements,
  listPrototypeLength,
  listPrototypeNodes,
} from './template-fill-list.ts';
import {
  countBlocks,
  throwIfFillAborted,
  type ResolvedFillLimits,
} from './template-fill-limits.ts';
import { emptyTableIds, isOnlyBlockOfCell } from './template-fill-structure.ts';
import { scanParagraphKeywords } from './template-keywords.ts';
import {
  liveMcBranchOf,
  rootTemplateNamespaceScope,
  templateNamespaceScopeOf,
  type TemplateNamespaceScope,
} from './template-mc-branch.ts';
import {
  hasTemplateValue,
  isTemplateTruthy,
  lookupTemplateValue,
  elementScope,
  rootScope,
  type TemplateScope,
} from './template-lookup.ts';
import type { TemplateFieldFormat, TemplateSchema } from './template-schema.ts';
import { schemaCatalog, templateAggregateKey } from './template-aggregate.ts';
import { evaluateTemplateComparison, type TemplateComparison } from './template-condition.ts';
import {
  aggregateDecimals,
  computeTemplateAggregate,
  COUNT_FORMAT,
} from './template-fill-aggregate.ts';
import {
  isTemplateAggregateKind,
  parseTemplateTag,
  type TemplateAggregateKind,
  type TemplateDataPath,
} from './template-tag.ts';

/** The deepest element nesting the walk follows. Deeper content is not filled. */
const MAX_WALK_DEPTH = 256;

/** Why a value did not fill. A field is empty; an image keeps the template picture. */
export type TemplateFillWarningCode = 'missing-value' | 'type-mismatch' | 'invalid-image';

export interface TemplateFillWarning {
  readonly code: TemplateFillWarningCode;
  /** The marker path as written, such as `customer.phone` or `$.company.name`. */
  readonly path: string;
  /** The part that holds the marker. */
  readonly partName: string;
  /** A short reason. Not a user-facing message. */
  readonly detail?: string;
}

/** Why a fill returned no bytes. */
export type TemplateFillRejectionCode =
  | 'invalid-template'
  | 'invalid-option'
  | 'missing-value'
  | 'type-mismatch'
  | 'limit-exceeded'
  | 'fill-failed';

export interface TemplateFillRejection {
  readonly code: TemplateFillRejectionCode;
  readonly path?: string;
  readonly partName?: string;
  /** A short reason. Not a user-facing message. */
  readonly detail?: string;
}

/** What every story of one fill shares. */
export interface FillStoryState {
  readonly data: unknown;
  readonly schema: TemplateSchema | null;
  readonly locale: string;
  /** The text of every `dx:sys:now` of the fill, resolved one time (design D5). */
  readonly issuedAt: string;
  readonly strict: boolean;
  /** False leaves `{{ path }}` keyword text unchanged. */
  readonly keywords: boolean;
  readonly warnings: TemplateFillWarning[];
  readonly limits: ResolvedFillLimits;
  readonly signal: AbortSignal | undefined;
  /** The blocks and rows of the stories so far, with every list copy counted. */
  blocks: number;
  /** The first rejection. The walk stops once it is set. */
  failure: TemplateFillRejection | null;
}

/** The open transaction of one story. */
export interface FillStoryTransaction {
  readonly partName: string;
  /** Stage one op. False once the transaction has failed. */
  apply(op: TreeDocOp): boolean;
  /** Queue an image for `replaceImage`, which runs after the story transaction. */
  image(job: FillImageJob): void;
  /** The story part with every staged op applied. */
  part(): OoxmlPart;
}

/** One picture to replace after the story transaction. */
export interface FillImageJob {
  readonly drawingNodeId: string;
  readonly path: TemplateDataPath;
  readonly bytes: Uint8Array;
  readonly mime: SupportedImageMime;
}

/** Where the walk is: the data scope and the schema key of the enclosing list. */
interface WalkFrame {
  readonly scope: TemplateScope;
  /** The schema key of the innermost enclosing list, such as `dias[].vendas[]`, or ''. */
  readonly listKey: string;
  /** The namespace bindings in effect, for the live branch of an `mc:AlternateContent`. */
  readonly namespaces: TemplateNamespaceScope;
}

/** The schema key of a value path in a frame. A `$.` path starts again at the root. */
function schemaKeyIn(frame: WalkFrame, path: TemplateDataPath): string {
  const own = path.segments.join('.');
  return path.root || frame.listKey === '' ? own : `${frame.listKey}.${own}`;
}

function isRemovedCharacter(code: number): boolean {
  if (code === 0x09 || code === 0x0a) return false;
  return code < 0x20 || (code >= 0x7f && code <= 0x9f) || code === 0xfffe || code === 0xffff;
}

/**
 * The text a value writes: `\r\n` and `\r` become `\n`, other control characters and lone
 * surrogates go. One pass, no regex.
 */
export function cleanFillText(text: string): string {
  let clean = '';
  let start = 0;
  for (let index = 0; index < text.length; index += 1) {
    const code = text.charCodeAt(index);
    let keep: string | null = null;
    if (code === 0x0d) {
      keep = text.charCodeAt(index + 1) === 0x0a ? '' : '\n';
    } else if (isRemovedCharacter(code)) {
      keep = '';
    } else if (code >= 0xd800 && code <= 0xdbff) {
      const next = text.charCodeAt(index + 1);
      if (next >= 0xdc00 && next <= 0xdfff) {
        index += 1;
        continue;
      }
      keep = '';
    } else if (code >= 0xdc00 && code <= 0xdfff) {
      keep = '';
    }
    if (keep === null) continue;
    clean += text.slice(start, index) + keep;
    start = index + 1;
  }
  return start === 0 ? text : clean + text.slice(start);
}

/** Fill every marker of one story. Sets `state.failure` and stops on a rejection. */
export function fillStory(state: FillStoryState, transaction: FillStoryTransaction): void {
  const frame: WalkFrame = {
    scope: rootScope(state.data),
    listKey: '',
    namespaces: rootTemplateNamespaceScope(),
  };

  const warn = (code: TemplateFillWarningCode, path: TemplateDataPath, detail?: string) => {
    // Strict mode refuses a missing value or a type mismatch; an invalid image only warns.
    if (state.strict && code !== 'invalid-image') {
      state.failure = {
        code,
        path: path.text,
        partName: transaction.partName,
        ...(detail ? { detail } : {}),
      };
      return;
    }
    state.warnings.push({
      code,
      path: path.text,
      partName: transaction.partName,
      ...(detail ? { detail } : {}),
    });
  };

  const limitExceeded = (path: TemplateDataPath, detail: string): void => {
    state.failure = {
      code: 'limit-exceeded',
      path: path.text,
      partName: transaction.partName,
      detail,
    };
  };

  const apply = (op: TreeDocOp, path: TemplateDataPath): void => {
    if (transaction.apply(op)) return;
    state.failure ??= { code: 'fill-failed', path: path.text, partName: transaction.partName };
  };

  /** The text of a field value, or null when the field stays empty. */
  const fieldText = (frame: WalkFrame, path: TemplateDataPath): string | null => {
    const lookup = lookupTemplateValue(frame.scope, path);
    if (!hasTemplateValue(lookup)) {
      warn('missing-value', path);
      return null;
    }
    const format = state.schema?.fields.get(schemaKeyIn(frame, path))?.format;
    const formatted = formatTemplateValue(lookup.value, format, state.locale);
    if (!formatted.ok) {
      warn('type-mismatch', path, formatted.detail);
      return null;
    }
    if (formatted.text.length > state.limits.maxStringLength) {
      limitExceeded(path, `string-over-${state.limits.maxStringLength}`);
      return null;
    }
    return cleanFillText(formatted.text);
  };

  /** The format of an aggregate: its item field in the schema, or a whole number for `count`. */
  const aggregateFormat = (
    kind: TemplateAggregateKind,
    frame: WalkFrame,
    path: TemplateDataPath
  ): TemplateFieldFormat | undefined => {
    if (kind === 'count') return COUNT_FORMAT;
    if (!state.schema) return undefined;
    const resolved = templateAggregateKey(schemaCatalog(state.schema), frame.listKey, path);
    if (resolved.status !== 'resolved') return undefined;
    const format = state.schema.fields.get(resolved.key)?.format;
    return format?.type === 'number' || format?.type === 'currency' ? format : undefined;
  };

  /** The text of an aggregate value, or null when the control stays empty (design D4). */
  const aggregateText = (
    kind: TemplateAggregateKind,
    frame: WalkFrame,
    path: TemplateDataPath
  ): string | null => {
    const format = aggregateFormat(kind, frame, path);
    const result = computeTemplateAggregate(
      kind,
      frame.scope,
      path,
      aggregateDecimals(format),
      state.limits
    );
    if (!result.ok) {
      limitExceeded(path, result.detail);
      return null;
    }
    if (result.mismatch) {
      warn('type-mismatch', path, 'aggregate-skipped-value');
      if (state.failure) return null;
    }
    if (result.value === null) {
      warn('missing-value', path);
      return null;
    }
    const formatted = formatTemplateValue(result.value, format, state.locale);
    return formatted.ok ? formatted.text : null;
  };

  /** True when a condition keeps its content: its comparison or truthy test, by kind. */
  const conditionKeeps = (
    kind: 'if' | 'unless',
    frame: WalkFrame,
    path: TemplateDataPath,
    comparison: TemplateComparison | undefined
  ): boolean => {
    const lookup = lookupTemplateValue(frame.scope, path);
    let test: boolean;
    if (comparison) {
      const result = evaluateTemplateComparison(comparison, lookup);
      if (result === 'type-mismatch') warn('type-mismatch', path, 'comparison');
      test = result === true;
    } else {
      test = isTemplateTruthy(lookup);
    }
    return test === (kind === 'if');
  };

  /**
   * Replace each keyword of a paragraph with its value (design D9). The keywords come from one
   * scan before any of them is filled, and fill runs from the last to the first, so the
   * offsets stay valid and a value that holds keyword text is not filled again.
   */
  const fillKeywords = (paragraphId: string, frame: WalkFrame): void => {
    const paragraph = findNode(transaction.part(), paragraphId);
    if (!paragraph || paragraph.kind !== 'paragraph') return;
    const { keywords } = scanParagraphKeywords(paragraph);
    for (let index = keywords.length - 1; index >= 0 && !state.failure; index -= 1) {
      const keyword = keywords[index]!;
      const text = fieldText(frame, keyword.path) ?? '';
      if (state.failure) return;
      // The value goes in front of the keyword with a right bias, so it joins the run of the
      // first keyword character and takes its formatting. Then the keyword text goes.
      let offset = keyword.start;
      let start = 0;
      for (let at = 0; at <= text.length && !state.failure; at += 1) {
        if (at < text.length && text.charCodeAt(at) !== 0x09) continue;
        // A line break is `\v` in written text; `\n` would be a paragraph mark.
        const piece = text.slice(start, at).replaceAll('\n', '\v');
        const bias = offset === keyword.start ? ('right' as const) : ('left' as const);
        if (piece.length > 0) {
          apply({ op: 'insertText', paragraphId, offset, text: piece, bias }, keyword.path);
          offset += piece.length;
        }
        if (at < text.length) {
          apply({ op: 'insertTab', paragraphId, offset, bias }, keyword.path);
          offset += 1;
        }
        start = at + 1;
      }
      const length = keyword.end - keyword.start;
      apply({ op: 'deleteText', paragraphId, start: offset, end: offset + length }, keyword.path);
    }
  };

  /** Remove a control and its content. The last block of a cell stays as an empty paragraph. */
  const removeWithContent = (controlId: string, path: TemplateDataPath): void => {
    const op: TreeDocOp = isOnlyBlockOfCell(transaction.part(), controlId)
      ? { op: 'fillContentControlText', controlId, text: '' }
      : { op: 'removeContentControl', controlId, keepContent: false };
    apply(op, path);
  };

  /**
   * Repeat a list prototype once for each element, then fill each copy against its element.
   * Outer lists expand before the lists inside their copies (design D4).
   */
  const fillList = (
    control: OoxmlNode,
    path: TemplateDataPath,
    frame: WalkFrame,
    depth: number
  ): void => {
    const lookup = lookupTemplateValue(frame.scope, path);
    const read = fillListElements(
      lookup.found ? lookup.value : undefined,
      state.limits.maxListElements
    );
    if (!read.ok) {
      if (read.code === 'limit-exceeded') {
        limitExceeded(path, read.detail);
        return;
      }
      warn('type-mismatch', path, read.detail);
    }
    const elements = read.ok ? read.elements : [];
    if (state.failure) return;
    if (elements.length === 0) {
      removeWithContent(control.id, path);
      return;
    }

    // Count the copies before they exist, so an oversized fill refuses before it allocates.
    const added = countBlocks(listPrototypeNodes(control)) * (elements.length - 1);
    if (state.blocks + added > state.limits.maxBlocks) {
      limitExceeded(path, `blocks-over-${state.limits.maxBlocks}`);
      return;
    }
    state.blocks += added;
    const prototypeLength = listPrototypeLength(control);
    apply({ op: 'expandRepeatingSection', controlId: control.id, count: elements.length }, path);
    if (state.failure) return;
    const expanded = findNode(transaction.part(), control.id);
    const copies = expanded && expandedListCopies(expanded, elements.length, prototypeLength);
    if (!copies) {
      state.failure = {
        code: 'fill-failed',
        path: path.text,
        partName: transaction.partName,
        detail: 'list-copies',
      };
      return;
    }
    const listKey = `${schemaKeyIn(frame, path)}[]`;
    for (let index = 0; index < copies.length && !state.failure; index += 1) {
      const itemFrame: WalkFrame = {
        scope: elementScope(frame.scope, elements[index]),
        listKey,
        namespaces: frame.namespaces,
      };
      for (const node of copies[index]!) visit(node, itemFrame, depth + 1);
    }
  };

  /** Check an image value and queue it. A missing or invalid image keeps the template picture. */
  const queueImage = (control: OoxmlNode, path: TemplateDataPath, frame: WalkFrame): void => {
    const lookup = lookupTemplateValue(frame.scope, path);
    if (!hasTemplateValue(lookup)) {
      warn('missing-value', path);
      return;
    }
    const drawingNodeId = firstDrawingId(control);
    if (!drawingNodeId) {
      warn('invalid-image', path, 'no-template-picture');
      return;
    }
    const image = readFillImage(lookup.value, state.limits.maxImageBytes);
    if (!image.ok) {
      warn('invalid-image', path, image.detail);
      return;
    }
    transaction.image({ drawingNodeId, path, bytes: image.bytes, mime: image.mime });
  };

  const visit = (node: OoxmlNode, inherited: WalkFrame, depth: number): void => {
    if (state.failure || node.kind === 'textValue' || depth > MAX_WALK_DEPTH) return;
    throwIfFillAborted(state.signal);
    const namespaces = templateNamespaceScopeOf(inherited.namespaces, node);
    const frame = namespaces === inherited.namespaces ? inherited : { ...inherited, namespaces };
    // Fill only the live copy of a text box story. Save copies it over the other copy.
    const branch = liveMcBranchOf(node, namespaces);
    if (branch !== undefined) {
      if (branch) visit(branch, frame, depth + 1);
      return;
    }
    if (node.kind === 'paragraph' && state.keywords) {
      // Keywords first, from the template text, so a field value is never read as a keyword.
      // Then the controls of the paragraph, read again after the text ops.
      fillKeywords(node.id, frame);
      const current = findNode(transaction.part(), node.id);
      if (!current || current.kind === 'textValue') return;
      for (const child of current.children) visit(child, frame, depth + 1);
      return;
    }
    if (node.kind === 'contentControl') {
      const parsed = parseTemplateTag(contentControlPropertiesOf(node).tag ?? '');
      if (parsed.status === 'marker' && parsed.kind === 'field') {
        const text = fieldText(frame, parsed.path);
        if (state.failure) return;
        apply({ op: 'fillContentControlText', controlId: node.id, text: text ?? '' }, parsed.path);
        return;
      }
      if (parsed.status === 'marker' && parsed.kind === 'sys') {
        // The only system field is `now`. It never reads the data.
        apply(
          { op: 'fillContentControlText', controlId: node.id, text: state.issuedAt },
          parsed.path
        );
        return;
      }
      if (parsed.status === 'marker' && isTemplateAggregateKind(parsed.kind)) {
        const text = aggregateText(parsed.kind, frame, parsed.path);
        if (state.failure) return;
        apply({ op: 'fillContentControlText', controlId: node.id, text: text ?? '' }, parsed.path);
        return;
      }
      if (parsed.status === 'marker' && (parsed.kind === 'if' || parsed.kind === 'unless')) {
        // A `dx:if` whose test fails, or a `dx:unless` whose test holds, goes with its content:
        // inline text, blocks, or table rows, by the level of the control.
        const keeps = conditionKeeps(parsed.kind, frame, parsed.path, parsed.comparison);
        if (state.failure) return;
        if (!keeps) {
          removeWithContent(node.id, parsed.path);
          return;
        }
      }
      if (parsed.status === 'marker' && parsed.kind === 'image') {
        queueImage(node, parsed.path, frame);
        return;
      }
      if (parsed.status === 'marker' && parsed.kind === 'list') {
        fillList(node, parsed.path, frame, depth);
        return;
      }
    }
    for (const child of node.children) visit(child, frame, depth + 1);
  };

  const root = transaction.part().root;
  state.blocks += countBlocks([root]);
  if (state.blocks > state.limits.maxBlocks) {
    state.failure = {
      code: 'limit-exceeded',
      partName: transaction.partName,
      detail: `blocks-over-${state.limits.maxBlocks}`,
    };
    return;
  }
  visit(root, frame, 0);
  if (state.failure) return;

  // A table whose rows all went is removed: a table needs one row.
  for (const tableId of emptyTableIds(transaction.part())) {
    if (!transaction.apply({ op: 'deleteBlock', blockId: tableId })) {
      state.failure = {
        code: 'fill-failed',
        partName: transaction.partName,
        detail: 'empty-table',
      };
      return;
    }
  }
}
