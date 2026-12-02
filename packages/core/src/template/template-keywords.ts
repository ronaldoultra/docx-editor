// The `{{ path }}` keyword scanner (design D9).
//
// The scanner reads a paragraph's text as the text ops address it (`paragraphModelTextOf`),
// across runs, so a keyword that Word split over several runs is still one keyword, and its
// offsets are the offsets a fill op uses. It scans the text once, left to right, with
// `indexOf` and character codes, never a regex.
//
// A keyword must sit inside one inline context: the same content control, hyperlink, simple
// field, and tracked change. A candidate whose path is valid but that crosses a context edge,
// or that holds a complex field, stays text and gives an `invalid-keyword` warning. Text
// between `{{` and `}}` that is not a valid path stays text with no problem, so ordinary
// braces are safe.

import { FIELD_ATOM_CHAR } from '../store/package/field-nodes.ts';
import { isContentRevisionKind } from '../store/package/ooxml-shared.ts';
import type {
  OoxmlContentControlNode,
  OoxmlNode,
  OoxmlParagraphNode,
} from '../store/package/ooxml-tree.ts';
import { paragraphModelTextOf } from '../store/store/paragraph-model-text.ts';
import { segmentsOf } from '../store/store/tree-op-segments.ts';
import {
  MAX_TEMPLATE_PATH_LENGTH,
  parseTemplateDataPath,
  type TemplateDataPath,
} from './template-tag.ts';

/** Spaces a keyword may hold around its path, in all. More makes it plain text. */
const MAX_KEYWORD_PADDING = 64;

/** The deepest inline nesting the context walk follows. Deeper content keeps its parent's. */
const MAX_INLINE_DEPTH = 64;

/** Where a run sits: its innermost boundary container, and the controls around it. */
interface InlineContext {
  /** The innermost content control, hyperlink, simple field, or tracked change, or null. */
  readonly boundary: OoxmlNode | null;
  /** The content controls around the run, outermost first. */
  readonly controls: readonly OoxmlContentControlNode[];
}

const PARAGRAPH_CONTEXT: InlineContext = Object.freeze({ boundary: null, controls: [] });

/** A keyword in one paragraph. Offsets are model offsets of the whole `{{ … }}` text. */
export interface TemplateKeyword {
  readonly start: number;
  readonly end: number;
  readonly path: TemplateDataPath;
  /** The keyword text as written, such as `{{ customer.name }}`. */
  readonly text: string;
  /** The content controls around the keyword, outermost first. */
  readonly controls: readonly OoxmlContentControlNode[];
}

/** A candidate with a valid path that crosses a context edge or a field. */
export interface TemplateInvalidKeyword {
  readonly start: number;
  readonly end: number;
  readonly detail: 'crosses-boundary' | 'crosses-field';
}

export interface TemplateParagraphKeywords {
  readonly keywords: readonly TemplateKeyword[];
  readonly invalid: readonly TemplateInvalidKeyword[];
}

function isBoundary(node: OoxmlNode): boolean {
  return (
    node.kind === 'contentControl' ||
    node.kind === 'hyperlink' ||
    node.kind === 'fldSimple' ||
    isContentRevisionKind(node.kind)
  );
}

/** The inline context of every run of a paragraph, by run id, in one walk. */
function runContextsOf(paragraph: OoxmlParagraphNode): Map<string, InlineContext> {
  const contexts = new Map<string, InlineContext>();
  const walk = (node: OoxmlNode, context: InlineContext, depth: number): void => {
    if (node.kind === 'textValue' || depth > MAX_INLINE_DEPTH) return;
    for (const child of node.children) {
      if (child.kind === 'textValue' || child.kind === 'paragraph') continue;
      if (child.kind === 'run') {
        contexts.set(child.id, context);
        continue;
      }
      // A simple field is itself the unit its atom names, as well as a container of runs.
      if (child.kind === 'fldSimple') contexts.set(child.id, context);
      const inner: InlineContext = isBoundary(child)
        ? {
            boundary: child,
            controls:
              child.kind === 'contentControl' ? [...context.controls, child] : context.controls,
          }
        : context;
      walk(child, inner, depth + 1);
    }
  };
  walk(paragraph, PARAGRAPH_CONTEXT, 0);
  return contexts;
}

function isSpace(code: number): boolean {
  return code === 0x20;
}

/** The path between `{{` and `}}`, without its spaces, or null when it is too long. */
function innerPath(text: string, from: number, to: number): string | null {
  if (to - from > MAX_TEMPLATE_PATH_LENGTH + MAX_KEYWORD_PADDING) return null;
  let start = from;
  let end = to;
  while (start < end && isSpace(text.charCodeAt(start))) start += 1;
  while (end > start && isSpace(text.charCodeAt(end - 1))) end -= 1;
  return text.slice(start, end);
}

/**
 * Every `{{ path }}` keyword of a paragraph, plus the candidates that cross a context edge or
 * a field. Nested paragraphs, such as text box content, are not part of this paragraph.
 */
export function scanParagraphKeywords(paragraph: OoxmlParagraphNode): TemplateParagraphKeywords {
  const text = paragraphModelTextOf(paragraph);
  const keywords: TemplateKeyword[] = [];
  const invalid: TemplateInvalidKeyword[] = [];
  if (!text.includes('{{')) return { keywords, invalid };

  const runContexts = runContextsOf(paragraph);
  const contextAt: InlineContext[] = new Array<InlineContext>(text.length);
  for (const segment of segmentsOf(paragraph)) {
    const context = runContexts.get(segment.runId) ?? PARAGRAPH_CONTEXT;
    for (let offset = segment.start; offset < segment.end && offset < text.length; offset += 1) {
      contextAt[offset] = context;
    }
  }

  let open = text.indexOf('{{');
  let close = -1;
  while (open >= 0) {
    // Keep a `}}` found for an earlier `{{` while it is still after this one, so a run of
    // `{{{{{{…}}` does not search for the same `}}` again from each `{{`.
    if (close < open + 2) close = text.indexOf('}}', open + 2);
    if (close < 0) break;
    // The `{{` nearest to the `}}` opens the keyword, so `{{ a {{ b }}` holds `{{ b }}`.
    const nextOpen = text.indexOf('{{', open + 2);
    if (nextOpen >= 0 && nextOpen < close) {
      open = nextOpen;
      continue;
    }
    const end = close + 2;
    const pathText = innerPath(text, open + 2, close);
    if (pathText !== null) {
      if (pathText.includes(FIELD_ATOM_CHAR)) {
        if (parseTemplateDataPath(pathText.split(FIELD_ATOM_CHAR).join('')).ok) {
          invalid.push({ start: open, end, detail: 'crosses-field' });
        }
      } else {
        const parsed = parseTemplateDataPath(pathText);
        if (parsed.ok) {
          const context = contextAt[open] ?? PARAGRAPH_CONTEXT;
          let same = true;
          for (let offset = open + 1; offset < end; offset += 1) {
            if ((contextAt[offset] ?? PARAGRAPH_CONTEXT).boundary !== context.boundary) {
              same = false;
              break;
            }
          }
          if (same) {
            keywords.push(
              Object.freeze({
                start: open,
                end,
                path: parsed.path,
                text: text.slice(open, end),
                controls: context.controls,
              })
            );
          } else {
            invalid.push({ start: open, end, detail: 'crosses-boundary' });
          }
        }
      }
    }
    open = text.indexOf('{{', end);
  }
  return { keywords, invalid };
}
