// The design view that the template designer hands to the surface (design D6).
//
// It reads each control tag with the `template` lane grammar. A `dx:` tag that the grammar
// refuses still gets a label, of kind `invalid`, so the person sees the broken marker where
// it is. A tag without the `dx:` prefix is not a marker and gets no chrome.

import type * as TemplateLane from '../template/index.ts';
import type { TemplateDesignView, TemplateMarkerChrome } from './surface-template-design.ts';

/** The kind of a design label: a marker kind, or `invalid` for a tag that cannot be read. */
export type TemplateDesignLabelKind = TemplateLane.TemplateMarkerKind | 'invalid';

/**
 * Builds the label text from the kind and the written path. The path of a condition with a
 * comparison holds the comparison too, such as `valor < 0`.
 */
export type TemplateDesignLabel = (kind: TemplateDesignLabelKind, path: string) => string;

/** The kind text of the default label. A sum shows the sign `Σ`; other kinds their keyword. */
function defaultKindText(kind: TemplateDesignLabelKind): string {
  return kind === 'sum' ? 'Σ' : kind;
}

/**
 * The default label: the kind keyword and the path, such as `list dias`, `Σ vendas.TOTAL`, or
 * `if valor < 0`.
 */
export const defaultTemplateDesignLabel: TemplateDesignLabel = (kind, path) =>
  path === '' ? defaultKindText(kind) : `${defaultKindText(kind)} ${path}`;

/** The marker kinds that wrap a row band, and so get a bracket on a row-level control. */
const BAND_KINDS: ReadonlySet<string> = new Set(['list', 'if', 'unless']);

/**
 * The longest raw tag text an invalid label shows. Tags come from the file, so the label
 * never copies more than this; the painter cuts the text again to its own limit.
 */
const MAX_INVALID_TAG_TEXT = 120;

/** Create the design view over the template lane grammar. */
export function templateDesignView(
  template: Pick<
    typeof TemplateLane,
    'parseTemplateTag' | 'TEMPLATE_TAG_PREFIX' | 'templateComparisonLabel'
  >,
  label: TemplateDesignLabel = defaultTemplateDesignLabel
): TemplateDesignView {
  return {
    markerOf(tag: string): TemplateMarkerChrome | null {
      const parse = template.parseTemplateTag(tag);
      if (parse.status === 'not-marker') return null;
      if (parse.status === 'marker') {
        return {
          kind: parse.kind,
          text: label(
            parse.kind,
            parse.comparison
              ? template.templateComparisonLabel(parse.path.text, parse.comparison)
              : parse.path.text
          ),
          band: BAND_KINDS.has(parse.kind),
        };
      }
      const raw = tag.slice(template.TEMPLATE_TAG_PREFIX.length, MAX_INVALID_TAG_TEXT);
      return { kind: 'invalid', text: label('invalid', raw), band: false };
    },
  };
}
