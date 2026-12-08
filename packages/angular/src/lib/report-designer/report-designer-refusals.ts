// The translated message of a refused designer action, shared by the `<docx-report-designer>`
// panes.

import type { TemplateDesignerResult } from '@docx-editor.dev/core/editor';
import type { TFunction, TranslationKey } from '@docx-editor.dev/core/i18n';

/** The translation key of each designer refusal code. */
const REFUSAL_KEYS: Readonly<Record<string, TranslationKey>> = {
  'no-document': 'report.refusal.noDocument',
  'invalid-path': 'report.refusal.invalidPath',
  'out-of-scope': 'report.refusal.outOfScope',
  'invalid-level': 'report.refusal.invalidLevel',
  'not-a-list': 'report.refusal.notAList',
  'not-an-image': 'report.refusal.notAnImage',
  'unknown-marker': 'report.refusal.unknownMarker',
  'not-collapsed': 'report.refusal.notCollapsed',
  'no-table-here': 'report.refusal.noTableHere',
  'aggregate-without-list': 'report.refusal.aggregateWithoutList',
  'aggregate-type': 'report.refusal.aggregateType',
  'invalid-comparison': 'report.refusal.invalidComparison',
  'not-in-header-footer': 'report.refusal.notInHeaderFooter',
  // The drop check: a position that the person cannot edit, or not on the open story.
  locked: 'report.refusal.locked',
  bound: 'report.refusal.locked',
  notFound: 'report.refusal.outsidePage',
  'outside-page': 'report.refusal.outsidePage',
};

/** A designer result, or a drop target refusal. */
type DesignerOutcome =
  | Pick<Extract<TemplateDesignerResult, { ok: true }>, 'ok'>
  | { readonly ok: false; readonly code: string };

/** The status text of a designer result: `''` on success, the translated refusal otherwise. */
export function refusalMessage(t: TFunction, result: DesignerOutcome): string {
  if (result.ok) return '';
  return t(
    Object.hasOwn(REFUSAL_KEYS, result.code)
      ? REFUSAL_KEYS[result.code]!
      : 'report.refusal.invalidLevel'
  );
}
