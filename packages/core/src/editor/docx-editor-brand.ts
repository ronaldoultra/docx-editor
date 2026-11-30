// The client brand: the `applyBrand` command and the open-time `brandDocumentBytes`.
//
// The package lane (`store/package/brand-*.ts`) owns the markup and the checks. This lane
// finds the narrowest content width of the document for the logo clamp, runs the checks, and
// commits the write as one package undo unit. `brandDocumentBytes` runs the same write on
// bytes before the engine opens them, so an automatic apply is not an undo step.
import type { ExecResult } from '../contracts/editor.ts';
import type {
  DocxBrand,
  DocxBrandApplyPolicy,
  DocxBrandBytesResult,
} from '../contracts/editor-brand.ts';
import type { PaginatedSurface } from './paginated-surface-contract.ts';
import type { SurfaceLifecycleOp } from './surface-hf-editing.ts';
import {
  readOoxmlPackage,
  writeOoxmlPackageKeepingRevisionIds,
  type OoxmlPackage,
} from '../store/package/ooxml-package.ts';
import { collectSectionPropertyNodes } from '../store/package/hf-references.ts';
import { applyHeaderFooterLifecycleOp } from '../store/package/hf-lifecycle.ts';
import { contentWidthTwips } from '../store/package/brand-furniture.ts';
import { readPackageBrandId } from '../store/package/brand-package.ts';
import {
  validatePackageBrand,
  type PackageBrandValidation,
} from '../store/package/brand-validate.ts';

const TWIPS_PER_POINT = 20;

/** The narrowest content width of the package's sections, in points. */
function narrowestContentWidthPt(pkg: OoxmlPackage): number {
  const main = pkg.parts.get(pkg.mainDocumentPart);
  const sections = main ? collectSectionPropertyNodes(main.root) : [];
  let twips = sections.length === 0 ? contentWidthTwips(null) : Number.POSITIVE_INFINITY;
  for (const sectPr of sections) twips = Math.min(twips, contentWidthTwips(sectPr));
  return twips / TWIPS_PER_POINT;
}

function checkBrand(brand: unknown, pkg: OoxmlPackage | null): PackageBrandValidation {
  return validatePackageBrand(brand, pkg ? narrowestContentWidthPt(pkg) : 1);
}

/**
 * Why `brand` cannot be applied, or null when it can. The logo clamp needs the document, so
 * this checks only what refuses a brand; `execApplyBrand` checks again with the real width.
 */
export function brandRefusal(brand: unknown): string | null {
  if (brand === null) return null;
  const checked = checkBrand(brand, null);
  return checked.ok ? null : checked.reason;
}

/** `applyBrand`: one package write and one undo step, or a refusal that writes nothing. */
export function execApplyBrand(mounted: PaginatedSurface, brand: DocxBrand | null): ExecResult {
  if (typeof mounted.applyHeaderFooterLifecycle !== 'function')
    return { ok: false, code: 'unsupported', reason: 'brands are not available' };
  const pkg = mounted.session.currentPackage();
  let op: SurfaceLifecycleOp;
  if (brand === null) {
    if (readPackageBrandId(pkg) === null) return { ok: true, changed: false };
    op = { op: 'applyDocumentBrand', brand: null };
  } else {
    const checked = checkBrand(brand, pkg);
    if (!checked.ok) return { ok: false, code: 'invalidArgs', reason: checked.reason };
    op = { op: 'applyDocumentBrand', brand: checked.write };
  }
  const result = mounted.applyHeaderFooterLifecycle(op);
  if (!result.ok)
    return {
      ok: false,
      code: result.reason === 'locked' ? 'locked' : 'invalidArgs',
      reason: `the brand was not written: ${result.reason}`,
    };
  return { ok: true, changed: true };
}

/**
 * Applies `brand` to DOCX bytes before an editor opens them, so the apply is not an undo step.
 *
 * `policy` sets when the brand applies: `'open'` applies it to every document, `'blank'` skips
 * a document that already carries a brand content control, and `'manual'` never applies it.
 * A skipped document returns its own bytes with `applied: false`. A brand that is not valid,
 * or bytes that are not a readable package, return a refusal.
 *
 * @example
 * ```ts
 * const result = brandDocumentBytes(blankDocumentBytes(), brand, 'blank');
 * const editor = createDocxEditor({ document: result.ok ? result.bytes : bytes });
 * ```
 *
 * @public
 */
export function brandDocumentBytes(
  bytes: Uint8Array,
  brand: DocxBrand | null,
  policy: DocxBrandApplyPolicy = 'blank'
): DocxBrandBytesResult {
  if (brand === null || policy === 'manual') return { ok: true, bytes, applied: false };
  const read = readOoxmlPackage(bytes);
  if (!read.ok) return { ok: false, code: 'unsupported', reason: 'the document cannot be read' };
  const pkg = read.package;
  if (policy === 'blank' && readPackageBrandId(pkg) !== null)
    return { ok: true, bytes, applied: false };
  const checked = checkBrand(brand, pkg);
  if (!checked.ok) return { ok: false, code: 'invalidArgs', reason: checked.reason };
  const result = applyHeaderFooterLifecycleOp(pkg, {
    op: 'applyDocumentBrand',
    brand: checked.write,
  });
  if (!result.ok)
    return {
      ok: false,
      code: 'invalidArgs',
      reason: `the brand was not written: ${result.detail ?? result.reason}`,
    };
  return { ok: true, bytes: writeOoxmlPackageKeepingRevisionIds(result.package), applied: true };
}
