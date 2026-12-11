// DOCX to PDF with pdfkit, over the shared export session. Runs in browsers and in Node.js.
//
// Layout is measured with the same faces that the PDF embeds. Paint then copies the published
// geometry onto PDF pages and never breaks a line again.
import type { RevisionMarkupOptions } from '../contracts/revision-markup.ts';
import {
  openDocumentForExport,
  type ExportDocumentSource,
  type ExportSemanticLayout,
  type ExportSession,
} from '../export/export-session.ts';
import { createFixedMeasurer } from '../layout/fixed-measurer.ts';
import type { ReviewDisplayMode } from '../layout/revision-projection.ts';
import type { TextMeasurer } from '../layout/semantic-records.ts';
import { createPdfFontSet, type PdfFontFace, type PdfFontSet } from './pdf-fonts.ts';
import { createPdfMeasurer } from './pdf-measurer.ts';
import {
  PdfWarningCollector,
  type PdfExportWarning,
  type PdfPaintContext,
} from './pdf-paint-context.ts';
import { paintPage } from './pdf-paint-page.ts';
import {
  PDFDocument,
  pdfkitFaceParser,
  pdfkitStandardFont,
  type PdfStandardFontName,
} from './pdfkit-runtime.ts';

/** PDF pages are at most 200 inches on a side (ISO 32000-1, Annex C). */
const MAX_PAGE_SIDE_PT = 14_400;
/** Bound on document information strings, which come from the file. */
const MAX_INFO_LENGTH = 1024;
/** Bound on named destination names, which come from bookmarks in the file. */
const MAX_DESTINATION_NAME_LENGTH = 256;

/**
 * Layout passes at most. The first pass finds the font families; the second measures with
 * them. A third covers a family that only the second pass reached, such as a fallback.
 */
const MAX_FONT_PASSES = 3;

/** Measurement identity for layout caches and diagnostics. */
const PDF_MEASURER_PRODUCER = 'pdfkit-fontkit:1';

/** Options for {@link exportPdf}. @public */
export interface ExportPdfOptions {
  /** Which markup the PDF shows. Default: `all-markup`, the export session default. */
  readonly displayMode?: ReviewDisplayMode;
  /** Viewer markup settings, as the editor snapshot holds them. */
  readonly revisionMarkup?: RevisionMarkupOptions;
  /** Stable author color slots from the editor session. */
  readonly revisionAuthorSlots?: Readonly<Record<string, number>>;
  /**
   * Whether the PDF shows comments. Accepted for the File > Export contract. This version
   * does not paint comments yet.
   */
  readonly comments?: boolean;
  /**
   * Font faces that the host supplies. They win over the packaged substitutes for the
   * families they name. Each face measures the layout and is embedded in the PDF.
   */
  readonly fonts?: readonly PdfFontFace[];
  /**
   * Replace the font measurement. The PDF still embeds its own faces, and paint fits each
   * span into the box this measurer gave it.
   */
  readonly measurer?: TextMeasurer;
  /** Cancels layout, resource waits, and paint. */
  readonly signal?: AbortSignal;
  /** Maximum time spent waiting for image resources in one layout call. */
  readonly resourceTimeoutMs?: number;
}

/** A finished PDF. @public */
export interface ExportPdfResult {
  readonly bytes: Uint8Array;
  readonly pageCount: number;
  /** Content that the PDF could not draw as the editor draws it. */
  readonly warnings: readonly PdfExportWarning[];
}

/** A PDF export that could not start or finish. @public */
export class PdfExportError extends Error {
  constructor(
    readonly code: 'unreadable-document' | 'aborted' | 'empty-layout',
    message: string,
    options?: ErrorOptions
  ) {
    super(message, options);
    this.name = 'PdfExportError';
  }
}

function infoString(value: string | undefined): string | undefined {
  if (typeof value !== 'string') return undefined;
  const clean = value.replace(/[\u0000-\u001F\u007F]/g, ' ').trim();
  return clean === '' ? undefined : clean.slice(0, MAX_INFO_LENGTH);
}

function pageSide(value: number): number {
  return Number.isFinite(value) && value > 1 ? Math.min(value, MAX_PAGE_SIDE_PT) : 612;
}

function throwIfAborted(signal: AbortSignal | undefined): void {
  if (signal?.aborted) throw new PdfExportError('aborted', 'The PDF export was canceled.');
}

/** Destinations grouped by page, with names that are safe and unique. */
function destinationsByPage(
  layout: ExportSemanticLayout
): ReadonlyMap<number, readonly { name: string; x: number; y: number }[]> {
  const byPage = new Map<number, { name: string; x: number; y: number }[]>();
  const seen = new Set<string>();
  for (const destination of layout.destinations ?? []) {
    const name = destination.anchor.name;
    if (typeof name !== 'string' || name === '' || name.length > MAX_DESTINATION_NAME_LENGTH)
      continue;
    if (seen.has(name)) continue;
    const page = layout.pages[destination.pageIndex];
    if (!page) continue;
    seen.add(name);
    const list = byPage.get(destination.pageIndex) ?? [];
    list.push({
      name,
      x: page.contentBox.x - page.box.x + destination.pageContent.x,
      y: page.contentBox.y - page.box.y + destination.pageContent.y,
    });
    byPage.set(destination.pageIndex, list);
  }
  return byPage;
}

async function collect(doc: PDFKit.PDFDocument): Promise<Uint8Array> {
  const chunks: Uint8Array[] = [];
  const finished = new Promise<void>((resolve, reject) => {
    doc.on('data', (chunk: Uint8Array) => chunks.push(chunk));
    doc.on('end', () => resolve());
    doc.on('error', (error: unknown) => reject(error));
  });
  doc.end();
  await finished;
  let length = 0;
  for (const chunk of chunks) length += chunk.byteLength;
  const bytes = new Uint8Array(length);
  let offset = 0;
  for (const chunk of chunks) {
    bytes.set(chunk, offset);
    offset += chunk.byteLength;
  }
  return bytes;
}

/** Open a session, lay out, and repeat while layout asks for fonts that are not loaded. */
async function layoutWithFonts(
  source: ExportDocumentSource,
  options: ExportPdfOptions,
  fonts: PdfFontSet
): Promise<{ readonly session: ExportSession; readonly layout: ExportSemanticLayout }> {
  const measurer = options.measurer ?? createPdfMeasurer(fonts, createFixedMeasurer());
  for (let pass = 1; ; pass += 1) {
    const opened = openDocumentForExport(source, {
      ...(options.displayMode === undefined ? {} : { displayMode: options.displayMode }),
      ...(options.revisionMarkup === undefined ? {} : { revisionMarkup: options.revisionMarkup }),
      ...(options.revisionAuthorSlots === undefined
        ? {}
        : { revisionAuthorSlots: options.revisionAuthorSlots }),
      ...(options.signal === undefined ? {} : { signal: options.signal }),
      ...(options.resourceTimeoutMs === undefined
        ? {}
        : { resourceTimeoutMs: options.resourceTimeoutMs }),
      measurer,
      producer: options.measurer ? 'host' : PDF_MEASURER_PRODUCER,
    });
    if (!opened.ok) {
      if (opened.reason === 'aborted')
        throw new PdfExportError('aborted', 'The PDF export was canceled.');
      throw new PdfExportError(
        'unreadable-document',
        `The document could not be opened for PDF export: ${opened.reason}.`
      );
    }
    const session = opened.session;
    let keep = false;
    try {
      const layout = await session.layout();
      throwIfAborted(options.signal);
      const pending = fonts.pending();
      if (pending.length > 0) await fonts.load(pending);
      // A host measurer does not change with the faces, so its layout stands.
      if (pending.length === 0 || options.measurer || pass >= MAX_FONT_PASSES) {
        keep = true;
        return { session, layout };
      }
    } finally {
      if (!keep) session.dispose();
    }
  }
}

/**
 * Convert DOCX bytes, or an open document view, to PDF bytes.
 *
 * Runs in browsers and in Node.js. The text is real PDF text in embedded font subsets, so it
 * stays searchable and selectable. Hyperlinks and bookmarks become PDF links.
 * @public
 */
export async function exportPdf(
  source: ExportDocumentSource,
  options: ExportPdfOptions = {}
): Promise<ExportPdfResult> {
  throwIfAborted(options.signal);
  const doc = new PDFDocument({
    autoFirstPage: false,
    margin: 0,
    compress: true,
    displayTitle: true,
    info: { Producer: 'docx-editor.dev', Creator: 'docx-editor.dev' },
  });
  const fonts = await createPdfFontSet(
    options.fonts,
    pdfkitFaceParser(doc),
    (name) => pdfkitStandardFont(doc, name as PdfStandardFontName),
    options.signal
  );
  const { session, layout } = await layoutWithFonts(source, options, fonts);
  try {
    if (layout.pages.length === 0)
      throw new PdfExportError('empty-layout', 'The document laid out to no pages.');

    const metadata = layout.documentMetadata ?? {};
    const info = doc.info as Record<string, unknown>;
    const fields: readonly [string, string | undefined][] = [
      ['Title', metadata.title],
      ['Author', metadata.creator],
      ['Subject', metadata.subject],
      ['Keywords', metadata.keywords],
    ];
    for (const [field, value] of fields) {
      const text = infoString(value);
      if (text !== undefined) info[field] = text;
    }

    const destinations = destinationsByPage(layout);
    const ctx: PdfPaintContext = {
      doc,
      fonts,
      session,
      warnings: new PdfWarningCollector(),
      destinations: new Set([...destinations.values()].flat().map((entry) => entry.name)),
      authorSlots: layout.revisionAuthorSlots ?? options.revisionAuthorSlots ?? {},
      showRevisions: (layout.reviewDisplayMode ?? layout.displayMode) === 'all-markup',
    };

    for (const page of layout.pages) {
      throwIfAborted(options.signal);
      const width = pageSide(page.box.width);
      const height = pageSide(page.box.height);
      doc.addPage({ size: [width, height], margin: 0 });
      for (const destination of destinations.get(page.index) ?? [])
        doc.addNamedDestination(
          destination.name,
          'XYZ',
          destination.x,
          height - destination.y,
          null
        );
      paintPage(ctx, page);
    }
    if (fonts.usedStandardFallback()) ctx.warnings.add('standard-font-fallback');
    const bytes = await collect(doc);
    return Object.freeze({
      bytes,
      pageCount: layout.pages.length,
      warnings: ctx.warnings.list(),
    });
  } finally {
    session.dispose();
  }
}
