// Font faces for PDF export: one set of bytes measures the layout and is embedded in the PDF.
//
// The same face answers both questions on purpose. When the measurer and the painter use
// different fonts, every span is painted wider or narrower than the box layout gave it.
//
// Layout measures synchronously, so a face must be parsed before layout asks for it. The set
// records each family that layout asked for and did not have; the export loads those and
// lays out again. Bytes stay cached for the process, so a later export needs one pass.

import {
  FACES,
  FAMILY_PLANS,
  planFaceFile,
  planLineBox,
  planSourceFace,
  type DefaultFontFamily,
  type LineBox,
} from '../fonts/family-plans.ts';
import { fetchFontFile } from '../fonts/byte-cache.ts';
import { FONT_ASSET_ROOT, PACKAGED_FAMILY_ALIASES } from '../fonts/index.ts';
import { FONT_ASSET_MANIFEST, FONT_ASSET_URLS } from '../fonts/manifest.generated.ts';
import { HARD_MAX_FONT_BYTES, HARD_MAX_FONT_SOURCES } from '../layout/font-resource.ts';
import { isSymbolEncodedFamily } from '../layout/symbol-encoding.ts';

/**
 * One font face that the host supplies for PDF export. The bytes are TrueType or OpenType.
 * @public
 */
export interface PdfFontFace {
  /** Family name as documents name it, such as `Calibri`. Matching ignores case. */
  readonly family: string;
  readonly bold?: boolean;
  readonly italic?: boolean;
  readonly bytes: Uint8Array;
}

/** The part of a parsed face (pdfkit's fontkit font) that measurement reads. */
export interface PdfParsedFont {
  readonly unitsPerEm: number;
  readonly ascent: number;
  readonly descent: number;
  readonly lineGap: number;
  hasGlyphForCodePoint(codePoint: number): boolean;
  layout(text: string): { readonly advanceWidth: number };
}

/** Parse `bytes` as the face registered under `key`, or null when it is not a font. */
export type PdfFaceParser = (key: string, bytes: Uint8Array) => PdfParsedFont | null;

/** Read one of the standard PDF fonts by its PDF name, or null when it is not available. */
export type PdfStandardFaceParser = (name: string) => PdfParsedFont | null;

/** A face that loaded and parsed. */
export interface LoadedPdfFace {
  /** Registration name in the PDF document. Engine-made, never file-derived. */
  readonly key: string;
  readonly bytes: Uint8Array;
  readonly font: PdfParsedFont;
  readonly bold: boolean;
  readonly italic: boolean;
}

/** The face that draws one run, and what the PDF must synthesize. */
export interface ResolvedPdfFace {
  readonly face: LoadedPdfFace;
  readonly syntheticBold: boolean;
  readonly syntheticItalic: boolean;
  /** Fixed line box from a substitution plan, or undefined to read the face. */
  readonly lineBox?: LineBox;
  /**
   * The family that the document names, when no host face and no packaged plan covers it and
   * this face stands in. The name comes from the file.
   */
  readonly substitutedFor?: string;
}

/** Faces for one export: host faces first, then the packaged substitutes. */
export interface PdfFontSet {
  resolve(family: string | null, bold: boolean, italic: boolean): ResolvedPdfFace | null;
  /** Packaged families that layout asked for and that are not loaded yet. */
  pending(): readonly DefaultFontFamily[];
  /** Load packaged families, then answer `resolve` again from the start. */
  load(families: readonly DefaultFontFamily[]): Promise<void>;
  /** True when a family's files did not load and a standard PDF font stands in. */
  usedStandardFallback(): boolean;
}

/** The standard PDF fonts for a family: regular, bold, italic, bold italic. */
function standardNames(family: DefaultFontFamily): readonly [string, boolean, boolean][] {
  if (family === 'Times New Roman' || family === 'Cambria')
    return [
      ['Times-Roman', false, false],
      ['Times-Bold', true, false],
      ['Times-Italic', false, true],
      ['Times-BoldItalic', true, true],
    ];
  const base = family === 'Courier New' ? 'Courier' : 'Helvetica';
  return [
    [base, false, false],
    [`${base}-Bold`, true, false],
    [`${base}-Oblique`, false, true],
    [`${base}-BoldOblique`, true, true],
  ];
}

const fold = (family: string): string => family.trim().toLowerCase();

const manifestByFile = new Map(FONT_ASSET_MANIFEST.map((entry) => [entry.file, entry]));

/** Packaged bytes by file, for the life of the process. A failed read is not kept. */
const packagedBytes = new Map<string, Promise<Uint8Array | null>>();

type NodeFs = {
  readFile(path: URL): Promise<{ buffer: ArrayBufferLike; byteOffset: number; byteLength: number }>;
};

/** Node's `fs/promises` without an import, so no bundler sees a Node module. */
function nodeFs(): NodeFs | null {
  const runtime = (
    globalThis as {
      process?: { getBuiltinModule?: (id: string) => unknown };
    }
  ).process;
  const fs = runtime?.getBuiltinModule?.('node:fs/promises');
  return fs && typeof (fs as NodeFs).readFile === 'function' ? (fs as NodeFs) : null;
}

async function readPackagedFile(file: string, signal?: AbortSignal): Promise<Uint8Array | null> {
  const manifest = manifestByFile.get(file);
  if (!manifest) return null;
  if (FONT_ASSET_ROOT.protocol === 'file:') {
    const fs = nodeFs();
    if (!fs) return null;
    const bytes = await fs.readFile(new URL(file, FONT_ASSET_ROOT));
    if (bytes.byteLength !== manifest.byteLength) return null;
    return new Uint8Array(bytes.buffer, bytes.byteOffset, bytes.byteLength);
  }
  // The browser: the same URL and the same cache as the editor's packaged fonts, so a face
  // that the editor already shows costs no second download.
  const url = FONT_ASSET_URLS[file];
  if (url === undefined) return null;
  return fetchFontFile({ url, byteLength: manifest.byteLength, source: 'packaged' }, fetch, signal);
}

function packagedFile(file: string, signal?: AbortSignal): Promise<Uint8Array | null> {
  let pending = packagedBytes.get(file);
  if (!pending) {
    pending = readPackagedFile(file, signal).catch(() => null);
    packagedBytes.set(file, pending);
    void pending.then((bytes) => {
      if (!bytes) packagedBytes.delete(file);
    });
  }
  return pending;
}

function pickFace(
  faces: readonly LoadedPdfFace[],
  bold: boolean,
  italic: boolean
): LoadedPdfFace | null {
  return (
    faces.find((face) => face.bold === bold && face.italic === italic) ??
    faces.find((face) => face.bold === bold) ??
    faces.find((face) => !face.bold && !face.italic) ??
    faces[0] ??
    null
  );
}

const SERIF_HINT = /serif|times|roman|georgia|garamond|book|cambria|palatino|minion/;
const MONO_HINT = /mono|courier|consol|code|typewriter/;

/** The packaged plan for a family that no face covers, chosen by the name's hints. */
function fallbackFamily(family: string | null): DefaultFontFamily {
  if (family === null) return 'Times New Roman';
  const folded = fold(family);
  if (MONO_HINT.test(folded)) return 'Courier New';
  if (/sans/.test(folded)) return 'Arial';
  if (SERIF_HINT.test(folded)) return 'Times New Roman';
  return 'Arial';
}

const planByName = new Map<string, DefaultFontFamily>();
for (const [family, plan] of FAMILY_PLANS) {
  planByName.set(fold(family), family);
  planByName.set(fold(plan.substitute), family);
}
for (const [alias, family] of Object.entries(PACKAGED_FAMILY_ALIASES))
  planByName.set(fold(alias), family);

/** Packaged families whose bytes are already in the cache: a later export starts with them. */
function cachedFamilies(): DefaultFontFamily[] {
  const families: DefaultFontFamily[] = [];
  for (const [family, plan] of FAMILY_PLANS) {
    const file = planFaceFile(plan, planSourceFace(plan, FACES[0]!).suffix);
    if (packagedBytes.has(file)) families.push(family);
  }
  return families;
}

/** Validate the host faces and prepare the packaged substitutes. */
export async function createPdfFontSet(
  hostFaces: readonly PdfFontFace[] = [],
  parse: PdfFaceParser,
  parseStandard: PdfStandardFaceParser,
  signal?: AbortSignal
): Promise<PdfFontSet> {
  let standardFallback = false;
  if (!Array.isArray(hostFaces)) throw new TypeError('fonts must be an array of font faces.');
  if (hostFaces.length > HARD_MAX_FONT_SOURCES)
    throw new RangeError(`fonts accepts at most ${HARD_MAX_FONT_SOURCES} faces.`);
  let serial = 0;
  const nextKey = (): string => `docx-face-${++serial}`;
  const loadFace = (bytes: Uint8Array, bold: boolean, italic: boolean): LoadedPdfFace | null => {
    const key = nextKey();
    const font = parse(key, bytes);
    return font ? { key, bytes, font, bold, italic } : null;
  };

  const host = new Map<string, LoadedPdfFace[]>();
  for (const face of hostFaces) {
    if (!face || typeof face.family !== 'string' || !(face.bytes instanceof Uint8Array)) continue;
    if (face.bytes.byteLength === 0 || face.bytes.byteLength > HARD_MAX_FONT_BYTES) continue;
    const loaded = loadFace(face.bytes, face.bold === true, face.italic === true);
    if (!loaded) continue;
    const key = fold(face.family);
    host.set(key, [...(host.get(key) ?? []), loaded]);
  }

  const planned = new Map<DefaultFontFamily, readonly LoadedPdfFace[]>();
  const wanted = new Set<DefaultFontFamily>();
  const cache = new Map<string, ResolvedPdfFace | null>();

  const loadPlans = async (families: readonly DefaultFontFamily[]): Promise<void> => {
    for (const family of families) {
      if (planned.has(family)) continue;
      const plan = FAMILY_PLANS.get(family);
      if (!plan) continue;
      const byFile = new Map<string, LoadedPdfFace | null>();
      const faces: LoadedPdfFace[] = [];
      for (const face of FACES) {
        const source = planSourceFace(plan, face);
        const file = planFaceFile(plan, source.suffix);
        if (!byFile.has(file)) {
          const bytes = await packagedFile(file, signal);
          byFile.set(
            file,
            bytes ? loadFace(bytes, source.weight >= 700, source.style === 'italic') : null
          );
        }
        const loaded = byFile.get(file);
        if (loaded && !faces.includes(loaded)) faces.push(loaded);
      }
      // The files did not load, for example offline or under a dev server that does not serve
      // the package assets. The standard PDF fonts keep the text, with Word's line boxes.
      if (faces.length === 0) {
        for (const [name, bold, italic] of standardNames(family)) {
          const font = parseStandard(name);
          if (font) faces.push({ key: name, bytes: new Uint8Array(0), font, bold, italic });
        }
        if (faces.length > 0) standardFallback = true;
      }
      // An empty list still marks the family as tried, so the export does not loop on it.
      planned.set(family, faces);
    }
    cache.clear();
  };

  const fromPlan = (
    family: DefaultFontFamily,
    bold: boolean,
    italic: boolean
  ): ResolvedPdfFace | null => {
    const faces = planned.get(family);
    if (!faces) {
      wanted.add(family);
      return null;
    }
    const face = pickFace(faces, bold, italic);
    if (!face) return null;
    const lineBox = planLineBox(FAMILY_PLANS.get(family)!, face.bold ? 700 : 400);
    return {
      face,
      syntheticBold: bold && !face.bold,
      syntheticItalic: italic && !face.italic,
      ...(lineBox ? { lineBox } : {}),
    };
  };

  const resolveUncached = (
    family: string | null,
    bold: boolean,
    italic: boolean
  ): ResolvedPdfFace | null => {
    if (family !== null) {
      const hostList = host.get(fold(family));
      const hostFace = hostList ? pickFace(hostList, bold, italic) : null;
      if (hostFace)
        return {
          face: hostFace,
          syntheticBold: bold && !hostFace.bold,
          syntheticItalic: italic && !hostFace.italic,
        };
      const named = planByName.get(fold(family));
      if (named) {
        const fromNamed = fromPlan(named, bold, italic);
        if (fromNamed || !planned.has(named)) return fromNamed;
      }
    }
    const fallback = fallbackFamily(family);
    const substitute =
      fromPlan(fallback, bold, italic) ??
      (fallback === 'Arial' ? null : fromPlan('Arial', bold, italic));
    // A family that only a plan's packaged files failed to cover is a standard font fallback,
    // not a substitution: `standard-font-fallback` reports it. Symbol-encoded families draw
    // their Unicode twins by design, so they are not reported either.
    return substitute &&
      family !== null &&
      !planByName.has(fold(family)) &&
      !isSymbolEncodedFamily(family)
      ? { ...substitute, substitutedFor: family }
      : substitute;
  };

  await loadPlans(cachedFamilies());

  return {
    resolve(family, bold, italic) {
      const key = `${family === null ? '\u0000' : fold(family)}|${bold ? 1 : 0}${italic ? 1 : 0}`;
      let resolved = cache.get(key);
      if (resolved === undefined) {
        resolved = resolveUncached(family, bold, italic);
        cache.set(key, resolved);
      }
      return resolved;
    },
    usedStandardFallback() {
      return standardFallback;
    },
    pending() {
      return [...wanted].filter((family) => !planned.has(family));
    },
    async load(families) {
      await loadPlans(families);
      for (const family of families) wanted.delete(family);
    },
  };
}
