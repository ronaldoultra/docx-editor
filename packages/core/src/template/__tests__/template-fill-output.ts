// Reads of a filled package for fill tests.

import { strFromU8, unzipSync } from 'fflate';
import type { FillTemplateResult } from '../template-fill.ts';

export type Filled = Extract<FillTemplateResult, { ok: true }>;

/** The successful result, or a thrown error that names the rejection. */
export function filled(result: FillTemplateResult): Filled {
  if (!result.ok) throw new Error(`fill rejected: ${result.code} ${result.detail ?? ''}`);
  return result;
}

/** The XML of one part of a filled package. */
export function partXml(bytes: Uint8Array, name = 'word/document.xml'): string {
  const file = unzipSync(bytes)[name];
  if (!file) throw new Error(`no part ${name}`);
  return strFromU8(file);
}

/** The text of every `w:t` in document order, with `w:br` as `\n` and `w:tab` as `\t`. */
export function textOf(xml: string): string {
  let text = '';
  let index = 0;
  while (index < xml.length) {
    const open = xml.indexOf('<w:', index);
    if (open < 0) break;
    if (xml.startsWith('<w:br/>', open) || xml.startsWith('<w:br ', open)) text += '\n';
    else if (xml.startsWith('<w:tab/>', open)) text += '\t';
    else if (xml.startsWith('<w:t>', open) || xml.startsWith('<w:t ', open)) {
      const start = xml.indexOf('>', open) + 1;
      const end = xml.indexOf('</w:t>', start);
      text += xml.slice(start, end);
      index = end;
      continue;
    }
    index = open + 3;
  }
  return text;
}

/** The text of each table row of a part, in document order. */
export function rowTexts(xml: string): string[] {
  const rows: string[] = [];
  let index = xml.indexOf('<w:tr');
  while (index >= 0) {
    const end = xml.indexOf('</w:tr>', index);
    rows.push(textOf(xml.slice(index, end)));
    index = xml.indexOf('<w:tr', end);
  }
  return rows;
}
