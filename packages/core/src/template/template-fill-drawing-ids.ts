// Unique drawing ids after fill (`report-template-fill`, requirement "Drawing ids in list
// copies"; `report-designer-textbox-fields` D2).
//
// A list copy clones its prototype with every drawing in it, so a text box or a picture in a
// repeated band gives a second `wp:docPr` with the same id. Word treats these ids as global to
// the document and can report the file as unreadable. After the stories are filled, each
// `wp:docPr` whose id an earlier one of the filled stories already uses gets a new id. The
// first use keeps its id, so a template without repeated drawings keeps its bytes.
//
// The new ids go up from the highest `wp:docPr` id of the package and skip the numbers of VML
// shapes, as `allocateDrawingPropertyId` does. They follow document order, so the same
// template and data give the same bytes.

import {
  MAX_UNSIGNED_INT,
  drawingPropertyIdOccupancy,
  drawingPropertyIdOf,
} from '../store/package/drawing-package-edit.ts';
import { replaceNodesForExport } from '../store/package/export-node-replace.ts';
import { withPart, type OoxmlPackage } from '../store/package/ooxml-package.ts';
import type { OoxmlElement, OoxmlNode, OoxmlPart } from '../store/package/ooxml-tree.ts';

/** `docPr` with its unqualified `id` attribute set to `id`. */
function withDrawingPropertyId(docPr: OoxmlElement, id: number): OoxmlElement {
  return {
    ...docPr,
    attributes: docPr.attributes.map((attribute) =>
      attribute.localName === 'id' && attribute.namespaceUri === ''
        ? { ...attribute, value: String(id) }
        : attribute
    ),
  } as OoxmlElement;
}

/** The `wp:docPr` nodes of a part with a valid id, in document order. */
function drawingProperties(part: OoxmlPart): { node: OoxmlElement; id: number }[] {
  const found: { node: OoxmlElement; id: number }[] = [];
  const stack: OoxmlNode[] = [part.root];
  while (stack.length > 0) {
    const node = stack.pop()!;
    if (node.kind === 'textValue') continue;
    const id = drawingPropertyIdOf(node);
    if (id !== null) {
      found.push({ node, id });
      continue;
    }
    for (let index = node.children.length - 1; index >= 0; index -= 1) {
      stack.push(node.children[index]!);
    }
  }
  return found;
}

/**
 * `pkg` with a new `wp:docPr` id for each drawing of the parts `partNames` (in that order)
 * whose id an earlier drawing of those parts uses. Null when the id space runs out or a part
 * cannot be rewritten.
 */
export function withUniqueFillDrawingIds(
  pkg: OoxmlPackage,
  partNames: readonly string[]
): OoxmlPackage | null {
  const { highest, used } = drawingPropertyIdOccupancy(pkg);
  const seen = new Set<number>();
  let next = highest;
  let result = pkg;
  for (const name of partNames) {
    const part = result.parts.get(name);
    if (!part) continue;
    const replacements = new Map<string, OoxmlNode>();
    for (const { node, id } of drawingProperties(part)) {
      if (!seen.has(id)) {
        seen.add(id);
        continue;
      }
      do next += 1;
      while (used.has(String(next)));
      if (next > MAX_UNSIGNED_INT) return null;
      used.add(String(next));
      seen.add(next);
      replacements.set(node.id, withDrawingPropertyId(node, next));
    }
    if (replacements.size === 0) continue;
    const rewritten = replaceNodesForExport(part, replacements);
    if (!rewritten) return null;
    result = withPart(result, rewritten);
  }
  return result;
}
