import { readOoxmlPart, type OoxmlDrawingNode, type OoxmlNode } from './ooxml-tree.ts';

/** The height of a new textbox, in points. */
export const TEXTBOX_HEIGHT_POINTS = 90;

/**
 * A textbox position in points: from the top-left corner of the page, or from the top-left
 * corner of the margin box with `relativeFrom: 'margin'`.
 */
export interface TextboxPagePosition {
  readonly xPoints: number;
  readonly yPoints: number;
  readonly relativeFrom?: 'page' | 'margin';
}

function frameXml(position: TextboxPagePosition | undefined): string {
  if (!position) {
    return '<wp:positionH relativeFrom="column"><wp:posOffset>0</wp:posOffset></wp:positionH><wp:positionV relativeFrom="paragraph"><wp:posOffset>0</wp:posOffset></wp:positionV>';
  }
  const x = Math.round(position.xPoints * 12700);
  const y = Math.round(position.yPoints * 12700);
  const from = position.relativeFrom === 'margin' ? 'margin' : 'page';
  return `<wp:positionH relativeFrom="${from}"><wp:posOffset>${x}</wp:posOffset></wp:positionH><wp:positionV relativeFrom="${from}"><wp:posOffset>${y}</wp:posOffset></wp:positionV>`;
}

/**
 * A rectangular floating textbox with an empty editable paragraph. Without `position`, the
 * box sits at the column and paragraph origin. With `position`, it sits at that page or margin
 * offset.
 * With `fit: 'text'`, the body writes `a:spAutoFit` (the shape resizes to fit its text) in
 * place of `a:noAutofit`.
 */
export function buildTextboxDrawing(
  id: number,
  widthPoints: number,
  position?: TextboxPagePosition,
  fit?: 'text'
): OoxmlDrawingNode {
  const cx = Math.round(widthPoints * 12700);
  const cy = Math.round(TEXTBOX_HEIGHT_POINTS * 12700);
  const autofit = fit === 'text' ? '<a:spAutoFit/>' : '<a:noAutofit/>';
  const xml = `<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body><w:p><w:r>
<w:drawing xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape">
<wp:anchor distT="0" distB="0" distL="91440" distR="91440" simplePos="0" relativeHeight="251658240" behindDoc="0" locked="0" layoutInCell="1" allowOverlap="1">
<wp:simplePos x="0" y="0"/>${frameXml(position)}
<wp:extent cx="${cx}" cy="${cy}"/><wp:effectExtent l="0" t="0" r="0" b="0"/><wp:wrapNone/><wp:docPr id="${id}" name="Text Box ${id}"/><wp:cNvGraphicFramePr/>
<a:graphic><a:graphicData uri="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"><wps:wsp><wps:cNvSpPr txBox="1"/><wps:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="${cx}" cy="${cy}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:solidFill><a:srgbClr val="FFFFFF"/></a:solidFill><a:ln w="12700"><a:solidFill><a:srgbClr val="000000"/></a:solidFill></a:ln></wps:spPr><wps:txbx><w:txbxContent><w:p/></w:txbxContent></wps:txbx><wps:bodyPr lIns="91440" rIns="91440" tIns="45720" bIns="45720" anchor="t">${autofit}</wps:bodyPr></wps:wsp></a:graphicData></a:graphic>
</wp:anchor></w:drawing></w:r></w:p></w:body></w:document>`;
  const parsed = readOoxmlPart(xml, {
    name: '/word/document.xml',
    contentType: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml',
  });
  if (!parsed.ok) throw new Error('Cannot build textbox drawing');
  const find = (node: OoxmlNode): OoxmlDrawingNode | null => {
    if (node.kind === 'drawing') return node;
    if (node.kind === 'textValue') return null;
    for (const child of node.children) {
      const found = find(child);
      if (found) return found;
    }
    return null;
  };
  const drawing = find(parsed.part.root);
  if (!drawing) throw new Error('Textbox drawing is missing');
  return drawing;
}
