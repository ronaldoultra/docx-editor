// DOCX fixtures with content that the editor cannot show. Copies of the core fixtures
// `unsupported-chart.docx` and `drawing-support-fixtures.ts`, so the specs do not import core
// source files. Not part of the package build.
import { strToU8, zipSync } from 'fflate';

const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const WP = 'http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing';
const A = 'http://schemas.openxmlformats.org/drawingml/2006/main';
const WPS = 'http://schemas.microsoft.com/office/word/2010/wordprocessingShape';
const MC = 'http://schemas.openxmlformats.org/markup-compatibility/2006';
const C = 'http://schemas.openxmlformats.org/drawingml/2006/chart';
const WPC = 'http://schemas.microsoft.com/office/word/2010/wordprocessingCanvas';

function pack(documentXml: string): Uint8Array {
  return zipSync({
    '[Content_Types].xml': strToU8(
      '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>'
    ),
    '_rels/.rels': strToU8(
      `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${R}/officeDocument" Target="word/document.xml"/></Relationships>`
    ),
    'word/document.xml': strToU8(documentXml),
  });
}

const CHART_DRAWING =
  '<w:drawing><wp:inline distT="0" distB="0" distL="0" distR="0"><wp:extent cx="6000000" cy="800000"/>' +
  '<wp:docPr id="1" name="Chart 1"/><a:graphic>' +
  `<a:graphicData uri="${C}"><c:chart xmlns:c="${C}" r:id="rId9"/></a:graphicData>` +
  '</a:graphic></wp:inline></w:drawing>';

function chartDocument(run: string): Uint8Array {
  return pack(
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:document xmlns:w="${W}" xmlns:r="${R}" xmlns:wp="${WP}" xmlns:a="${A}" xmlns:wpc="${WPC}" xmlns:wps="${WPS}"><w:body>` +
      '<w:p><w:r><w:t>A simple DrawingML diagram:</w:t></w:r></w:p>' +
      `<w:p><w:r>${run}</w:r></w:p>` +
      '<w:sectPr><w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="708" w:footer="708" w:gutter="0"/></w:sectPr>' +
      '</w:body></w:document>'
  );
}

/** A document with one chart that the editor shows as a placeholder. */
export function unsupportedChartDocx(): Uint8Array {
  return chartDocument(CHART_DRAWING);
}

/** The chart inside `mc:AlternateContent`, with a VML group as the fallback choice. */
export function alternateChartDocx(): Uint8Array {
  return chartDocument(
    `<mc:AlternateContent xmlns:mc="${MC}"><mc:Choice Requires="wpc">${CHART_DRAWING}</mc:Choice>` +
      '<mc:Fallback><w:pict><v:group xmlns:v="urn:schemas-microsoft-com:vml" alt="Group structure chart" style="width:120pt;height:60pt"/></w:pict></mc:Fallback>' +
      '</mc:AlternateContent>'
  );
}

/** A rectangle shape with `effect` in its shape properties, between two words. */
export function previewShapeDocx(effect = ''): Uint8Array {
  const shape =
    '<w:drawing><wp:inline><wp:extent cx="1270000" cy="635000"/><wp:docPr id="1" name="Sample" descr="Sample shape"/>' +
    `<a:graphic><a:graphicData uri="${WPS}"><wps:wsp><wps:cNvSpPr/><wps:spPr>` +
    '<a:xfrm><a:off x="0" y="0"/><a:ext cx="1270000" cy="635000"/></a:xfrm><a:prstGeom prst="rect"/>' +
    `<a:solidFill><a:srgbClr val="008080"/></a:solidFill>${effect}</wps:spPr><wps:bodyPr/></wps:wsp>` +
    '</a:graphicData></a:graphic></wp:inline></w:drawing>';
  return pack(
    `<w:document xmlns:w="${W}" xmlns:a="${A}" xmlns:wp="${WP}" xmlns:wps="${WPS}" xmlns:mc="${MC}" xmlns:v="urn:schemas-microsoft-com:vml"><w:body><w:p><w:r><w:t>Before</w:t>${shape}<w:t>After</w:t></w:r></w:p></w:body></w:document>`
  );
}
