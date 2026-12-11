// Build the "Sales by date" report template fixture for `template-report-generation` task 2.3.
//
// The package copies the markup that Word writes for content controls, row-level controls,
// fields, and table row properties. The output is deterministic (fixed zip dates and fixed
// ids), so a rerun changes no bytes unless this script changes. Run it from the repository
// root:
//
//   node scripts/create-template-fixtures.mjs
//
// It writes two files to `packages/core/src/template/__tests__/fixtures/`:
//
// - `template-sales-by-date.docx`, the template.
// - `sales-by-date.json`, flat sales, product, and payment rows, as a host API returns them.
//   All names are fictional.
// - `sales-by-date.schema.json`, the template schema: the type and format of each path.
//
// Template content:
//
// - Page header: `dx:field:company`, `dx:field:title`, `dx:field:period.start` and
//   `dx:field:period.end`, and the issue time `dx:sys:now`.
// - Page footer: "Página PAGE de NUMPAGES" with complex fields.
// - Table "Vendas", five columns:
//   1. Column header row with `w:tblHeader`.
//   2. Row-level `dx:list:dias` band:
//      a. Date row (`w:cantSplit`, paragraphs with `w:keepNext`) with `dx:field:DTACOMP`.
//      b. Row-level `dx:list:vendas` band: a sale row with `w:trHeight` `exact` (clips long
//         text) and a row-level `dx:list:produtos` product row.
//      c. Day total row with `dx:count:vendas`, `dx:sum:vendas.QTD`, and
//         `dx:sum:vendas.TOTAL`: the fill computes each day total from the sales of the day.
//   3. Grand total row with `dx:count:dias.vendas`, `dx:sum:dias.vendas.QTD`, and
//      `dx:sum:dias.vendas.TOTAL`, over every sale of every day.
//   4. Row-level `dx:unless:dias` row with the message for no data.
// - Table "Formas de pagamento" with a row-level `dx:list:formas` row.
// - Table "Prazos de pagamento" with a row-level `dx:list:prazos` row.
//
// The fill data comes from the JSON in three steps (tasks 2.8 and 7.3):
//
//   const sales = attachRows(json.vendas, json.produtos, { on: 'VENDA_ID', as: 'produtos' });
//   const grouped = groupRows(sales, { groups: [{ by: 'DTACOMP', as: 'dias' }], items: 'vendas' });
//   const data = { company, title, period, ...grouped, formas: json.formas, prazos: json.prazos };

import { strToU8, zipSync } from 'fflate';
import { mkdirSync, writeFileSync } from 'node:fs';
import { fileURLToPath } from 'node:url';

const OUT = new URL('../packages/core/src/template/__tests__/fixtures/', import.meta.url);

const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const MC = 'http://schemas.openxmlformats.org/markup-compatibility/2006';
const W14 = 'http://schemas.microsoft.com/office/word/2010/wordml';
const W15 = 'http://schemas.microsoft.com/office/word/2012/wordml';
const CT = 'http://schemas.openxmlformats.org/package/2006/content-types';
const REL = 'http://schemas.openxmlformats.org/package/2006/relationships';
const WML = 'application/vnd.openxmlformats-officedocument.wordprocessingml';
const XML_DECL = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n';
const ZIP_DATE = new Date('2026-01-01T00:00:00Z');

/** Root namespace declarations, as Word writes them for `w14` and `w15` content. */
const ROOT_NS =
  `xmlns:w="${W}" xmlns:r="${R}" xmlns:mc="${MC}" xmlns:w14="${W14}" xmlns:w15="${W15}" ` +
  'mc:Ignorable="w14 w15"';

// ---------------------------------------------------------------------------------------------
// Fictional data. Sales are sorted by `DTACOMP`, as the mock API in task 7.3 returns them.

const vendas = [
  sale(101, '2026-11-06', 'Mercearia Boa Vista', 'Carlos Lima', 2, 17.32, 'Dinheiro', 'À vista'),
  sale(
    102,
    '2026-11-06',
    'Ana Paula Ribeiro',
    'Beatriz Nunes',
    3,
    96.54,
    'Cartão de crédito',
    '30 dias'
  ),
  sale(103, '2026-11-06', 'Padaria Sol Nascente', 'Carlos Lima', 3, 96.54, 'PIX', 'À vista'),
  sale(104, '2026-11-06', 'João Pedro Martins', 'Beatriz Nunes', 3, 96.54, 'PIX', 'À vista'),
  sale(105, '2026-11-09', 'Oficina Roda Viva', 'Carlos Lima', 1, 150.0, 'PIX', 'À vista'),
  // A sale with no product rows: a service billed on its own.
  sale(106, '2026-11-09', 'Marina Costa Alves', 'Beatriz Nunes', 1, 42.35, 'Dinheiro', 'À vista'),
  sale(
    107,
    '2026-11-09',
    'Escola Pequeno Saber',
    'Carlos Lima',
    6,
    213.8,
    'Cartão de crédito',
    '30 dias'
  ),
  sale(108, '2026-11-09', 'Rafael Souza Pinto', 'Beatriz Nunes', 1, 9.9, 'Dinheiro', 'À vista'),
  // A customer name longer than the cell, to show the clip of an `exact` row.
  sale(
    109,
    '2026-11-09',
    'Distribuidora de Materiais de Construção e Acabamentos Horizonte Azul Ltda. – Filial Centro',
    'Carlos Lima',
    3,
    388.47,
    'Cartão de crédito',
    '30/60/90 dias'
  ),
];

const produtos = [
  product(101, '1001', 'Café torrado 250 g', 2, 8.66),
  product(102, '2040', 'Jogo de toalhas', 2, 24.9),
  product(102, '2051', 'Lençol casal', 1, 46.74),
  product(103, '2040', 'Jogo de toalhas', 2, 24.9),
  product(103, '2051', 'Lençol casal', 1, 46.74),
  product(104, '2040', 'Jogo de toalhas', 2, 24.9),
  product(104, '2051', 'Lençol casal', 1, 46.74),
  product(105, '3100', 'Revisão de bicicleta', 1, 150.0),
  product(107, '4012', 'Caderno universitário', 4, 18.95),
  product(107, '4077', 'Mochila escolar', 2, 69.0),
  product(108, '1009', 'Água mineral 1,5 L', 1, 9.9),
  product(109, '5230', 'Torneira de cozinha', 3, 129.49),
];

const formas = summarize('FORMA');
const prazos = summarize('PRAZO');

function sale(id, date, customer, seller, quantity, total, form, term) {
  return {
    VENDA_ID: id,
    NUMERO: String(id).padStart(6, '0'),
    DTACOMP: date,
    CLIENTE: customer,
    VENDEDOR: seller,
    QTD: quantity,
    TOTAL: total,
    FORMA: form,
    PRAZO: term,
  };
}

function product(saleId, code, description, quantity, unitPrice) {
  return {
    VENDA_ID: saleId,
    CODIGO: code,
    DESCRICAO: description,
    QTD: quantity,
    UNITARIO: unitPrice,
    TOTAL: Math.round(quantity * unitPrice * 100) / 100,
  };
}

/** One row per value of `field`, in first-seen order, with the sale count and the sum. */
function summarize(field) {
  const rows = new Map();
  for (const row of vendas) {
    const entry = rows.get(row[field]) ?? { [field]: row[field], QTD: 0, TOTAL: 0 };
    entry.QTD += 1;
    entry.TOTAL = Math.round((entry.TOTAL + row.TOTAL) * 100) / 100;
    rows.set(row[field], entry);
  }
  return [...rows.values()];
}

// The sale totals must agree with their product rows, except for the sale with no products.
for (const row of vendas) {
  const items = produtos.filter((item) => item.VENDA_ID === row.VENDA_ID);
  if (items.length === 0) continue;
  const total = Math.round(items.reduce((sum, item) => sum + item.TOTAL, 0) * 100) / 100;
  const quantity = items.reduce((sum, item) => sum + item.QTD, 0);
  if (total !== row.TOTAL || quantity !== row.QTD) {
    throw new Error(`sale ${row.VENDA_ID}: products give ${quantity} / ${total}`);
  }
}

const data = {
  company: 'Comercial Exemplo Ltda.',
  title: 'Vendas por data',
  period: { start: '2026-11-01', end: '2026-11-30' },
  vendas,
  produtos,
  formas,
  prazos,
};

// ---------------------------------------------------------------------------------------------
// WordprocessingML snippets

let paragraphCounter = 0;
/** The next `w14:paraId`/`w14:textId` pair. Word keeps both below 0x80000000. */
function paragraphIds() {
  paragraphCounter += 1;
  const paraId = (0x2b3c0000 + paragraphCounter).toString(16).toUpperCase().padStart(8, '0');
  const textId = (0x4d5e0000 + paragraphCounter).toString(16).toUpperCase().padStart(8, '0');
  return `w14:paraId="${paraId}" w14:textId="${textId}"`;
}

let controlCounter = 2000;
/** The next content control `w:id`. Word writes signed 32-bit decimal ids. */
function controlId() {
  controlCounter += 1;
  return controlCounter;
}

const escapeText = (text) =>
  text.replaceAll('&', '&amp;').replaceAll('<', '&lt;').replaceAll('>', '&gt;');

const run = (text, rPr = '') =>
  `<w:r>${rPr ? `<w:rPr>${rPr}</w:rPr>` : ''}` +
  `<w:t xml:space="preserve">${escapeText(text)}</w:t></w:r>`;
const tab = (rPr = '') => `<w:r>${rPr ? `<w:rPr>${rPr}</w:rPr>` : ''}<w:tab/></w:r>`;
const paragraph = (inner, pPr = '') =>
  `<w:p ${paragraphIds()}>${pPr ? `<w:pPr>${pPr}</w:pPr>` : ''}${inner}</w:p>`;

const BOLD = '<w:b/><w:bCs/>';
const ITALIC = '<w:i/><w:iCs/>';
const RIGHT = '<w:jc w:val="right"/>';

/** A content control. `properties` is the `w:sdtPr` content after `w:id`. */
const sdt = ({ alias, tag, properties = '' }, content) =>
  '<w:sdt><w:sdtPr>' +
  `<w:alias w:val="${alias}"/><w:tag w:val="${tag}"/><w:id w:val="${controlId()}"/>` +
  properties +
  `</w:sdtPr><w:sdtContent>${content}</w:sdtContent></w:sdt>`;

/** An inline plain text `dx:field` control. Its text shows the path in brackets. */
const field = (path, rPr = '') =>
  sdt({ alias: path, tag: `dx:field:${path}`, properties: '<w:text/>' }, run(`[${path}]`, rPr));

/** An aggregate control, such as `dx:sum:vendas.TOTAL`: the fill computes its value. */
const aggregate = (kind, path, rPr = '') =>
  sdt(
    { alias: `${kind}:${path}`, tag: `dx:${kind}:${path}`, properties: '<w:text/>' },
    run(`[${kind} ${path}]`, rPr)
  );

/** The issue time control, `dx:sys:now`: the fill writes the time of the fill. */
const issueTime = (rPr = '') =>
  sdt(
    { alias: 'Data de emissão', tag: 'dx:sys:now', properties: '<w:text/>' },
    run('[Data de emissão]', rPr)
  );

/** A row-level rich text control around one or more rows. */
const rowControl = (tag, rows) => sdt({ alias: tag, tag }, rows);

/** A complex field, as Word writes `PAGE` and `NUMPAGES`. */
const complexField = (instruction, cached) =>
  '<w:r><w:fldChar w:fldCharType="begin"/></w:r>' +
  `<w:r><w:instrText xml:space="preserve"> ${instruction} </w:instrText></w:r>` +
  '<w:r><w:fldChar w:fldCharType="separate"/></w:r>' +
  run(cached) +
  '<w:r><w:fldChar w:fldCharType="end"/></w:r>';

// ---------------------------------------------------------------------------------------------
// Tables

// A4 with 2 cm side margins: 11906 - 2 * 1134 = 9638 twips of text width.
const TEXT_WIDTH = 9638;
const SALES_GRID = [1100, 3338, 2000, 1400, 1800];
const SUMMARY_GRID = [5638, 1600, 2400];

const SHADE_HEADER = '<w:shd w:val="clear" w:color="auto" w:fill="D9D9D9"/>';
const SHADE_DATE = '<w:shd w:val="clear" w:color="auto" w:fill="F2F2F2"/>';

/**
 * A cell. `content` is the paragraph content (runs and inline controls); `span` is its
 * `w:gridSpan`.
 */
function cell(grid, column, content, { span = 1, pPr = '', tcPr = '' } = {}) {
  const width = grid.slice(column, column + span).reduce((sum, value) => sum + value, 0);
  return (
    `<w:tc><w:tcPr><w:tcW w:w="${width}" w:type="dxa"/>` +
    (span > 1 ? `<w:gridSpan w:val="${span}"/>` : '') +
    tcPr +
    `</w:tcPr>${paragraph(content, pPr)}</w:tc>`
  );
}

/** A row of cells. Each cell spec is `[content, options]`; columns advance by span. */
function tableRow(grid, cells, trPr = '') {
  let column = 0;
  const parts = cells.map(([content, options = {}]) => {
    const xml = cell(grid, column, content, options);
    column += options.span ?? 1;
    return xml;
  });
  if (column !== grid.length) throw new Error(`row covers ${column} of ${grid.length} columns`);
  return `<w:tr>${trPr ? `<w:trPr>${trPr}</w:trPr>` : ''}${parts.join('')}</w:tr>`;
}

const borders =
  '<w:tblBorders>' +
  ['top', 'left', 'bottom', 'right', 'insideH', 'insideV']
    .map((edge) => `<w:${edge} w:val="single" w:sz="4" w:space="0" w:color="A6A6A6"/>`)
    .join('') +
  '</w:tblBorders>';

const table = (grid, rows) =>
  `<w:tbl><w:tblPr><w:tblW w:w="${TEXT_WIDTH}" w:type="dxa"/>` +
  borders +
  '<w:tblLayout w:type="fixed"/>' +
  '<w:tblCellMar><w:left w:w="57" w:type="dxa"/><w:right w:w="57" w:type="dxa"/></w:tblCellMar>' +
  '<w:tblLook w:val="04A0" w:firstRow="1" w:lastRow="0" w:firstColumn="1" w:lastColumn="0" ' +
  'w:noHBand="0" w:noVBand="1"/></w:tblPr>' +
  `<w:tblGrid>${grid.map((width) => `<w:gridCol w:w="${width}"/>`).join('')}</w:tblGrid>` +
  rows +
  '</w:tbl>';

const headerCells = (labels, rightFrom) =>
  labels.map((label, index) => [
    run(label, BOLD),
    { tcPr: SHADE_HEADER, pPr: index >= rightFrom ? RIGHT : '' },
  ]);

// ---- Sales table

const columnHeaderRow = tableRow(
  SALES_GRID,
  headerCells(['Número', 'Cliente', 'Vendedor', 'Qtd.', 'Total'], 3),
  '<w:cantSplit/><w:tblHeader/>'
);

const dateRow = tableRow(
  SALES_GRID,
  [
    [
      run('Data: ', BOLD) + field('DTACOMP', BOLD),
      { span: 5, tcPr: SHADE_DATE, pPr: '<w:keepNext/>' },
    ],
  ],
  '<w:cantSplit/>'
);

// 0.5 cm, exact: a customer name longer than the cell is clipped, not wrapped.
const saleRow = tableRow(
  SALES_GRID,
  [
    [field('NUMERO')],
    [field('CLIENTE')],
    [field('VENDEDOR')],
    [field('QTD'), { pPr: RIGHT }],
    [field('TOTAL'), { pPr: RIGHT }],
  ],
  '<w:cantSplit/><w:trHeight w:val="284" w:hRule="exact"/>'
);

const SMALL_ITALIC = `${ITALIC}<w:color w:val="595959"/><w:sz w:val="16"/><w:szCs w:val="16"/>`;
const productRow = tableRow(
  SALES_GRID,
  [
    [field('CODIGO', SMALL_ITALIC), { pPr: '<w:ind w:left="170"/>' }],
    [field('DESCRICAO', SMALL_ITALIC)],
    [field('UNITARIO', SMALL_ITALIC), { pPr: RIGHT }],
    [field('QTD', SMALL_ITALIC), { pPr: RIGHT }],
    [field('TOTAL', SMALL_ITALIC), { pPr: RIGHT }],
  ],
  '<w:cantSplit/>'
);

const dateFooterRow = tableRow(
  SALES_GRID,
  [
    [run('Vendas no dia: ', BOLD) + aggregate('count', 'vendas', BOLD), { span: 3, pPr: RIGHT }],
    [aggregate('sum', 'vendas.QTD', BOLD), { pPr: RIGHT }],
    [aggregate('sum', 'vendas.TOTAL', BOLD), { pPr: RIGHT }],
  ],
  '<w:cantSplit/>'
);

const grandTotalRow = tableRow(
  SALES_GRID,
  [
    [
      run('Total geral: ', BOLD) + aggregate('count', 'dias.vendas', BOLD) + run(' vendas', BOLD),
      { span: 3, pPr: RIGHT, tcPr: SHADE_HEADER },
    ],
    [aggregate('sum', 'dias.vendas.QTD', BOLD), { pPr: RIGHT, tcPr: SHADE_HEADER }],
    [aggregate('sum', 'dias.vendas.TOTAL', BOLD), { pPr: RIGHT, tcPr: SHADE_HEADER }],
  ],
  '<w:cantSplit/>'
);

const noDataRow = tableRow(SALES_GRID, [
  [run('Nenhuma venda no período.', ITALIC), { span: 5, pPr: '<w:jc w:val="center"/>' }],
]);

const salesTable = table(
  SALES_GRID,
  columnHeaderRow +
    rowControl(
      'dx:list:dias',
      dateRow +
        rowControl('dx:list:vendas', saleRow + rowControl('dx:list:produtos', productRow)) +
        dateFooterRow
    ) +
    grandTotalRow +
    rowControl('dx:unless:dias', noDataRow)
);

// ---- Payment tables

const summaryTable = (firstLabel, listTag, keyField) =>
  table(
    SUMMARY_GRID,
    tableRow(SUMMARY_GRID, headerCells([firstLabel, 'Vendas', 'Total'], 1), '<w:tblHeader/>') +
      rowControl(
        `dx:list:${listTag}`,
        tableRow(SUMMARY_GRID, [
          [field(keyField)],
          [field('QTD'), { pPr: RIGHT }],
          [field('TOTAL'), { pPr: RIGHT }],
        ])
      )
  );

// ---------------------------------------------------------------------------------------------
// Parts

const heading = (text) =>
  paragraph(run(text, BOLD), '<w:keepNext/><w:spacing w:before="240" w:after="120"/>');

const body =
  salesTable +
  heading('Formas de pagamento') +
  summaryTable('Forma de pagamento', 'formas', 'FORMA') +
  heading('Prazos de pagamento') +
  summaryTable('Prazo de pagamento', 'prazos', 'PRAZO') +
  paragraph('') +
  '<w:sectPr><w:headerReference w:type="default" r:id="rId3"/>' +
  '<w:footerReference w:type="default" r:id="rId4"/>' +
  '<w:pgSz w:w="11906" w:h="16838"/>' +
  '<w:pgMar w:top="1418" w:right="1134" w:bottom="1134" w:left="1134" w:header="567" ' +
  'w:footer="567" w:gutter="0"/><w:cols w:space="720"/></w:sectPr>';

const RIGHT_TAB = `<w:tabs><w:tab w:val="right" w:pos="${TEXT_WIDTH}"/></w:tabs>`;
const header =
  paragraph(field('company', `${BOLD}<w:sz w:val="24"/><w:szCs w:val="24"/>`)) +
  paragraph(field('title', `${BOLD}<w:sz w:val="28"/><w:szCs w:val="28"/>`)) +
  paragraph(
    run('Período: ') +
      field('period.start') +
      run(' a ') +
      field('period.end') +
      tab() +
      run('Emitido em: ') +
      issueTime(),
    `${RIGHT_TAB}<w:pBdr><w:bottom w:val="single" w:sz="6" w:space="4" w:color="auto"/></w:pBdr>` +
      '<w:spacing w:after="240"/>'
  );

const footer = paragraph(
  run('Página ') + complexField('PAGE', '1') + run(' de ') + complexField('NUMPAGES', '1'),
  RIGHT
);

const styles =
  `<w:styles xmlns:w="${W}"><w:docDefaults><w:rPrDefault><w:rPr>` +
  '<w:rFonts w:ascii="Calibri" w:hAnsi="Calibri" w:eastAsia="Calibri" w:cs="Calibri"/>' +
  '<w:sz w:val="18"/><w:szCs w:val="18"/><w:lang w:val="pt-BR" w:eastAsia="en-US" w:bidi="ar-SA"/>' +
  '</w:rPr></w:rPrDefault><w:pPrDefault><w:pPr><w:spacing w:after="0" w:line="240" ' +
  'w:lineRule="auto"/></w:pPr></w:pPrDefault></w:docDefaults>' +
  '<w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/>' +
  '<w:qFormat/></w:style></w:styles>';

const files = {
  '[Content_Types].xml':
    `<Types xmlns="${CT}">` +
    '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>' +
    '<Default Extension="xml" ContentType="application/xml"/>' +
    `<Override PartName="/word/document.xml" ContentType="${WML}.document.main+xml"/>` +
    `<Override PartName="/word/styles.xml" ContentType="${WML}.styles+xml"/>` +
    `<Override PartName="/word/settings.xml" ContentType="${WML}.settings+xml"/>` +
    `<Override PartName="/word/header1.xml" ContentType="${WML}.header+xml"/>` +
    `<Override PartName="/word/footer1.xml" ContentType="${WML}.footer+xml"/>` +
    '</Types>',
  '_rels/.rels':
    `<Relationships xmlns="${REL}">` +
    `<Relationship Id="rId1" Type="${R}/officeDocument" Target="word/document.xml"/>` +
    '</Relationships>',
  'word/_rels/document.xml.rels':
    `<Relationships xmlns="${REL}">` +
    `<Relationship Id="rId1" Type="${R}/styles" Target="styles.xml"/>` +
    `<Relationship Id="rId2" Type="${R}/settings" Target="settings.xml"/>` +
    `<Relationship Id="rId3" Type="${R}/header" Target="header1.xml"/>` +
    `<Relationship Id="rId4" Type="${R}/footer" Target="footer1.xml"/>` +
    '</Relationships>',
  'word/styles.xml': styles,
  // Word 2013 and later (compatibility mode 15) is the version that edits repeating sections.
  'word/settings.xml':
    `<w:settings xmlns:w="${W}"><w:compat>` +
    '<w:compatSetting w:name="compatibilityMode" w:uri="http://schemas.microsoft.com/office/word" w:val="15"/>' +
    '</w:compat></w:settings>',
  'word/document.xml': `<w:document ${ROOT_NS}><w:body>${body}</w:body></w:document>`,
  'word/header1.xml': `<w:hdr ${ROOT_NS}>${header}</w:hdr>`,
  'word/footer1.xml': `<w:ftr ${ROOT_NS}>${footer}</w:ftr>`,
};

const entries = {};
for (const [name, xml] of Object.entries(files)) {
  entries[name] = [strToU8(XML_DECL + xml), { mtime: ZIP_DATE }];
}
const bytes = zipSync(entries, { level: 9 });

mkdirSync(OUT, { recursive: true });
const template = new URL('template-sales-by-date.docx', OUT);
writeFileSync(template, bytes);
console.log(`wrote ${fileURLToPath(template)} (${bytes.length} bytes)`);

const json = new URL('sales-by-date.json', OUT);
writeFileSync(json, `${JSON.stringify(data, null, 2)}\n`);
console.log(`wrote ${fileURLToPath(json)}`);

// ---------------------------------------------------------------------------------------------
// Schema. Keys are full paths from the root of the prepared data; `[]` marks a list.

const BRL = { type: 'currency', currency: 'BRL' };
const COUNT = { type: 'number', decimals: 0 };
const DATE = { type: 'date', pattern: 'dd/MM/yyyy' };
const TEXT = { type: 'text' };
const summaryOf = (list, key) => ({
  [`${list}[].${key}`]: TEXT,
  [`${list}[].QTD`]: COUNT,
  [`${list}[].TOTAL`]: BRL,
});
const schema = {
  version: 1,
  locale: 'pt-BR',
  fields: {
    '@now': { type: 'date', pattern: 'dd/MM/yyyy HH:mm' },
    company: TEXT,
    title: TEXT,
    'period.start': DATE,
    'period.end': DATE,
    'dias[].DTACOMP': DATE,
    'dias[].vendas[].NUMERO': TEXT,
    'dias[].vendas[].CLIENTE': TEXT,
    'dias[].vendas[].VENDEDOR': TEXT,
    'dias[].vendas[].QTD': COUNT,
    'dias[].vendas[].TOTAL': BRL,
    'dias[].vendas[].produtos[].CODIGO': TEXT,
    'dias[].vendas[].produtos[].DESCRICAO': TEXT,
    'dias[].vendas[].produtos[].UNITARIO': BRL,
    'dias[].vendas[].produtos[].QTD': COUNT,
    'dias[].vendas[].produtos[].TOTAL': BRL,
    ...summaryOf('formas', 'FORMA'),
    ...summaryOf('prazos', 'PRAZO'),
  },
};
const schemaFile = new URL('sales-by-date.schema.json', OUT);
writeFileSync(schemaFile, `${JSON.stringify(schema, null, 2)}\n`);
console.log(`wrote ${fileURLToPath(schemaFile)}`);
