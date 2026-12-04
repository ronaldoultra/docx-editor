// The "Vendas por data (simplificado)" sample: a portrait sales list in the style of a legacy
// desktop report. `scripts/create-report-samples.mjs` writes it.
//
// Template content:
//
// - Page header in three blocks: the company and the title; "Data Emissão" and the period;
//   the date and time of issue and "Página PAGE de NUMPAGES".
// - One borderless table in 7 pt Arial with blue data: a column header row with a dashed
//   bottom edge, a row-level `dx:list:dias` band (date row, `dx:list:vendas` sale row with an
//   exact height, and a day footer with the count and the sums), a `dx:unless:dias` row for no
//   data, and a grand total row with a dashed top edge.
// - "Parâmetros": the filters in two label and value columns, and the options as check boxes.
//   A check box is a bordered cell; a true option shows an X. A symbol font such as Segoe UI
//   Symbol is not always present where the report becomes a PDF.
//
// The data comes from the flat sales in one step:
//
//   groupRows(vendas, {
//     groups: [{ by: 'DTACOMP', as: 'dias' }], items: 'vendas',
//     sum: ['QTD', 'BRUTO', 'FRETE', 'FRETEIRO', 'DESPESAS', 'TOTAL'],
//   });
//
// All names are fictional.

import {
  BOLD,
  CENTER,
  RIGHT,
  createDocxWriter,
  packageDocx,
  round2,
  sectionProperties,
} from '../lib/report-sample-docx.mjs';

// ---------------------------------------------------------------------------------------------
// Fictional data

const PARTNERS = {
  A: ['1949563', 'ALFA SISTEMAS LTDA'],
  B: ['1019161', 'RODRIGO MENDES DE OLIVEIRA'],
  C: ['1997912', 'SUPERMERCADO REALCE'],
  D: ['1640180', 'AGROVALE AGROINDUSTRIAL'],
};

// [date, partner, quantity, gross total, expenses, options], sorted by date.
const LINES = [
  ['2026-11-08', 'A', 1, 17.32, 0.4],
  ['2026-11-08', 'A', 1, 96.54, 0],
  ['2026-11-08', 'A', 1, 96.54, 0],
  ['2026-11-08', 'A', 1, 96.54, 0],
  ['2026-11-09', 'A', 1, 96.54, 0],
  ['2026-11-09', 'A', 2, 144.47, 364.73],
  ['2026-11-09', 'A', 1, 82.18, 0],
  ['2026-11-09', 'A', 1, 78.03, 0],
  ['2026-11-09', 'A', 1, 97.01, 241.35],
  ['2026-11-10', 'A', 1, 96.54, 0],
  ['2026-11-10', 'A', 1, 96.54, 0],
  ['2026-11-10', 'A', 1, 96.54, 0],
  ['2026-11-10', 'A', 1, 96.54, 0],
  ['2026-11-10', 'A', 1, 94.2, 0],
  ['2026-11-10', 'A', 1, 96.54, 0],
  ['2026-11-11', 'A', 1, 96.54, 0],
  ['2026-11-11', 'A', 2, 165.44, 0],
  ['2026-11-11', 'A', 1, 96.54, 0],
  ['2026-11-11', 'A', 10, 965.42, 0],
  ['2026-11-11', 'B', 1, 94.6, 0],
  ['2026-11-12', 'A', 1, 96.54, 0],
  ['2026-11-13', 'A', 2, 137.41, 0],
  ['2026-11-13', 'D', 1, 82.66, 4.35],
  ['2026-11-13', 'C', 2, 128.27, 7.69],
  ['2026-11-13', 'D', 1, 22.77, 4.35],
  ['2026-11-13', 'A', 1, 44.29, 0],
  ['2026-11-13', 'D', 1, 22.77, 4.35],
  ['2026-11-13', 'D', 1, 59.89, 0],
  ['2026-11-16', 'A', 1, 96.54, 0],
  ['2026-11-16', 'D', 2, 82.66, 4.35],
  ['2026-11-16', 'C', 1, 88.09, 0],
  ['2026-11-18', 'D', 1, 59.89, 0],
  ['2026-11-18', 'D', 1, 59.89, 0],
  ['2026-11-19', 'D', 1, 59.89, 0],
  ['2026-11-19', 'D', 1, 60.01, 150.03],
  // A sale with no invoice: the invoice number stays blank.
  ['2026-11-19', 'D', 1, 22.77, 4.35, { noInvoice: true }],
];

const vendas = LINES.map(([date, partner, quantity, gross, expenses, extra = {}], index) => {
  const [code, name] = PARTNERS[partner];
  return {
    NOTA: extra.noInvoice ? '' : String(529414 + index),
    VENDA: 1035769 + index,
    COD_OPERACAO: '1000',
    OPERACAO: 'VENDA DE PRODUCAO',
    COD_PARCEIRO: code,
    PARCEIRO: name,
    TIPO: 'N',
    DTACOMP: date,
    QTD: quantity,
    BRUTO: gross,
    FRETE: 0,
    FRETEIRO: 0,
    DESPESAS: expenses,
    TOTAL: round2(gross + expenses),
  };
});

const header = {
  empresa: 'COMERCIAL EXEMPLO - MATRIZ',
  titulo: 'Relatório de Vendas (por Data) - Simplificado',
  emissao: '2026-12-04T13:22:03',
  periodo: { inicio: '2026-11-01', fim: '2026-12-31' },
  filtros: {
    parceiro: 'TODOS (0)',
    categoria: 'TODAS',
    produto: 'TODOS (0)',
    operacao: 'TODAS (0)',
    vendedor: 'TODOS (0)',
    marca: 'TODAS',
    agrupamento: 'TODOS (0)',
    tipoParceiro: 'TODOS',
    obra: 'TODAS (0)',
    indPresenca: 'TODOS',
    transportadora: 'TODAS (0)',
    motorista: 'TODOS (0)',
    filial: 'COMERCIAL EXEMPLO - MATRIZ (1)',
    cidade: 'TODAS (0)',
    regiao: 'TODAS',
    afinidade: 'TODAS',
    contrato: 'TODOS (0)',
    vendedorParceiro: 'TODOS',
    pisCofins: 'TODOS (0)',
  },
  opcoes: {
    listarProdutos: false,
    incluirNotasFiscais: true,
    mostrarValor: true,
    totalizarFormaPagamento: false,
  },
};

// ---------------------------------------------------------------------------------------------
// Template

const MONEY = ['BRUTO', 'FRETE', 'FRETEIRO', 'DESPESAS', 'TOTAL'];

const LEFT = [
  ['Parceiro', 'parceiro'],
  ['Categoria', 'categoria'],
  ['Produto', 'produto'],
  ['Operação', 'operacao'],
  ['Vendedor', 'vendedor'],
  ['Marca', 'marca'],
  ['Agrupamento', 'agrupamento'],
  ['Tipo Parceiro', 'tipoParceiro'],
  ['Obra', 'obra'],
  ['Ind. Presença', 'indPresenca'],
];
const MIDDLE = [
  ['Transportadora', 'transportadora'],
  ['Motorista', 'motorista'],
  ['Filial', 'filial'],
  ['Cidade', 'cidade'],
  ['Região', 'regiao'],
  ['Afinidade', 'afinidade'],
  ['Contrato', 'contrato'],
  ['Vendedor Parceiro', 'vendedorParceiro'],
  ['PIS/Cofins', 'pisCofins'],
];
const CHECKS = [
  ['Listar Produtos', 'listarProdutos'],
  ['Incluir Notas Fiscais', 'incluirNotasFiscais'],
  ['Mostrar Valor', 'mostrarValor'],
  ['Tot. forma de Pgto.', 'totalizarFormaPagamento'],
];

function template() {
  const { run, tab, paragraph, field, block, complexField, tableRow, table } = createDocxWriter({
    paragraph: 0x2a1b0000,
    text: 0x4c3d0000,
    control: 9000,
  });

  const BLUE = '<w:color w:val="1F2FA8"/>';
  const TOTAL = `${BOLD}${BLUE}`;
  const CHECK = `${BOLD}${BLUE}<w:sz w:val="12"/><w:szCs w:val="12"/>`;
  const dashed = (edge) => `<w:${edge} w:val="dashed" w:sz="8" w:space="0" w:color="auto"/>`;
  const box =
    '<w:tcBorders>' +
    ['top', 'left', 'bottom', 'right']
      .map((edge) => `<w:${edge} w:val="single" w:sz="4" w:space="0" w:color="1F2FA8"/>`)
      .join('') +
    '</w:tcBorders><w:vAlign w:val="center"/>';
  const NO_BORDER = { margin: 28 };

  // A4 portrait with 1 cm side margins: 11906 - 2 * 567 = 10772 twips of text width.
  const GRID = [600, 700, 2050, 2900, 350, 450, 850, 600, 650, 800, 822];
  const HEADER_GRID = [4772, 3000, 3000];
  const PARAM_GRID = [1300, 2200, 1500, 2400, 2100, 200, 1072];

  // ---- Page header

  const pageHeader =
    table(
      HEADER_GRID,
      tableRow(HEADER_GRID, [
        [[field('empresa'), field('titulo')]],
        [
          [run('Data Emissão'), field('periodo.inicio') + run(' à ') + field('periodo.fim')],
          { pPr: CENTER },
        ],
        [
          [
            field('emissao'),
            run('Página ') +
              complexField('PAGE', '1') +
              run(' de ') +
              complexField('NUMPAGES', '1'),
          ],
          { pPr: RIGHT },
        ],
      ]),
      NO_BORDER
    ) + paragraph('', '<w:spacing w:after="60"/>');

  // ---- Sales table

  const LABELS = [
    ['Nº Nota', RIGHT],
    ['Nº Venda', RIGHT],
    ['Cód. Operação', ''],
    ['Cód. Parceiro', CENTER],
    ['Tipo', CENTER],
    ['Qtd', RIGHT],
    ['Total Bruto', RIGHT],
    ['Frete', RIGHT],
    ['Freteiro', RIGHT],
    ['Desp. Aces. Seguro', RIGHT],
    ['Total Venda', RIGHT],
  ];
  const columnHeaderRow = tableRow(
    GRID,
    LABELS.map(([label, pPr]) => [
      run(label, BLUE),
      {
        pPr,
        tcPr: `<w:tcBorders>${dashed('bottom')}</w:tcBorders><w:vAlign w:val="bottom"/>`,
      },
    ]),
    '<w:cantSplit/><w:tblHeader/>'
  );

  const dateRow = tableRow(
    GRID,
    [[field('DTACOMP', BOLD), { span: 11, pPr: '<w:keepNext/><w:spacing w:before="80"/>' }]],
    '<w:cantSplit/>'
  );

  // An exact height keeps each sale on one line, as the legacy report does.
  const saleRow = tableRow(
    GRID,
    [
      [field('NOTA', BLUE), { pPr: RIGHT }],
      [field('VENDA', BLUE), { pPr: RIGHT }],
      [field('COD_OPERACAO', BLUE) + run(' ', BLUE) + field('OPERACAO', BLUE)],
      [field('COD_PARCEIRO', BLUE) + run(' ', BLUE) + field('PARCEIRO', BLUE)],
      [field('TIPO', BLUE), { pPr: CENTER }],
      [field('QTD', BLUE), { pPr: RIGHT }],
      ...MONEY.map((key) => [field(key, BLUE), { pPr: RIGHT }]),
    ],
    '<w:cantSplit/><w:trHeight w:val="210" w:hRule="exact"/>'
  );

  const totalCells = (pPr = '', tcPr = '') => [
    [field('totals.QTD', TOTAL), { pPr: `${pPr}${RIGHT}`, tcPr }],
    ...MONEY.map((key) => [field(`totals.${key}`, TOTAL), { pPr: `${pPr}${RIGHT}`, tcPr }]),
  ];
  const COUNT_LABEL = run('Total de Registros de Vendas:', BLUE);

  const dateFooterRow = tableRow(
    GRID,
    [
      [COUNT_LABEL, { span: 3, pPr: '<w:ind w:left="900"/>' }],
      [field('totals.count', TOTAL), { span: 2, pPr: '<w:ind w:left="300"/>' }],
      ...totalCells(),
    ],
    '<w:cantSplit/>'
  );

  // A short spacer row keeps the dashed edge clear of the last day footer.
  const spacerRow = tableRow(
    GRID,
    [['', { span: 11 }]],
    '<w:trHeight w:val="80" w:hRule="exact"/>'
  );

  const GAP = '<w:spacing w:before="40"/>';
  const DASHED_TOP = `<w:tcBorders>${dashed('top')}</w:tcBorders>`;
  const grandTotalRow = tableRow(
    GRID,
    [
      [COUNT_LABEL, { span: 3, pPr: `${GAP}<w:ind w:left="900"/>`, tcPr: DASHED_TOP }],
      [
        field('totals.count', TOTAL) + tab(BLUE) + run('Total Geral:', BLUE),
        {
          span: 2,
          pPr: `${GAP}<w:tabs><w:tab w:val="right" w:pos="3200"/></w:tabs><w:ind w:left="300"/>`,
          tcPr: DASHED_TOP,
        },
      ],
      ...totalCells(GAP, DASHED_TOP),
    ],
    '<w:cantSplit/><w:trHeight w:val="260"/>'
  );

  const noDataRow = tableRow(GRID, [
    [run('Nenhuma venda no período.', BLUE), { span: 11, pPr: CENTER }],
  ]);

  const salesTable = table(
    GRID,
    columnHeaderRow +
      block('dx:list:dias', dateRow + block('dx:list:vendas', saleRow) + dateFooterRow) +
      block('dx:unless:dias', noDataRow) +
      spacerRow +
      grandTotalRow,
    NO_BORDER
  );

  // ---- Parameters: two label and value columns, then the check boxes

  const pair = (entry) =>
    entry
      ? [
          [run(`${entry[0]}:`, BLUE), { pPr: RIGHT }],
          [field(`filtros.${entry[1]}`, BLUE), { pPr: '<w:ind w:left="80"/>' }],
        ]
      : [[''], ['']];
  const check = (entry) =>
    entry
      ? [
          [run(entry[0], BLUE), { pPr: '<w:ind w:left="600"/>' }],
          [field(`opcoes.${entry[1]}`, CHECK), { pPr: CENTER, tcPr: box }],
          [''],
        ]
      : [[''], [''], ['']];

  let paramRows = tableRow(
    PARAM_GRID,
    [[run('Parâmetros:', BLUE), { span: 7, pPr: '<w:spacing w:before="80" w:after="40"/>' }]],
    '<w:cantSplit/>'
  );
  for (let index = 0; index < LEFT.length; index += 1) {
    paramRows += tableRow(
      PARAM_GRID,
      [...pair(LEFT[index]), ...pair(MIDDLE[index]), ...check(CHECKS[index])],
      '<w:cantSplit/><w:trHeight w:val="190" w:hRule="exact"/>'
    );
  }

  const body =
    salesTable +
    table(PARAM_GRID, paramRows, NO_BORDER) +
    paragraph('') +
    sectionProperties({
      width: 11906,
      height: 16838,
      margins: { top: 1247, right: 567, bottom: 567, left: 567, header: 397, footer: 397 },
    });

  return packageDocx({ body, header: pageHeader, font: 'Arial', halfPoints: 14 });
}

// ---------------------------------------------------------------------------------------------
// Schema

function schema() {
  const DEC = { type: 'number', decimals: 2 };
  const INT = { type: 'number', decimals: 0 };
  const TEXT = { type: 'text' };
  const SHORT_DATE = { type: 'date', pattern: 'dd/MM/yy' };
  const CHECKBOX = { type: 'boolean', trueLabel: 'X', falseLabel: '' };
  const sale = 'dias[].vendas[].';
  const totals = (prefix) => ({
    [`${prefix}totals.count`]: INT,
    [`${prefix}totals.QTD`]: INT,
    ...Object.fromEntries(MONEY.map((key) => [`${prefix}totals.${key}`, DEC])),
  });
  return {
    version: 1,
    locale: 'pt-BR',
    fields: {
      empresa: TEXT,
      titulo: TEXT,
      emissao: { type: 'date', pattern: 'dd/MM/yy - HH:mm:ss' },
      'periodo.inicio': SHORT_DATE,
      'periodo.fim': SHORT_DATE,
      'dias[].DTACOMP': SHORT_DATE,
      [`${sale}NOTA`]: TEXT,
      [`${sale}VENDA`]: INT,
      [`${sale}COD_OPERACAO`]: TEXT,
      [`${sale}OPERACAO`]: TEXT,
      [`${sale}COD_PARCEIRO`]: TEXT,
      [`${sale}PARCEIRO`]: TEXT,
      [`${sale}TIPO`]: TEXT,
      [`${sale}QTD`]: INT,
      ...Object.fromEntries(MONEY.map((key) => [`${sale}${key}`, DEC])),
      ...totals('dias[].'),
      ...totals(''),
      ...Object.fromEntries([...LEFT, ...MIDDLE].map(([, key]) => [`filtros.${key}`, TEXT])),
      ...Object.fromEntries(CHECKS.map(([, key]) => [`opcoes.${key}`, CHECKBOX])),
    },
  };
}

export const salesSimplifiedSample = {
  name: 'sales-simplified',
  template,
  schema,
  prepare({ groupRows }) {
    const grouped = groupRows(vendas, {
      groups: [{ by: 'DTACOMP', as: 'dias' }],
      items: 'vendas',
      sum: ['QTD', ...MONEY],
    });
    if (!grouped.ok) throw new Error(`groupRows: ${grouped.code}`);
    return { ...header, ...grouped.data };
  },
};
