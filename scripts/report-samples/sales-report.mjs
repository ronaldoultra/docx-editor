// The "Relatório de vendas (completo)" sample: a landscape sales report with every filter and
// option of a sales report form. `scripts/create-report-samples.mjs` writes it.
//
// Template content:
//
// - Page header: `empresa`, `emissao`, `titulo`, the period, the branch, the order, and
//   "Página PAGE de NUMPAGES".
// - "Filtros": the 29 filters of the form, two for each row.
// - "Parâmetros": the form options as "Sim" or "Não". The discount filter is inline
//   `dx:if` and `dx:unless` text.
// - "Vendas": a row-level `dx:list:dias` band with a date row, a `dx:list:vendas` sale row, a
//   day footer, and a day Flex row. The product rows sit under `dx:if:$.opcoes.listarProdutos`;
//   the `$.` path reads the option at the data root from inside the lists. The auxiliary unit
//   is inline `dx:if:$.opcoes.unidadeAuxiliar` text. A grand total row, a Flex row, and a
//   `dx:unless:dias` row with the message for no data follow.
// - Two block-level `dx:if` summaries: totals by payment form, and by form and term.
//
// The data comes from the flat rows in two steps:
//
//   const sales = attachRows(vendas, produtos, { on: 'VENDA_ID', as: 'produtos' });
//   const grouped = groupRows(sales, {
//     groups: [{ by: 'DTACOMP', as: 'dias' }], items: 'vendas', sum: ['TOTAL', 'FLEX'],
//   });
//
// All names are fictional.

import {
  BOLD,
  CENTER,
  ITALIC,
  RIGHT,
  createDocxWriter,
  packageDocx,
  round2,
  sectionProperties,
} from '../lib/report-sample-docx.mjs';

// ---------------------------------------------------------------------------------------------
// Fictional data

const filtros = {
  periodo: { inicio: '2026-11-01', fim: '2026-12-31' },
  filial: 'COMERCIAL EXEMPLO - MATRIZ',
  parceiro: 'TODOS',
  grupoEconomico: 'TODOS',
  obra: 'TODAS',
  tipoParceiro: 'TODOS',
  tipoPessoa: 'TODOS',
  estado: 'TODOS',
  cidade: 'TODAS',
  regiao: 'TODAS',
  vendedor: 'TODOS',
  vendedorParceiro: 'TODOS',
  categoria: 'TODAS',
  lote: 'TODOS',
  indPresenca: 'TODOS',
  produto: 'TODOS',
  classificacao: 'TODAS',
  agrupamento: 'TODOS',
  marca: 'TODAS',
  tipoProduto: 'TODOS',
  atividade: 'TODAS',
  grupoNegocio: 'TODOS',
  afinidade: 'TODAS',
  pisCofins: 'TODOS',
  operacao: 'TODAS',
  formaPagamento: 'TODAS',
  condRecebimento: 'TODOS',
  contrato: 'TODOS',
  transportadora: 'TODAS',
  motorista: 'TODOS',
};

const opcoes = {
  incluirNotasFiscais: true,
  apenasNotasFiscais: false,
  listarProdutos: true,
  unidadeAuxiliar: true,
  totalizarFormaPagamento: true,
  totalizarFormaCondicao: true,
  calcularFlex: true,
  somenteOferta: false,
  filtrarDesconto: false,
  descontoCondicao: 'maior que',
  descontoPercentual: 0,
  ordem: 'Data',
};

// code: [description, brand, unit, unit price, auxiliary unit, auxiliary factor]
const CATALOG = {
  1001: ['Cimento CP II 50 kg', 'Fortecim', 'SC', 38.9, 'KG', 50],
  1002: ['Argamassa AC-II 20 kg', 'Colafix', 'SC', 27.5, 'KG', 20],
  2010: ['Tinta acrílica fosca 18 L', 'Corbela', 'LT', 389.0, 'L', 18],
  2011: ['Rolo de lã 23 cm', 'Pintafácil', 'UN', 24.9, 'UN', 1],
  3005: ['Tubo PVC 100 mm 6 m', 'Hidroplast', 'BR', 96.4, 'M', 6],
  3006: ['Joelho PVC 100 mm 90°', 'Hidroplast', 'UN', 8.75, 'UN', 1],
  4020: ['Fio flexível 2,5 mm rolo 100 m', 'Condumax', 'RL', 219.0, 'M', 100],
  4021: ['Disjuntor bipolar 32 A', 'Voltare', 'UN', 54.9, 'UN', 1],
  5100: ['Piso cerâmico 60x60 cx 2,16 m²', 'Ceramare', 'CX', 89.9, 'M2', 2.16],
  5101: ['Rejunte flexível 1 kg', 'Colafix', 'UN', 12.4, 'KG', 1],
};

const sale = (id, date, partner, place, seller, operation, payment, invoice, flex, items) => ({
  id,
  date,
  partner,
  place,
  seller,
  operation,
  payment,
  invoice,
  flex,
  items,
});

// Sorted by date, as the API returns them. Items are [code, quantity, discount %].
const SALES = [
  sale(
    5001,
    '2026-11-03',
    [120, 'Construtora Alicerce Firme Ltda.'],
    ['Campinas', 'SP'],
    'Carlos Lima',
    'Venda',
    ['Boleto', '30/60 dias'],
    true,
    12.4,
    [
      [1001, 40, 3],
      [1002, 25, 0],
    ]
  ),
  sale(
    5002,
    '2026-11-03',
    [87, 'Marina Costa Alves'],
    ['Valinhos', 'SP'],
    'Beatriz Nunes',
    'Venda',
    ['PIX', 'À vista'],
    true,
    0,
    [
      [2010, 2, 0],
      [2011, 3, 0],
    ]
  ),
  sale(
    5003,
    '2026-11-03',
    [301, 'Reformas Casa Nova ME'],
    ['Campinas', 'SP'],
    'Carlos Lima',
    'Venda',
    ['Cartão de crédito', '3x sem juros'],
    false,
    -4.1,
    [
      [5100, 18, 5],
      [5101, 6, 5],
    ]
  ),
  sale(
    5004,
    '2026-11-12',
    [45, 'João Pedro Martins'],
    ['Sumaré', 'SP'],
    'Diego Ramos',
    'Venda',
    ['Dinheiro', 'À vista'],
    true,
    1.8,
    [[3006, 10, 0]]
  ),
  sale(
    5005,
    '2026-11-12',
    [120, 'Construtora Alicerce Firme Ltda.'],
    ['Campinas', 'SP'],
    'Carlos Lima',
    'Venda',
    ['Boleto', '30/60 dias'],
    true,
    25.0,
    [
      [3005, 30, 4],
      [3006, 60, 4],
      [4020, 5, 2],
    ]
  ),
  sale(
    5006,
    '2026-11-12',
    [512, 'Elétrica Ponto Certo'],
    ['Hortolândia', 'SP'],
    'Beatriz Nunes',
    'Venda',
    ['Cartão de débito', 'À vista'],
    true,
    3.3,
    [
      [4021, 12, 0],
      [4020, 2, 0],
    ]
  ),
  // A partner name longer than the cell, to show the clip of an `exact` row.
  sale(
    5007,
    '2026-11-25',
    [
      77,
      'Distribuidora de Materiais de Construção e Acabamentos Horizonte Azul Ltda. – Filial Centro',
    ],
    ['Indaiatuba', 'MG'],
    'Diego Ramos',
    'Venda',
    ['Boleto', '30/60/90 dias'],
    true,
    41.7,
    [
      [1001, 120, 6],
      [5100, 40, 6],
      [5101, 20, 6],
    ]
  ),
  sale(
    5008,
    '2026-11-25',
    [87, 'Marina Costa Alves'],
    ['Valinhos', 'SP'],
    'Beatriz Nunes',
    'Devolução',
    ['PIX', 'À vista'],
    false,
    -2.0,
    [[2011, 1, 0]]
  ),
  sale(
    5009,
    '2026-12-02',
    [610, 'Condomínio Jardim das Flores'],
    ['Campinas', 'SP'],
    'Carlos Lima',
    'Venda',
    ['Boleto', '28 dias'],
    true,
    8.9,
    [
      [2010, 6, 8],
      [2011, 6, 8],
    ]
  ),
  sale(
    5010,
    '2026-12-02',
    [45, 'João Pedro Martins'],
    ['Sumaré', 'SP'],
    'Diego Ramos',
    'Venda',
    ['PIX', 'À vista'],
    true,
    0.5,
    [[1002, 4, 0]]
  ),
  sale(
    5011,
    '2026-12-15',
    [301, 'Reformas Casa Nova ME'],
    ['Campinas', 'SP'],
    'Carlos Lima',
    'Venda',
    ['Cartão de crédito', '3x sem juros'],
    true,
    6.2,
    [
      [5100, 22, 3],
      [5101, 8, 3],
      [1002, 10, 3],
    ]
  ),
  sale(
    5012,
    '2026-12-15',
    [512, 'Elétrica Ponto Certo'],
    ['Hortolândia', 'SP'],
    'Beatriz Nunes',
    'Venda',
    ['Boleto', '30/60 dias'],
    true,
    14.0,
    [
      [4020, 8, 5],
      [4021, 20, 5],
    ]
  ),
];

/** The flat sale and product rows. Each sale total is the sum of its product rows. */
function flatRows() {
  const vendas = [];
  const produtos = [];
  for (const entry of SALES) {
    let gross = 0;
    let total = 0;
    let quantity = 0;
    for (const [code, count, discount] of entry.items) {
      const [description, brand, unit, unitPrice, auxUnit, factor] = CATALOG[code];
      const lineGross = round2(count * unitPrice);
      const lineTotal = round2(lineGross * (1 - discount / 100));
      gross = round2(gross + lineGross);
      total = round2(total + lineTotal);
      quantity += count;
      produtos.push({
        VENDA_ID: entry.id,
        CODIGO: String(code),
        DESCRICAO: description,
        MARCA: brand,
        UN: unit,
        QTD: count,
        QTD_AUX: round2(count * factor),
        UN_AUX: auxUnit,
        UNITARIO: unitPrice,
        DESCONTO_PERC: discount,
        TOTAL: lineTotal,
      });
    }
    vendas.push({
      VENDA_ID: entry.id,
      NUMERO: String(entry.id).padStart(6, '0'),
      DTACOMP: entry.date,
      COD_PARCEIRO: String(entry.partner[0]).padStart(5, '0'),
      PARCEIRO: entry.partner[1],
      CIDADE: entry.place[0],
      UF: entry.place[1],
      VENDEDOR: entry.seller,
      OPERACAO: entry.operation,
      FORMA: entry.payment[0],
      CONDICAO: entry.payment[1],
      NF: entry.invoice,
      QTD: quantity,
      BRUTO: gross,
      DESCONTO_PERC: gross === 0 ? 0 : round2((1 - total / gross) * 100),
      TOTAL: total,
      FLEX: entry.flex,
    });
  }
  return { vendas, produtos };
}

/** One row for each value of `keys`, in first-seen order, with the sale count and the sum. */
function summarize(vendas, ...keys) {
  const rows = new Map();
  for (const row of vendas) {
    const id = keys.map((key) => row[key]).join('\u0000');
    const entry = rows.get(id) ?? {
      ...Object.fromEntries(keys.map((key) => [key, row[key]])),
      VENDAS: 0,
      TOTAL: 0,
    };
    entry.VENDAS += 1;
    entry.TOTAL = round2(entry.TOTAL + row.TOTAL);
    rows.set(id, entry);
  }
  return [...rows.values()];
}

// ---------------------------------------------------------------------------------------------
// Template

const FILTERS = [
  ['Filial', 'filial'],
  ['Produto', 'produto'],
  ['Parceiro', 'parceiro'],
  ['Classificação', 'classificacao'],
  ['Grupo Econômico', 'grupoEconomico'],
  ['Agrupamento', 'agrupamento'],
  ['Obra', 'obra'],
  ['Marca', 'marca'],
  ['Tipo Parceiro', 'tipoParceiro'],
  ['Tipo Produto', 'tipoProduto'],
  ['Tipo Pessoa', 'tipoPessoa'],
  ['Atividade', 'atividade'],
  ['Estado', 'estado'],
  ['Grupo Negócio', 'grupoNegocio'],
  ['Cidade', 'cidade'],
  ['Afinidade', 'afinidade'],
  ['Região', 'regiao'],
  ['PIS/Cofins', 'pisCofins'],
  ['Vendedor', 'vendedor'],
  ['Operação', 'operacao'],
  ['Vend. do Parc.', 'vendedorParceiro'],
  ['Forma de Pagamento', 'formaPagamento'],
  ['Categoria', 'categoria'],
  ['Cond. de Receb.', 'condRecebimento'],
  ['Lote', 'lote'],
  ['Contrato', 'contrato'],
  ['Ind. de Presença', 'indPresenca'],
  ['Transportadora', 'transportadora'],
  ['', ''],
  ['Motorista', 'motorista'],
];

const OPTIONS = [
  ['Incluir notas fiscais', 'incluirNotasFiscais', 'Apenas notas fiscais', 'apenasNotasFiscais'],
  ['Listar produtos', 'listarProdutos', 'Unidade de medida auxiliar', 'unidadeAuxiliar'],
  [
    'Totalizar forma de pagamento',
    'totalizarFormaPagamento',
    'Totalizador Forma/Condição',
    'totalizarFormaCondicao',
  ],
  ['Calcular Flex', 'calcularFlex', 'Somente itens vendidos em oferta', 'somenteOferta'],
];

function template() {
  const { run, tab, paragraph, field, block, complexField, tableRow, table } = createDocxWriter({
    paragraph: 0x1a2b0000,
    text: 0x3c4d0000,
    control: 7000,
  });

  const SMALL = '<w:sz w:val="14"/><w:szCs w:val="14"/>';
  const GRAY = '<w:color w:val="595959"/>';
  const PRODUCT = `${ITALIC}${GRAY}${SMALL}`;
  const LABEL = `${BOLD}${SMALL}`;

  // A4 landscape with 2 cm margins: 16838 - 2 * 1134 = 14570 twips of text width.
  const TEXT_WIDTH = 14570;
  const SALES_GRID = [950, 650, 3500, 1900, 1650, 1250, 2370, 900, 1400];
  const FILTER_GRID = [2000, 5285, 2000, 5285];
  const SUMMARY_GRID = [7570, 2500, 2000, 2500];
  const LINES = 'A6A6A6';
  const LIGHT_LINES = 'D9D9D9';

  const shade = (fill) => `<w:shd w:val="clear" w:color="auto" w:fill="${fill}"/>`;
  const SHADE_HEADER = shade('D9D9D9');
  const SHADE_GROUP = shade('F2F2F2');
  const SHADE_LABEL = shade('F7F7F7');

  const headerCells = (labels, rightFrom) =>
    labels.map((label, index) => [
      run(label, BOLD),
      { tcPr: SHADE_HEADER, pPr: index >= rightFrom ? RIGHT : '' },
    ]);

  const heading = (text) =>
    paragraph(
      run(text, `${BOLD}<w:sz w:val="20"/><w:szCs w:val="20"/>`),
      '<w:keepNext/><w:spacing w:before="240" w:after="100"/>'
    );

  // ---- Filters and options

  const filterPair = ([label, key]) => [
    [run(label, LABEL), { tcPr: SHADE_LABEL }],
    [key ? field(`filtros.${key}`, SMALL) : ''],
  ];
  let filterRows = '';
  for (let index = 0; index < FILTERS.length; index += 2) {
    filterRows += tableRow(
      FILTER_GRID,
      [...filterPair(FILTERS[index]), ...filterPair(FILTERS[index + 1])],
      '<w:cantSplit/>'
    );
  }

  let optionRows = '';
  for (const [labelA, keyA, labelB, keyB] of OPTIONS) {
    optionRows += tableRow(
      FILTER_GRID,
      [
        [run(labelA, LABEL), { tcPr: SHADE_LABEL }],
        [field(`opcoes.${keyA}`, SMALL)],
        [run(labelB, LABEL), { tcPr: SHADE_LABEL }],
        [field(`opcoes.${keyB}`, SMALL)],
      ],
      '<w:cantSplit/>'
    );
  }
  // The discount filter is inline conditional text.
  optionRows += tableRow(
    FILTER_GRID,
    [
      [run('Ordem', LABEL), { tcPr: SHADE_LABEL }],
      [field('opcoes.ordem', SMALL)],
      [run('Vendas com desconto', LABEL), { tcPr: SHADE_LABEL }],
      [
        block('dx:unless:opcoes.filtrarDesconto', run('Todas', SMALL)) +
          block(
            'dx:if:opcoes.filtrarDesconto',
            run('Apenas ', SMALL) +
              field('opcoes.descontoCondicao', SMALL) +
              run(' ', SMALL) +
              field('opcoes.descontoPercentual', SMALL) +
              run('%', SMALL)
          ),
      ],
    ],
    '<w:cantSplit/>'
  );

  // ---- Sales by date

  const columnHeaderRow = tableRow(
    SALES_GRID,
    headerCells(
      [
        'Número',
        'NF',
        'Parceiro',
        'Cidade/UF',
        'Vendedor',
        'Operação',
        'Forma/Condição',
        'Desc. %',
        'Total',
      ],
      7
    ),
    '<w:cantSplit/><w:tblHeader/>'
  );

  const dateRow = tableRow(
    SALES_GRID,
    [
      [
        run('Data: ', BOLD) + field('DTACOMP', BOLD),
        { span: 9, tcPr: SHADE_GROUP, pPr: '<w:keepNext/>' },
      ],
    ],
    '<w:cantSplit/>'
  );

  // 0.5 cm, exact: a partner name longer than the cell is clipped, not wrapped.
  const saleRow = tableRow(
    SALES_GRID,
    [
      [field('NUMERO')],
      [field('NF'), { pPr: CENTER }],
      [field('COD_PARCEIRO') + run(' - ') + field('PARCEIRO')],
      [field('CIDADE') + run('/') + field('UF')],
      [field('VENDEDOR')],
      [field('OPERACAO')],
      [field('FORMA') + run(' / ') + field('CONDICAO')],
      [field('DESCONTO_PERC'), { pPr: RIGHT }],
      [field('TOTAL'), { pPr: RIGHT }],
    ],
    '<w:cantSplit/><w:trHeight w:val="284" w:hRule="exact"/>'
  );

  const productRow = tableRow(
    SALES_GRID,
    [
      [field('CODIGO', PRODUCT), { pPr: '<w:ind w:left="170"/>' }],
      [field('DESCRICAO', PRODUCT), { span: 2 }],
      [field('MARCA', PRODUCT)],
      [
        field('QTD', PRODUCT) +
          run(' ', PRODUCT) +
          field('UN', PRODUCT) +
          block(
            'dx:if:$.opcoes.unidadeAuxiliar',
            run(' (', PRODUCT) +
              field('QTD_AUX', PRODUCT) +
              run(' ', PRODUCT) +
              field('UN_AUX', PRODUCT) +
              run(')', PRODUCT)
          ),
        { pPr: RIGHT },
      ],
      [run('Unit. ', PRODUCT) + field('UNITARIO', PRODUCT), { span: 2, pPr: RIGHT }],
      [field('DESCONTO_PERC', PRODUCT), { pPr: RIGHT }],
      [field('TOTAL', PRODUCT), { pPr: RIGHT }],
    ],
    '<w:cantSplit/>'
  );

  const totalRow = (label, tcPr = '') =>
    tableRow(
      SALES_GRID,
      [
        [label, { span: 8, pPr: RIGHT, tcPr }],
        [field('totals.TOTAL', BOLD), { pPr: RIGHT, tcPr }],
      ],
      '<w:cantSplit/>'
    );

  const dayFlex = `${ITALIC}${GRAY}`;
  const dateFooterRow = totalRow(run('Vendas no dia: ', BOLD) + field('totals.count', BOLD));
  const dateFlexRow = tableRow(
    SALES_GRID,
    [
      [run('Flex do dia:', dayFlex), { span: 8, pPr: RIGHT }],
      [field('totals.FLEX', dayFlex), { pPr: RIGHT }],
    ],
    '<w:cantSplit/>'
  );
  const grandTotalRow = totalRow(
    run('Total geral: ', BOLD) + field('totals.count', BOLD) + run(' vendas', BOLD),
    SHADE_HEADER
  );
  const grandFlexRow = tableRow(
    SALES_GRID,
    [
      [run('Flex total:', BOLD), { span: 8, pPr: RIGHT, tcPr: SHADE_HEADER }],
      [field('totals.FLEX', BOLD), { pPr: RIGHT, tcPr: SHADE_HEADER }],
    ],
    '<w:cantSplit/>'
  );
  const noDataRow = tableRow(SALES_GRID, [
    [run('Nenhuma venda no período.', ITALIC), { span: 9, pPr: CENTER }],
  ]);

  const salesTable = table(
    SALES_GRID,
    columnHeaderRow +
      block(
        'dx:list:dias',
        dateRow +
          block(
            'dx:list:vendas',
            saleRow + block('dx:if:$.opcoes.listarProdutos', block('dx:list:produtos', productRow))
          ) +
          dateFooterRow +
          block('dx:if:$.opcoes.calcularFlex', dateFlexRow)
      ) +
      grandTotalRow +
      block('dx:if:opcoes.calcularFlex', grandFlexRow) +
      block('dx:unless:dias', noDataRow),
    { border: LINES }
  );

  // ---- Summaries

  const summaryRow = (cells) => tableRow(SUMMARY_GRID, cells);
  const formsTable = table(
    SUMMARY_GRID,
    tableRow(
      SUMMARY_GRID,
      headerCells(['Forma de pagamento', '', 'Vendas', 'Total'], 2),
      '<w:tblHeader/>'
    ) +
      block(
        'dx:list:formas',
        summaryRow([
          [field('FORMA'), { span: 2 }],
          [field('VENDAS'), { pPr: RIGHT }],
          [field('TOTAL'), { pPr: RIGHT }],
        ])
      ),
    { border: LINES }
  );
  const formTermTable = table(
    SUMMARY_GRID,
    tableRow(
      SUMMARY_GRID,
      headerCells(['Forma de pagamento', 'Condição', 'Vendas', 'Total'], 2),
      '<w:tblHeader/>'
    ) +
      block(
        'dx:list:formaCondicao',
        summaryRow([
          [field('FORMA')],
          [field('CONDICAO')],
          [field('VENDAS'), { pPr: RIGHT }],
          [field('TOTAL'), { pPr: RIGHT }],
        ])
      ),
    { border: LINES }
  );

  // ---- Parts

  const body =
    heading('Filtros') +
    table(FILTER_GRID, filterRows, { border: LIGHT_LINES }) +
    heading('Parâmetros') +
    table(FILTER_GRID, optionRows, { border: LIGHT_LINES }) +
    heading('Vendas') +
    salesTable +
    block(
      'dx:if:opcoes.totalizarFormaPagamento',
      heading('Totais por forma de pagamento') + formsTable
    ) +
    block(
      'dx:if:opcoes.totalizarFormaCondicao',
      heading('Totais por forma e condição') + formTermTable
    ) +
    paragraph('') +
    sectionProperties({
      width: 16838,
      height: 11906,
      landscape: true,
      margins: { top: 1418, right: 1134, bottom: 1134, left: 1134, header: 567, footer: 567 },
    });

  const RIGHT_TAB = `<w:tabs><w:tab w:val="right" w:pos="${TEXT_WIDTH}"/></w:tabs>`;
  const header =
    paragraph(
      field('empresa', `${BOLD}<w:sz w:val="24"/><w:szCs w:val="24"/>`) +
        tab() +
        run('Emissão: ') +
        field('emissao'),
      RIGHT_TAB
    ) +
    paragraph(field('titulo', `${BOLD}<w:sz w:val="28"/><w:szCs w:val="28"/>`)) +
    paragraph(
      run('Período: ') +
        field('filtros.periodo.inicio') +
        run(' a ') +
        field('filtros.periodo.fim') +
        run('    Filial: ') +
        field('filtros.filial') +
        run('    Ordem: ') +
        field('opcoes.ordem') +
        tab() +
        run('Página ') +
        complexField('PAGE', '1') +
        run(' de ') +
        complexField('NUMPAGES', '1'),
      `${RIGHT_TAB}<w:pBdr><w:bottom w:val="single" w:sz="6" w:space="4" w:color="auto"/>` +
        '</w:pBdr><w:spacing w:after="120"/>'
    );

  return packageDocx({ body, header, font: 'Calibri', halfPoints: 16 });
}

// ---------------------------------------------------------------------------------------------
// Schema. Keys are full paths from the root of the prepared data; `[]` marks a list.

function schema() {
  const BRL = { type: 'currency', currency: 'BRL' };
  const INT = { type: 'number', decimals: 0 };
  const DEC = { type: 'number', decimals: 2 };
  const DATE = { type: 'date', pattern: 'dd/MM/yyyy' };
  const TEXT = { type: 'text' };
  const YES_NO = { type: 'boolean', trueLabel: 'Sim', falseLabel: 'Não' };
  const sale = 'dias[].vendas[].';
  const item = `${sale}produtos[].`;
  return {
    version: 1,
    locale: 'pt-BR',
    fields: {
      empresa: TEXT,
      titulo: TEXT,
      emissao: DATE,
      'filtros.periodo.inicio': DATE,
      'filtros.periodo.fim': DATE,
      ...Object.fromEntries(
        FILTERS.filter(([, key]) => key).map(([, key]) => [`filtros.${key}`, TEXT])
      ),
      ...Object.fromEntries(
        OPTIONS.flatMap(([, a, , b]) => [
          [`opcoes.${a}`, YES_NO],
          [`opcoes.${b}`, YES_NO],
        ])
      ),
      'opcoes.descontoCondicao': TEXT,
      'opcoes.descontoPercentual': DEC,
      'opcoes.ordem': TEXT,
      'dias[].DTACOMP': DATE,
      [`${sale}NUMERO`]: TEXT,
      [`${sale}NF`]: YES_NO,
      [`${sale}COD_PARCEIRO`]: TEXT,
      [`${sale}PARCEIRO`]: TEXT,
      [`${sale}CIDADE`]: TEXT,
      [`${sale}UF`]: TEXT,
      [`${sale}VENDEDOR`]: TEXT,
      [`${sale}OPERACAO`]: TEXT,
      [`${sale}FORMA`]: TEXT,
      [`${sale}CONDICAO`]: TEXT,
      [`${sale}DESCONTO_PERC`]: DEC,
      [`${sale}TOTAL`]: BRL,
      [`${item}CODIGO`]: TEXT,
      [`${item}DESCRICAO`]: TEXT,
      [`${item}MARCA`]: TEXT,
      [`${item}QTD`]: INT,
      [`${item}UN`]: TEXT,
      [`${item}QTD_AUX`]: DEC,
      [`${item}UN_AUX`]: TEXT,
      [`${item}UNITARIO`]: BRL,
      [`${item}DESCONTO_PERC`]: DEC,
      [`${item}TOTAL`]: BRL,
      'dias[].totals.count': INT,
      'dias[].totals.TOTAL': BRL,
      'dias[].totals.FLEX': BRL,
      'totals.count': INT,
      'totals.TOTAL': BRL,
      'totals.FLEX': BRL,
      'formas[].FORMA': TEXT,
      'formas[].VENDAS': INT,
      'formas[].TOTAL': BRL,
      'formaCondicao[].FORMA': TEXT,
      'formaCondicao[].CONDICAO': TEXT,
      'formaCondicao[].VENDAS': INT,
      'formaCondicao[].TOTAL': BRL,
    },
  };
}

/**
 * Build the sample. `prepare` nests the flat rows with the `attachRows` and `groupRows` of
 * the core template lane.
 */
export const salesReportSample = {
  name: 'sales-report',
  template,
  schema,
  prepare({ attachRows, groupRows }) {
    const { vendas, produtos } = flatRows();
    const sales = attachRows(vendas, produtos, { on: 'VENDA_ID', as: 'produtos' });
    if (!sales.ok) throw new Error(`attachRows: ${sales.code}`);
    const grouped = groupRows(sales.data, {
      groups: [{ by: 'DTACOMP', as: 'dias' }],
      items: 'vendas',
      sum: ['TOTAL', 'FLEX'],
    });
    if (!grouped.ok) throw new Error(`groupRows: ${grouped.code}`);
    return {
      empresa: 'Comercial Exemplo Materiais de Construção Ltda.',
      titulo: 'Relatório de Vendas',
      emissao: '2026-12-04',
      filtros,
      opcoes,
      formas: summarize(vendas, 'FORMA'),
      formaCondicao: summarize(vendas, 'FORMA', 'CONDICAO'),
      ...grouped.data,
    };
  },
};
