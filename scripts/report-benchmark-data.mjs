// Fictional sales data for the report benchmarks (`benchmark-report-template.mjs` and
// `benchmark-template-validation.mjs`). Every name is fictional.

const CUSTOMERS = [
  'Mercearia Boa Vista',
  'Ana Paula Ribeiro',
  'Padaria Sol Nascente',
  'João Pedro Martins',
  'Oficina Roda Viva',
  'Farmácia Vida Plena',
  'Marcos Antônio Souza',
  'Restaurante Sabor da Serra',
];
const SELLERS = ['Carlos Lima', 'Beatriz Nunes', 'Rafael Costa'];
const PAYMENT_FORMS = ['Dinheiro', 'Cartão de crédito', 'PIX'];
const PAYMENT_TERMS = ['À vista', '30 dias', '60 dias'];
const ITEMS = [
  ['1001', 'Café torrado 250 g', 8.66],
  ['1002', 'Açúcar cristal 1 kg', 4.89],
  ['1003', 'Arroz tipo 1 5 kg', 27.9],
  ['1004', 'Feijão carioca 1 kg', 7.45],
  ['1005', 'Óleo de soja 900 ml', 6.99],
  ['1006', 'Leite integral 1 l', 4.29],
  ['1007', 'Detergente líquido 500 ml com fragrância de limão e glicerina', 2.35],
];

const round2 = (value) => Math.round(value * 100) / 100;

/**
 * Flat datasets, as an API returns them: sales sorted by date, products, and summaries.
 * `sales` sales with `products` products each, spread over `days` dates.
 */
export function flatSalesData({ sales: SALES, products: PRODUCTS_PER_SALE, days: DAYS }) {
  const vendas = [];
  const produtos = [];
  const forms = new Map();
  const terms = new Map();
  for (let index = 0; index < SALES; index += 1) {
    const id = 100_001 + index;
    const day = Math.floor((index * DAYS) / SALES) + 1;
    let quantity = 0;
    let total = 0;
    for (let line = 0; line < PRODUCTS_PER_SALE; line += 1) {
      const [code, description, price] = ITEMS[(index + line * 3) % ITEMS.length];
      const qty = ((index + line) % 4) + 1;
      const lineTotal = round2(qty * price);
      quantity += qty;
      total += lineTotal;
      produtos.push({
        VENDA_ID: id,
        CODIGO: code,
        DESCRICAO: description,
        QTD: qty,
        UNITARIO: price,
        TOTAL: lineTotal,
      });
    }
    total = round2(total);
    const form = PAYMENT_FORMS[index % PAYMENT_FORMS.length];
    const term = PAYMENT_TERMS[(index >> 1) % PAYMENT_TERMS.length];
    vendas.push({
      VENDA_ID: id,
      NUMERO: String(id).padStart(6, '0'),
      DTACOMP: `2026-11-${String(Math.min(day, 30)).padStart(2, '0')}`,
      CLIENTE: CUSTOMERS[index % CUSTOMERS.length],
      VENDEDOR: SELLERS[index % SELLERS.length],
      QTD: quantity,
      TOTAL: total,
      FORMA: form,
      PRAZO: term,
    });
    for (const [map, key] of [
      [forms, form],
      [terms, term],
    ]) {
      const entry = map.get(key) ?? { QTD: 0, TOTAL: 0 };
      entry.QTD += 1;
      entry.TOTAL = round2(entry.TOTAL + total);
      map.set(key, entry);
    }
  }
  return {
    company: 'Comercial Exemplo Ltda.',
    title: 'Vendas por data',
    period: { start: '2026-11-01', end: '2026-11-30' },
    vendas,
    produtos,
    formas: [...forms].map(([FORMA, entry]) => ({ FORMA, ...entry })),
    prazos: [...terms].map(([PRAZO, entry]) => ({ PRAZO, ...entry })),
  };
}

function unwrap(result, phase) {
  if (!result.ok) throw new Error(`${phase} refused: ${result.code} ${result.detail ?? ''}`);
  return result;
}

/**
 * The fill data of `template-sales-by-date.docx`: the flat sales attached to their products and
 * grouped by date with `attachRows` and `groupRows` of the template lane `lib`.
 */
export function prepareSalesData(lib, flat) {
  const attached = unwrap(
    lib.attachRows(flat.vendas, flat.produtos, { on: 'VENDA_ID', as: 'produtos' }),
    'attachRows'
  ).data;
  const grouped = unwrap(
    // The template computes the day totals and the grand total with `dx:sum`.
    lib.groupRows(attached, { groups: [{ by: 'DTACOMP', as: 'dias' }], items: 'vendas' }),
    'groupRows'
  ).data;
  const { vendas: _sales, produtos: _products, ...header } = flat;
  return { ...header, ...grouped };
}
