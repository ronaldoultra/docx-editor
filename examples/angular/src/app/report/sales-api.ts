// A mock sales API for the "Sales by date" example. A real back end returns the same flat
// datasets from its database: sales, sale products, and the sums by payment form and payment
// term. The names and the values are fictional, and the same query gives the same data.

/** The fields of one sale. `DTACOMP` is an ISO date. */
export interface SaleRow {
  readonly VENDA_ID: number;
  readonly NUMERO: string;
  readonly DTACOMP: string;
  readonly CLIENTE: string;
  readonly VENDEDOR: string;
  readonly QTD: number;
  readonly TOTAL: number;
  readonly FORMA: string;
  readonly PRAZO: string;
}

/** One product line of a sale. `VENDA_ID` names the sale. */
export interface SaleProductRow {
  readonly VENDA_ID: number;
  readonly CODIGO: string;
  readonly DESCRICAO: string;
  readonly QTD: number;
  readonly UNITARIO: number;
  readonly TOTAL: number;
}

export interface PaymentFormRow {
  readonly FORMA: string;
  readonly QTD: number;
  readonly TOTAL: number;
}

export interface PaymentTermRow {
  readonly PRAZO: string;
  readonly QTD: number;
  readonly TOTAL: number;
}

export interface SalesQuery {
  readonly company: string;
  /** The first day, as an ISO date. */
  readonly start: string;
  /** The last day, as an ISO date. */
  readonly end: string;
  /** Another batch number gives other sales for the same company and period. */
  readonly batch: number;
}

/** The flat datasets. `vendas` and `produtos` are sorted by date, then by sale number. */
export interface SalesResponse {
  readonly company: string;
  readonly title: string;
  readonly period: { readonly start: string; readonly end: string };
  readonly vendas: readonly SaleRow[];
  readonly produtos: readonly SaleProductRow[];
  readonly formas: readonly PaymentFormRow[];
  readonly prazos: readonly PaymentTermRow[];
}

export const SAMPLE_COMPANIES: readonly string[] = [
  'Comercial Exemplo Ltda.',
  'Distribuidora Horizonte Ltda.',
  'Mercadinho Vila Nova Ltda.',
];

/** The longest period that the API accepts, in days. */
export const MAX_PERIOD_DAYS = 92;

const CATALOG = [
  { CODIGO: '1001', DESCRICAO: 'Café torrado 250 g', UNITARIO: 8.66 },
  { CODIGO: '1002', DESCRICAO: 'Açúcar cristal 1 kg', UNITARIO: 4.89 },
  { CODIGO: '1003', DESCRICAO: 'Arroz tipo 1 5 kg', UNITARIO: 27.9 },
  { CODIGO: '1004', DESCRICAO: 'Feijão carioca 1 kg', UNITARIO: 7.45 },
  { CODIGO: '1005', DESCRICAO: 'Óleo de soja 900 ml', UNITARIO: 6.99 },
  { CODIGO: '2001', DESCRICAO: 'Detergente neutro 500 ml', UNITARIO: 2.39 },
  { CODIGO: '2002', DESCRICAO: 'Sabão em pó 1 kg, embalagem econômica', UNITARIO: 14.5 },
  { CODIGO: '3001', DESCRICAO: 'Caixa organizadora 20 L', UNITARIO: 32.18 },
  { CODIGO: '3002', DESCRICAO: 'Jogo de panelas antiaderente 5 peças', UNITARIO: 189.9 },
  { CODIGO: '4001', DESCRICAO: 'Filtro de óleo automotivo', UNITARIO: 38.75 },
] as const;

const CLIENTS = [
  'Mercearia Boa Vista',
  'Ana Paula Ribeiro',
  'Padaria Sol Nascente',
  'João Pedro Martins',
  'Oficina Roda Viva',
  'Restaurante Sabor da Serra',
  'Mariana Costa Almeida',
  'Lanchonete Ponto Certo',
];
const SELLERS = ['Carlos Lima', 'Beatriz Nunes', 'Rafael Souza'];
const FORMS = ['Dinheiro', 'Cartão de crédito', 'Cartão de débito', 'PIX', 'Boleto'];
const TERMS = ['À vista', '30 dias', '30/60 dias'];

const DAY_MS = 86_400_000;
const ISO_DATE = /^\d{4}-\d{2}-\d{2}$/;

/** A small seeded random number generator (mulberry32), so a query always gives the same data. */
function random(seed: number): () => number {
  let state = seed >>> 0;
  return () => {
    state = (state + 0x6d2b79f5) >>> 0;
    let value = Math.imul(state ^ (state >>> 15), 1 | state);
    value = (value + Math.imul(value ^ (value >>> 7), 61 | value)) ^ value;
    return ((value ^ (value >>> 14)) >>> 0) / 4_294_967_296;
  };
}

function hash(text: string): number {
  let value = 2_166_136_261;
  for (let index = 0; index < text.length; index++) {
    value = Math.imul(value ^ text.charCodeAt(index), 16_777_619);
  }
  return value >>> 0;
}

function cents(value: number): number {
  return Math.round(value * 100) / 100;
}

function dayOf(iso: string): number {
  if (!ISO_DATE.test(iso)) return Number.NaN;
  return Date.parse(`${iso}T00:00:00Z`);
}

/** Check a query. Returns the reason that the API refuses it, or `null`. */
export function salesQueryProblem(query: SalesQuery): string | null {
  const start = dayOf(query.start);
  const end = dayOf(query.end);
  if (Number.isNaN(start) || Number.isNaN(end)) return 'Informe as duas datas do período.';
  if (end < start) return 'A data final vem antes da data inicial.';
  if ((end - start) / DAY_MS + 1 > MAX_PERIOD_DAYS) {
    return `O período tem mais de ${MAX_PERIOD_DAYS} dias.`;
  }
  if (!SAMPLE_COMPANIES.includes(query.company)) return 'Empresa desconhecida.';
  return null;
}

/** Sum the sales of each key, in the order of the first sale of each key. */
function sumBy<K extends 'FORMA' | 'PRAZO'>(sales: readonly SaleRow[], key: K) {
  const sums = new Map<string, { QTD: number; TOTAL: number }>();
  for (const sale of sales) {
    const sum = sums.get(sale[key]) ?? { QTD: 0, TOTAL: 0 };
    sum.QTD += 1;
    sum.TOTAL = cents(sum.TOTAL + sale.TOTAL);
    sums.set(sale[key], sum);
  }
  return [...sums].map(
    ([name, sum]) =>
      ({ [key]: name, ...sum }) as Record<K, string> & {
        QTD: number;
        TOTAL: number;
      }
  );
}

function pick<T>(next: () => number, items: readonly T[]): T {
  return items[Math.floor(next() * items.length)]!;
}

/** Pick `count` different items, with a partial Fisher-Yates shuffle. */
function pickSome<T>(next: () => number, items: readonly T[], count: number): T[] {
  const copy = [...items];
  for (let index = 0; index < count; index++) {
    const other = index + Math.floor(next() * (copy.length - index));
    [copy[index], copy[other]] = [copy[other]!, copy[index]!];
  }
  return copy.slice(0, count);
}

/** Build the datasets of one query. Sundays have no sales; other days have 0 to 3. */
function build(query: SalesQuery): SalesResponse {
  const next = random(hash(`${query.company}|${query.batch}`));
  const vendas: SaleRow[] = [];
  const produtos: SaleProductRow[] = [];
  let number = 100 + query.batch * 1000;
  for (let day = dayOf(query.start); day <= dayOf(query.end); day += DAY_MS) {
    if (new Date(day).getUTCDay() === 0) continue;
    const date = new Date(day).toISOString().slice(0, 10);
    const count = Math.floor(next() * 4);
    for (let sale = 0; sale < count; sale++) {
      number += 1;
      const lines = pickSome(next, CATALOG, 1 + Math.floor(next() * 3));
      let quantity = 0;
      let total = 0;
      for (const product of lines) {
        const QTD = 1 + Math.floor(next() * 5);
        const TOTAL = cents(product.UNITARIO * QTD);
        produtos.push({ VENDA_ID: number, ...product, QTD, TOTAL });
        quantity += QTD;
        total = cents(total + TOTAL);
      }
      vendas.push({
        VENDA_ID: number,
        NUMERO: String(number).padStart(6, '0'),
        DTACOMP: date,
        CLIENTE: pick(next, CLIENTS),
        VENDEDOR: pick(next, SELLERS),
        QTD: quantity,
        TOTAL: total,
        FORMA: pick(next, FORMS),
        PRAZO: pick(next, TERMS),
      });
    }
  }
  return {
    company: query.company,
    title: 'Vendas por data',
    period: { start: query.start, end: query.end },
    vendas,
    produtos,
    formas: sumBy(vendas, 'FORMA'),
    prazos: sumBy(vendas, 'PRAZO'),
  };
}

/**
 * Get the sales of a company in a period, as a back end would. The promise rejects when
 * {@link salesQueryProblem} refuses the query.
 */
export async function fetchSales(query: SalesQuery): Promise<SalesResponse> {
  // Wait as a network request does.
  await new Promise((resolve) => setTimeout(resolve, 150));
  const problem = salesQueryProblem(query);
  if (problem) throw new Error(problem);
  return build(query);
}
