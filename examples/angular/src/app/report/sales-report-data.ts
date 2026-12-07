// Turn the flat datasets of the sales API into the nested data of the "Sales by date"
// template: products under each sale, then sales under each date. The template computes the
// day totals and the grand totals itself, with `dx:count` and `dx:sum`.

/** The flat datasets: `vendas` sorted by `DTACOMP`, and `produtos` with a `VENDA_ID`. */
export interface FlatSales {
  readonly vendas: unknown;
  readonly produtos: unknown;
}

/**
 * Nest the flat rows for the template. `groupRows` starts a new date when `DTACOMP` changes
 * from the previous sale, so the sales must come sorted by date. The other fields of the
 * response, such as `company`, `period`, `formas`, and `prazos`, stay as they are.
 */
export async function prepareSalesReport(flat: FlatSales): Promise<Record<string, unknown>> {
  // Load the template lane only when a report is prepared.
  const { attachRows, groupRows } = await import('@docx-editor.dev/core/template');
  const sales = attachRows(flat.vendas, flat.produtos, { on: 'VENDA_ID', as: 'produtos' });
  if (!sales.ok) throw new Error(`attachRows: ${sales.code}`);
  const grouped = groupRows(sales.data, {
    groups: [{ by: 'DTACOMP', as: 'dias' }],
    items: 'vendas',
  });
  if (!grouped.ok) throw new Error(`groupRows: ${grouped.code}`);
  const { vendas: _sales, produtos: _products, ...header } = flat;
  return { ...header, ...grouped.data };
}
