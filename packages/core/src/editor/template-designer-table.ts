// The nodes of a list table (`report-template-designer` "Insert a list table", design D2).
//
// A list table is one `w:tbl` that the designer inserts with one `insertFragment`, so the
// insert is one transaction and one undo step. This module only builds the nodes; the facade
// decides the tags, the titles, and the widths. It is DOM-free and has no template rules: a
// tag is a string that it writes as given.
//
// The table has:
// - a header row with `w:tblHeader`, so it repeats on each page, and one label for each column;
// - one row-level rich text `w:sdt`, the row band, that holds the row of field controls;
// - an optional totals row after the band, outside it.
//
// Each field is a content-locked plain text control that shows its name, the same control that
// `insertTemplateMarker` places at a caret. The labels are text node values, so the serializer
// escapes them like any run text. The controls carry no `w:id`: Word does not need one, and two
// ids minted here before the transaction could collide with a peer's.

import { orderedContentControlProperties } from '../store/package/content-control-nodes.ts';
import type { OoxmlElement, OoxmlNode } from '../store/package/ooxml-tree.ts';
import { controlElement } from '../store/store/tree-op-content-control-insert.ts';
import { editedProperties, textRun, wmlElement } from '../store/store/tree-op-content-controls.ts';

/** The tag, title, and empty-state text of one control of a list table. */
export interface ListTableControl {
  /** The `w:tag`, such as `dx:field:NOTA`. */
  readonly tag: string;
  /** The `w:alias`, the title Word shows on the control. */
  readonly title: string;
  /** The text the empty control shows, such as the field name. Ignored for the band. */
  readonly placeholder?: string;
}

/** One column of a list table. */
export interface ListTableColumnNodes {
  /** The header label of the column. */
  readonly label: string;
  /** The field control of the column, in the row band. */
  readonly field: ListTableControl;
  /** The aggregate control of the column in the totals row. Only with a totals row. */
  readonly total?: ListTableControl;
}

/** What `listTableNodes` builds. */
export interface ListTableNodesSpec {
  /** The row band control: the `dx:list` tag and its title. */
  readonly band: ListTableControl;
  /** The columns, in order. At least one. */
  readonly columns: readonly ListTableColumnNodes[];
  /** The width of each grid column, in twips, one for each column. */
  readonly widthsTwips: readonly number[];
  /**
   * The totals row, or null for none. Its label goes in the first column that has no total;
   * when every column has a total, the row has no label.
   */
  readonly totals: { readonly label: string } | null;
  /** The table style id, such as `TableGrid`, or null for no `w:tblStyle`. */
  readonly styleId: string | null;
}

type NextId = () => string;

function paragraph(nextId: NextId, children: readonly OoxmlNode[]): OoxmlElement {
  return wmlElement(nextId, 'p', { kind: 'paragraph', children });
}

/** `w:sdtPr` with a tag, a title, the type element, and optional lock and prompt flags. */
function controlProperties(
  nextId: NextId,
  control: ListTableControl,
  type: 'text' | 'richText',
  field: boolean
): OoxmlElement {
  const properties = editedProperties(
    undefined,
    {
      tag: control.tag,
      alias: control.title,
      ...(field ? { lock: 'contentLocked' as const, showingPlaceholder: true } : {}),
    },
    nextId
  );
  return {
    ...properties,
    children: orderedContentControlProperties([...properties.children, wmlElement(nextId, type)]),
  } as OoxmlElement;
}

/** A paragraph that holds one empty field control, which shows its placeholder. */
function fieldParagraph(nextId: NextId, control: ListTableControl): OoxmlElement {
  const prompt = textRun(nextId, control.placeholder ?? '', undefined);
  const sdt = controlElement(controlProperties(nextId, control, 'text', true), [prompt], nextId);
  return paragraph(nextId, [sdt]);
}

function textParagraph(nextId: NextId, text: string): OoxmlElement {
  return paragraph(nextId, text === '' ? [] : [textRun(nextId, text, undefined)]);
}

function cell(nextId: NextId, widthTwips: number, content: OoxmlElement): OoxmlElement {
  const width = wmlElement(nextId, 'tcW', {
    attributes: [
      ['w', String(widthTwips)],
      ['type', 'dxa'],
    ],
  });
  const properties = wmlElement(nextId, 'tcPr', { children: [width] });
  return wmlElement(nextId, 'tc', { kind: 'tableCell', children: [properties, content] });
}

function row(
  nextId: NextId,
  cells: readonly OoxmlElement[],
  properties?: OoxmlElement
): OoxmlElement {
  return wmlElement(nextId, 'tr', {
    kind: 'tableRow',
    children: properties ? [properties, ...cells] : cells,
  });
}

function tableProperties(nextId: NextId, styleId: string | null): OoxmlElement {
  const style =
    styleId === null ? [] : [wmlElement(nextId, 'tblStyle', { attributes: [['val', styleId]] })];
  // `w:tblW` 0/auto with a full `w:tblGrid`, as Insert > Table writes it: the grid holds the
  // widths.
  const width = wmlElement(nextId, 'tblW', {
    attributes: [
      ['w', '0'],
      ['type', 'auto'],
    ],
  });
  // Word's default look for a new table: the first row gets the style's header format.
  const look = wmlElement(nextId, 'tblLook', {
    attributes: [
      ['val', '04A0'],
      ['firstRow', '1'],
      ['lastRow', '0'],
      ['firstColumn', '1'],
      ['lastColumn', '0'],
      ['noHBand', '0'],
      ['noVBand', '1'],
    ],
  });
  return wmlElement(nextId, 'tblPr', {
    kind: 'tableProperties',
    children: [...style, width, look],
  });
}

/** The index of the column that holds the totals label, or -1 when every column has a total. */
function totalsLabelColumn(columns: readonly ListTableColumnNodes[]): number {
  return columns.findIndex((column) => column.total === undefined);
}

/**
 * The `w:tbl` of a list table. The node ids are local to the table; `insertFragment` gives
 * every node a fresh id when it lands. Throws when the spec has no column or a width is
 * missing, because the facade checks both before it builds.
 */
export function listTableNodes(spec: ListTableNodesSpec): OoxmlElement {
  const { columns, widthsTwips } = spec;
  if (columns.length === 0 || widthsTwips.length !== columns.length) {
    throw new Error('a list table needs one width for each of at least one column');
  }
  let count = 0;
  const nextId: NextId = () => `list-table-${(count += 1)}`;

  const grid = wmlElement(nextId, 'tblGrid', {
    kind: 'tableGrid',
    children: widthsTwips.map((width) =>
      wmlElement(nextId, 'gridCol', { attributes: [['w', String(width)]] })
    ),
  });

  const headerMark = wmlElement(nextId, 'trPr', {
    children: [wmlElement(nextId, 'tblHeader')],
  });
  const header = row(
    nextId,
    columns.map((column, at) =>
      cell(nextId, widthsTwips[at]!, textParagraph(nextId, column.label))
    ),
    headerMark
  );

  const fields = row(
    nextId,
    columns.map((column, at) =>
      cell(nextId, widthsTwips[at]!, fieldParagraph(nextId, column.field))
    )
  );
  const band = controlElement(
    controlProperties(nextId, spec.band, 'richText', false),
    [fields],
    nextId
  );

  const rows: OoxmlElement[] = [header, band];
  if (spec.totals) {
    const labelAt = totalsLabelColumn(columns);
    const label = spec.totals.label;
    rows.push(
      row(
        nextId,
        columns.map((column, at) => {
          const content = column.total
            ? fieldParagraph(nextId, column.total)
            : textParagraph(nextId, at === labelAt ? label : '');
          return cell(nextId, widthsTwips[at]!, content);
        })
      )
    );
  }

  return wmlElement(nextId, 'tbl', {
    kind: 'table',
    children: [tableProperties(nextId, spec.styleId), grid, ...rows],
  });
}
