// The fill and outline of the text box that `'textbox'` mode inserts.
//
// The style goes to the engine as the public `setShapeFill` and `setShapeOutline` commands, with
// the new drawing id bound. Those commands act on the selected drawing, so the text box is
// selected first through `selectMatch` with its `frame` scope (as a search hit in a text box is),
// and the caret goes back into the box after them. The box starts transparent and without an
// outline: a section with no valid value hides that part. Each value is checked here first: a
// value that is not valid is skipped, so a bad style never refuses the insertion of the text.

import type {
  Editor,
  EditorSelectionRange,
  SetShapeFillCommand,
  SetShapeOutlineCommand,
  ShapeColorValue,
  ShapeOutlineDash,
  ShapeThemeColorName,
} from '@docx-editor.dev/core/contracts/editor';

/**
 * The fill of a text block box. `color` is `RRGGBB`, `#RRGGBB`, or a theme color such as
 * `{ theme: 'accent1', shift: 40 }`. `transparency` runs from 0 (opaque) to 1 (clear).
 * `visible: false` gives the box no fill.
 * @public
 */
export interface DocxTextBlockBoxFill {
  readonly visible?: boolean;
  readonly color?: ShapeColorValue;
  readonly transparency?: number;
}

/**
 * The outline of a text block box. `color` takes the same values as the fill color. `widthPt`
 * runs from 0.25 to 1584 points. `dash` is a preset such as `'dash'` or `'sysDot'`, or `'solid'`.
 * `visible: false` hides the outline.
 * @public
 */
export interface DocxTextBlockBoxOutline {
  readonly visible?: boolean;
  readonly color?: ShapeColorValue;
  readonly widthPt?: number;
  readonly dash?: ShapeOutlineDash;
}

/**
 * The style of the text box that `'textbox'` mode inserts: the same values as the engine
 * `setShapeFill` and `setShapeOutline` commands. Without a `fill`, the box is transparent;
 * without an `outline`, it has no outline. A section that sets a value shows that part, and a
 * field left out there keeps the engine default (a white fill, a 1 pt black outline).
 * `'text'` mode ignores the style.
 * @public
 */
export interface DocxTextBlockBoxStyle {
  readonly fill?: DocxTextBlockBoxFill;
  readonly outline?: DocxTextBlockBoxOutline;
}

const HEX = /^#?[0-9A-Fa-f]{6}$/;
const THEME_NAMES: ReadonlySet<ShapeThemeColorName> = new Set([
  'bg1',
  'tx1',
  'bg2',
  'tx2',
  'accent1',
  'accent2',
  'accent3',
  'accent4',
  'accent5',
  'accent6',
]);
const DASHES: ReadonlySet<ShapeOutlineDash> = new Set([
  'solid',
  'sysDot',
  'sysDash',
  'sysDashDot',
  'sysDashDotDot',
  'dot',
  'dash',
  'lgDash',
  'dashDot',
  'lgDashDot',
  'lgDashDotDot',
]);
const MIN_WIDTH_PT = 0.25;
const MAX_WIDTH_PT = 1584;

function validColor(value: unknown): ShapeColorValue | undefined {
  if (typeof value === 'string') return HEX.test(value) ? value : undefined;
  if (typeof value !== 'object' || value === null) return undefined;
  const { theme, shift } = value as { theme?: unknown; shift?: unknown };
  if (typeof theme !== 'string' || !THEME_NAMES.has(theme as ShapeThemeColorName)) return undefined;
  const name = theme as ShapeThemeColorName;
  if (shift === undefined) return { theme: name };
  return typeof shift === 'number' && Number.isFinite(shift) && shift >= -100 && shift <= 100
    ? { theme: name, shift }
    : undefined;
}

function inRange(value: unknown, min: number, max: number): number | undefined {
  return typeof value === 'number' && Number.isFinite(value) && value >= min && value <= max
    ? value
    : undefined;
}

function validBoolean(value: unknown): boolean | undefined {
  return typeof value === 'boolean' ? value : undefined;
}

function sectionOf<T extends object>(value: unknown): Partial<T> {
  return typeof value === 'object' && value !== null ? (value as Partial<T>) : {};
}

/** The fields of `fill` that are valid, as a `setShapeFill` command, or null for none. */
function fillCommand(fill: DocxTextBlockBoxFill): SetShapeFillCommand | null {
  const visible = validBoolean(fill.visible);
  // A hidden fill takes no color: the engine refuses the pair.
  if (visible === false) return { visible: false };
  const color = validColor(fill.color);
  const transparency = inRange(fill.transparency, 0, 1);
  if (visible === undefined && color === undefined && transparency === undefined) return null;
  return {
    ...(visible !== undefined ? { visible } : {}),
    ...(color !== undefined ? { color } : {}),
    ...(transparency !== undefined ? { transparency } : {}),
  };
}

/** The fields of `outline` that are valid, as a `setShapeOutline` command, or null for none. */
function outlineCommand(outline: DocxTextBlockBoxOutline): SetShapeOutlineCommand | null {
  const visible = validBoolean(outline.visible);
  if (visible === false) return { visible: false };
  const color = validColor(outline.color);
  const widthPt = inRange(outline.widthPt, MIN_WIDTH_PT, MAX_WIDTH_PT);
  const dash =
    typeof outline.dash === 'string' && DASHES.has(outline.dash) ? outline.dash : undefined;
  if (visible === undefined && color === undefined && widthPt === undefined && dash === undefined)
    return null;
  return {
    ...(visible !== undefined ? { visible } : {}),
    ...(color !== undefined ? { color } : {}),
    ...(widthPt !== undefined ? { widthPt } : {}),
    ...(dash !== undefined ? { dash } : {}),
  };
}

/**
 * The style that applies to one box: each field of the block style over the same field of the
 * pane default. With neither, the style is empty: a transparent box without an outline.
 * @internal
 */
export function mergeTextBlockBoxStyle(
  paneDefault: DocxTextBlockBoxStyle | null | undefined,
  blockStyle: DocxTextBlockBoxStyle | null | undefined
): DocxTextBlockBoxStyle {
  const pane = sectionOf<DocxTextBlockBoxStyle>(paneDefault);
  const block = sectionOf<DocxTextBlockBoxStyle>(blockStyle);
  const fill = { ...sectionOf(pane.fill), ...sectionOf(block.fill) };
  const outline = { ...sectionOf(pane.outline), ...sectionOf(block.outline) };
  return { fill, outline };
}

/**
 * The engine commands that a style gives, with each value that is not valid skipped. A section
 * with no valid value hides that part, so the box starts transparent and without an outline.
 */
function styleCommands(
  style: DocxTextBlockBoxStyle
): readonly (
  | ({ type: 'setShapeFill' } & SetShapeFillCommand)
  | ({ type: 'setShapeOutline' } & SetShapeOutlineCommand)
)[] {
  const fill = fillCommand(sectionOf<DocxTextBlockBoxFill>(style.fill));
  const outline = outlineCommand(sectionOf<DocxTextBlockBoxOutline>(style.outline));
  return [
    { type: 'setShapeFill', ...(fill ?? { visible: false }) },
    { type: 'setShapeOutline', ...(outline ?? { visible: false }) },
  ];
}

/**
 * Apply `style` to the text box that the caret is in, then put the caret back where it was.
 * Each command is one undo step. A command that the engine refuses is skipped; the text box and
 * its text stay. Returns the number of commands that applied.
 * @internal
 */
export function applyTextBlockBoxStyle(editor: Editor, style: DocxTextBlockBoxStyle): number {
  const commands = styleCommands(style);
  const scope = editor.getActiveScope();
  const caret: EditorSelectionRange | null = editor.getSelectionRange();
  if (scope.kind !== 'frame' || !caret) return 0;
  const { drawingNodeId } = scope;
  // A frame-scoped range selects the drawing that hosts the box.
  const selected = editor.selectMatch({
    blockId: caret.head.blockId,
    start: 0,
    length: 0,
    scope,
  });
  if (!selected.ok) return 0;
  let applied = 0;
  for (const command of commands) {
    if (editor.exec({ ...command, drawingNodeId }).ok) applied += 1;
  }
  // A selection inside the box opens the box again.
  editor.exec({ type: 'setSelection', range: caret });
  return applied;
}
