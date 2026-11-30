// The default parts of the toolbar arrangement. A slot without an entry here renders as a
// `docxToolbarButton` with the slot's registry icon.

import type { Type } from '@angular/core';
import type { ChromeSlotId } from '@docx-editor.dev/core/editor';
import {
  DocxToolbarFontColorComponent,
  DocxToolbarHighlightComponent,
} from './toolbar-colors.component';
import {
  DocxToolbarImageInsertComponent,
  DocxToolbarImagePropertiesComponent,
} from '../images/toolbar-image-buttons.component';
import { DocxToolbarImageAltTextComponent } from '../images/toolbar-image-alt-text.component';
import { DocxToolbarImageWrapComponent } from '../images/toolbar-image-wrap.component';
import { DocxToolbarContentControlInspectorComponent } from '../content-control/toolbar-content-control-inspector.component';
import { OBJECT_SLOT_PARTS } from '../objects/pane-sections.component';
import { DocxToolbarChartInsertComponent } from '../objects/toolbar-chart-insert.component';
import { DocxToolbarBrandComponent } from '../brand/brand-picker.component';
import { DocxToolbarEditingModeComponent } from './toolbar-editing-mode.component';
import { DocxToolbarReviewersComponent } from './toolbar-reviewers.component';
import { DocxToolbarTableInsertComponent } from './toolbar-table-insert.component';
import {
  DocxToolbarAlignmentComponent,
  DocxToolbarLineSpacingComponent,
} from './toolbar-paragraph.component';
import {
  DocxToolbarFontFamilyComponent,
  DocxToolbarParagraphStyleComponent,
} from './toolbar-pickers.component';
import {
  DocxToolbarFontSizeComponent,
  DocxToolbarZoomComponent,
} from './toolbar-steppers.component';

/** A key of the default arrangement: a slot, or the one alignment dropdown. @internal */
export type ToolbarArrangementKey = ChromeSlotId | 'alignment';

/** The parts that are more than a command button: pickers, steppers, and dropdowns. */
export const SHAPED_PARTS: Partial<Record<ToolbarArrangementKey, Type<unknown>>> = {
  'zoom.level': DocxToolbarZoomComponent,
  'styles.style': DocxToolbarParagraphStyleComponent,
  'font.family': DocxToolbarFontFamilyComponent,
  'font.size': DocxToolbarFontSizeComponent,
  'review.editingMode': DocxToolbarEditingModeComponent,
  'review.authors': DocxToolbarReviewersComponent,
  'text.color': DocxToolbarFontColorComponent,
  'text.highlight': DocxToolbarHighlightComponent,
  'list.lineSpacing': DocxToolbarLineSpacingComponent,
  alignment: DocxToolbarAlignmentComponent,
  'table.insert': DocxToolbarTableInsertComponent,
  'image.insert': DocxToolbarImageInsertComponent,
  'image.properties': DocxToolbarImagePropertiesComponent,
  'image.wrap': DocxToolbarImageWrapComponent,
  'image.altText': DocxToolbarImageAltTextComponent,
  'insert.chart': DocxToolbarChartInsertComponent,
  'contentControl.inspector': DocxToolbarContentControlInspectorComponent,
  'design.brand': DocxToolbarBrandComponent,
  // The contextual shape and chart groups: the object parts in their compact form.
  ...OBJECT_SLOT_PARTS,
};

/**
 * The slots whose state is a value, not on or off. In the "⋯" panel, they render as a labeled
 * control row and not as a command row.
 */
export const VALUE_SLOTS: ReadonlySet<ToolbarArrangementKey> = new Set<ToolbarArrangementKey>([
  'alignment',
  'zoom.level',
  'styles.style',
  'font.family',
  'font.size',
  'text.color',
  'text.highlight',
  'text.link',
  'list.lineSpacing',
  'review.editingMode',
  'review.authors',
  'file.save',
  'table.borderTarget',
  'table.borderColor',
  'table.borderStyle',
  'table.borderWidth',
  'table.cellFill',
  'table.splitCell',
  'image.insert',
  'image.wrap',
  'insert.chart',
  'image.altText',
  'design.brand',
  ...(Object.keys(OBJECT_SLOT_PARTS) as ChromeSlotId[]),
]);

/**
 * Shaped parts that render as a "⋯" panel row themselves. Their popups stay inside the part.
 */
export const PANEL_ROW_SLOTS: ReadonlySet<ToolbarArrangementKey> = new Set<ToolbarArrangementKey>([
  'image.insert',
  'image.properties',
  'image.wrap',
  'image.altText',
  'insert.chart',
  'contentControl.inspector',
]);

/** The part of a default entry, or `null` for a command button. */
export function defaultPart(slot: ToolbarArrangementKey): Type<unknown> | null {
  return SHAPED_PARTS[slot] ?? null;
}
