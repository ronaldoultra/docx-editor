// The shape parts: one exported control for each `shape.*` slot. Each works alone, in a host's
// toolbar, popover, drawer, or pane, and the Format shape pane is an arrangement of them
// (`PANE_SECTIONS.shape`). The Vue twin is `packages/vue/src/editor/objects/shape-parts.tsx`.

import { ChangeDetectionStrategy, Component, computed, type Signal } from '@angular/core';
import {
  SHAPE_OUTLINE_DASHES,
  SHAPE_OUTLINE_WIDTHS,
  documentThemeHexes,
  shapeDashLabelKey,
  shapeFillEditable,
  shapeFillLabelKey,
  shapeFillSummary,
  shapeOutlineSummary,
} from '@docx-editor.dev/core/editor';
import { injectDocxEditor } from '../context';
import {
  DocxObjectChoiceControlComponent,
  DocxObjectColorControlComponent,
  DocxObjectTextControlComponent,
} from './object-controls.component';
import type { ObjectButtonPartProps, ObjectControlProps } from './object-control';
import { DocxObjectButtonPart, DocxObjectPart } from './object-part';
import { injectSelectedShape, type SelectedShapeSignals } from './selected-object';

/** The inputs of a shape part. @public */
export type ShapePartProps = ObjectControlProps;

/** The inputs of a shape color part: it also takes `icon`. @public */
export type ShapeColorPartProps = ObjectButtonPartProps;

/** The theme colors of the document, for the summaries. */
function injectThemeHexes() {
  const editor = injectDocxEditor();
  return computed(() => documentThemeHexes(editor()?.getDocumentThemeColors()));
}

/** The draft key of a shape field: a group, or one shape in it. */
const shapeDraftKey = (shape: SelectedShapeSignals): string =>
  shape.memberId() ?? shape.drawingNodeId() ?? '';

/**
 * The fill color of the selected shape (`shape.fill`), with No fill.
 *
 * @example
 * ```html
 * <docx-shape-fill variant="compact" />
 * ```
 *
 * @public
 */
@Component({
  selector: 'docx-shape-fill',
  changeDetection: ChangeDetectionStrategy.OnPush,
  imports: [DocxObjectColorControlComponent],
  template: `@if (!hidden()) {
    <div
      docxObjectColorControl
      slotId="shape.fill"
      [variant]="resolvedVariant()"
      [className]="className()"
      [label]="label()"
      [icon]="icon()"
      [summary]="summary()"
      [noneLabel]="translate()('shape.pane.noFill')"
    >
      @if (readOnlyFill(); as note) {
        <p class="docx-chart-pane__note" [attr.data-fill-type]="note.type">{{ note.text }}</p>
      }
    </div>
  }`,
})
export class DocxEditorShapeFillComponent extends DocxObjectButtonPart {
  static readonly docxSlot = 'shape.fill';

  private readonly shape = injectSelectedShape();
  private readonly hexes = injectThemeHexes();
  /** @internal */
  protected readonly summary = computed(() => {
    const fill = this.shape.format()?.fill;
    return fill ? shapeFillSummary(fill, this.hexes(), this.translate()) : '';
  });
  /** A note for a fill the grid cannot show. @internal */
  protected readonly readOnlyFill = computed(() => {
    const fill = this.shape.format()?.fill;
    if (!fill || shapeFillEditable(fill)) return null;
    const translate = this.translate();
    return {
      type: fill.type,
      text: translate('shape.pane.readOnlyFill', { fill: translate(shapeFillLabelKey(fill)) }),
    };
  });
}

/**
 * The transparency of a solid fill, in percent (`shape.fillTransparency`).
 *
 * @public
 */
@Component({
  selector: 'docx-shape-fill-transparency',
  changeDetection: ChangeDetectionStrategy.OnPush,
  imports: [DocxObjectTextControlComponent],
  template: `@if (!hidden()) {
    <div
      docxObjectTextControl
      slotId="shape.fillTransparency"
      numeric
      [variant]="resolvedVariant()"
      [className]="className()"
      [label]="label()"
      [draftKey]="draftKey()"
    ></div>
  }`,
})
export class DocxEditorShapeFillTransparencyComponent extends DocxObjectPart {
  static readonly docxSlot = 'shape.fillTransparency';

  private readonly shape = injectSelectedShape();
  /** @internal */
  protected readonly draftKey = computed(() => shapeDraftKey(this.shape));
}

/**
 * The outline color of the selected shape (`shape.outlineColor`), with No line.
 *
 * @public
 */
@Component({
  selector: 'docx-shape-outline-color',
  changeDetection: ChangeDetectionStrategy.OnPush,
  imports: [DocxObjectColorControlComponent],
  template: `@if (!hidden()) {
    <div
      docxObjectColorControl
      slotId="shape.outlineColor"
      [variant]="resolvedVariant()"
      [className]="className()"
      [label]="label()"
      [icon]="icon()"
      [summary]="summary()"
      [noneLabel]="translate()('shape.pane.noOutline')"
    ></div>
  }`,
})
export class DocxEditorShapeOutlineColorComponent extends DocxObjectButtonPart {
  static readonly docxSlot = 'shape.outlineColor';

  private readonly shape = injectSelectedShape();
  private readonly hexes = injectThemeHexes();
  /** @internal */
  protected readonly summary = computed(() => {
    const format = this.shape.format();
    return format ? shapeOutlineSummary(format.outline, this.hexes(), this.translate()) : '';
  });
}

/**
 * The outline width in points (`shape.outlineWidth`): a list of preset widths, and in a field a
 * number box for any other width.
 *
 * @public
 */
@Component({
  selector: 'docx-shape-outline-width',
  changeDetection: ChangeDetectionStrategy.OnPush,
  imports: [DocxObjectChoiceControlComponent, DocxObjectTextControlComponent],
  template: `@if (!hidden()) {
    @if (compact()) {
      <div
        docxObjectChoiceControl
        slotId="shape.outlineWidth"
        variant="compact"
        [className]="className()"
        [label]="label()"
        [options]="options()"
        [other]="other()"
        [parse]="parse"
      ></div>
    } @else {
      <div class="docx-chart-pane__pair">
        <div
          docxObjectChoiceControl
          slotId="shape.outlineWidth"
          variant="field"
          [className]="className()"
          [label]="translate()('shape.pane.widthPreset')"
          [options]="options()"
          [other]="other()"
          [parse]="parse"
        ></div>
        <div
          docxObjectTextControl
          slotId="shape.outlineWidth"
          variant="field"
          numeric
          [label]="label()"
          [draftKey]="draftKey()"
        ></div>
      </div>
    }
  }`,
})
export class DocxEditorShapeOutlineWidthComponent extends DocxObjectPart {
  static readonly docxSlot = 'shape.outlineWidth';

  private readonly shape = injectSelectedShape();
  /** @internal */
  protected readonly parse: (text: string) => unknown = Number;
  /** @internal */
  protected readonly draftKey = computed(() => shapeDraftKey(this.shape));
  /** @internal */
  protected readonly options: Signal<readonly (readonly [string, string])[]> = computed(() => {
    const translate = this.translate();
    return SHAPE_OUTLINE_WIDTHS.map(
      (value) => [String(value), translate('shape.pane.widthPoints', { value })] as const
    );
  });
  /** @internal */
  protected readonly other = computed(() => {
    const translate = this.translate();
    const widthPt = this.shape.format()?.outline.widthPt;
    return this.compact() && typeof widthPt === 'number'
      ? translate('shape.pane.widthPoints', { value: Math.round(widthPt * 100) / 100 })
      : translate('shape.pane.otherWidth');
  });
}

/**
 * The outline dash (`shape.outlineDash`): solid, dotted, or dashed.
 *
 * @public
 */
@Component({
  selector: 'docx-shape-outline-dash',
  changeDetection: ChangeDetectionStrategy.OnPush,
  imports: [DocxObjectChoiceControlComponent],
  template: `@if (!hidden()) {
    <div
      docxObjectChoiceControl
      slotId="shape.outlineDash"
      [variant]="resolvedVariant()"
      [className]="className()"
      [label]="label()"
      [options]="options()"
      [other]="other()"
    ></div>
  }`,
})
export class DocxEditorShapeOutlineDashComponent extends DocxObjectPart {
  static readonly docxSlot = 'shape.outlineDash';

  private readonly shape = injectSelectedShape();
  /** @internal */
  protected readonly options: Signal<readonly (readonly [string, string])[]> = computed(() => {
    const translate = this.translate();
    return SHAPE_OUTLINE_DASHES.map((dash) => [dash, translate(shapeDashLabelKey(dash))] as const);
  });
  /** @internal */
  protected readonly other = computed(() =>
    this.translate()(
      this.shape.format()?.outline.dash === 'custom'
        ? 'shape.pane.dashes.custom'
        : 'shape.pane.fillTypes.mixed'
    )
  );
}
