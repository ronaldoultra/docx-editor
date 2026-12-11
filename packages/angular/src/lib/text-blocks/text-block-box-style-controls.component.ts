// The text box style controls of `<docx-editor-text-blocks>`: a fill switch with a color, and an
// outline switch with a color and a width. They edit the default style of the pane, which the
// `boxStyle` of a block is over. A switch that is off removes its section, so that part of the
// box stays transparent or without an outline. The color inputs give `#rrggbb`, which the
// engine takes as it is; the width input is clamped to the range of `setShapeOutline`.

import {
  ChangeDetectionStrategy,
  Component,
  computed,
  inject,
  input,
  output,
  type Signal,
} from '@angular/core';
import type { DocxBrand } from '@docx-editor.dev/core/contracts/editor';
import { DocxBrandState } from '../brand/brand-state';
import type { DocxEditorTranslate } from '../root.directive';
import type { DocxTextBlockBoxStyle } from './text-block-box-style';

const DEFAULT_FILL = '#ffffff';
const DEFAULT_OUTLINE = '#000000';
const DEFAULT_WIDTH_PT = 1;
const MIN_WIDTH_PT = 0.25;
const MAX_WIDTH_PT = 1584;
const HEX = /^#?[0-9A-Fa-f]{6}$/;

/** The `#rrggbb` form of a style color, or `fallback` for a theme color or no color. */
function inputColor(color: unknown, fallback: string): string {
  if (typeof color !== 'string' || !HEX.test(color)) return fallback;
  return `#${color.replace('#', '').toLowerCase()}`;
}

let nextListId = 0;

/**
 * The color suggestions of the color inputs: the colors of the active brand first, then the
 * default fill and outline colors, as `#rrggbb` without repeats.
 */
export function boxStyleColorSuggestions(brand: DocxBrand | null): readonly string[] {
  const colors = brand?.colors;
  const brandColors = colors
    ? [colors.primary, colors.secondary, ...(colors.accents ?? []), colors.text, colors.hyperlink]
    : [];
  const all = [...brandColors, DEFAULT_FILL, DEFAULT_OUTLINE]
    .filter((color): color is string => typeof color === 'string' && HEX.test(color))
    .map((color) => inputColor(color, DEFAULT_FILL));
  return [...new Set(all)];
}

/** True when a section is set and not hidden. */
function shown(section: { readonly visible?: boolean } | undefined): boolean {
  return section !== undefined && section.visible !== false;
}

/** `style` with `key` set to `section`, or without `key` for no section. */
function withSection<K extends keyof DocxTextBlockBoxStyle>(
  style: DocxTextBlockBoxStyle | undefined,
  key: K,
  section: DocxTextBlockBoxStyle[K] | null
): DocxTextBlockBoxStyle {
  const next: { -readonly [P in keyof DocxTextBlockBoxStyle]?: DocxTextBlockBoxStyle[P] } = {
    ...style,
  };
  if (section) next[key] = section;
  else delete next[key];
  return next;
}

/** The values that the controls show. */
interface BoxStyleControlState {
  readonly fill: boolean;
  readonly fillColor: string;
  readonly outline: boolean;
  readonly outlineColor: string;
  readonly widthPt: number;
}

/**
 * The fill and outline controls of the text-blocks pane.
 * @internal
 */
@Component({
  selector: 'docx-editor-text-block-box-style-controls',
  changeDetection: ChangeDetectionStrategy.OnPush,
  styles: `
    :host {
      display: grid;
      grid-template-columns: auto minmax(0, 1fr) auto auto;
      box-sizing: border-box;
      min-inline-size: 0;
      max-inline-size: 100%;
      align-items: center;
      gap: 4px 6px;
      padding: 6px;
      border: 1px solid var(--doc-border);
      border-radius: 6px;
      background: var(--doc-bg-input);
      font-size: 12px;
      color: var(--doc-text-muted);
    }

    .docx-text-blocks__style-title {
      grid-column: 1 / -1;
      margin: 0;
      font-weight: 600;
      color: var(--doc-text);
    }

    .docx-text-blocks__style-switch {
      display: contents;
      cursor: pointer;
    }

    .docx-text-blocks__style-switch input {
      margin: 0;
    }

    .docx-text-blocks__style-switch span {
      min-inline-size: 0;
      overflow: hidden;
      text-overflow: ellipsis;
      white-space: nowrap;
    }

    .docx-text-blocks__style-color {
      box-sizing: border-box;
      inline-size: 28px;
      block-size: 22px;
      padding: 0;
      border: 1px solid var(--doc-border);
      border-radius: 4px;
      background: transparent;
      cursor: pointer;
    }

    .docx-text-blocks__style-width {
      box-sizing: border-box;
      inline-size: 56px;
      padding: 2px 4px;
      border: 1px solid var(--doc-border);
      border-radius: 4px;
      background: var(--doc-bg);
      color: var(--doc-text);
      font: inherit;
    }

    input:disabled {
      cursor: not-allowed;
      opacity: 0.5;
    }

    input:focus-visible {
      outline: 2px solid var(--doc-primary);
    }
  `,
  template: `
    <p
      class="docx-text-blocks__style-title"
      [textContent]="label()('textBlocks.boxStyle.label')"
    ></p>
    <label class="docx-text-blocks__style-switch">
      <input
        type="checkbox"
        data-docx-text-blocks-style="fill"
        [checked]="state().fill"
        (change)="setFill($any($event.target).checked, state().fillColor)"
      />
      <span [textContent]="label()('textBlocks.boxStyle.fill')"></span>
    </label>
    <input
      type="color"
      class="docx-text-blocks__style-color"
      data-docx-text-blocks-style="fillColor"
      [attr.aria-label]="label()('textBlocks.boxStyle.fillColor')"
      [attr.list]="listId"
      [value]="state().fillColor"
      [disabled]="!state().fill"
      (input)="setFill(true, $any($event.target).value)"
    />
    <span></span>
    <label class="docx-text-blocks__style-switch">
      <input
        type="checkbox"
        data-docx-text-blocks-style="outline"
        [checked]="state().outline"
        (change)="setOutline($any($event.target).checked, state().outlineColor, state().widthPt)"
      />
      <span [textContent]="label()('textBlocks.boxStyle.outline')"></span>
    </label>
    <input
      type="color"
      class="docx-text-blocks__style-color"
      data-docx-text-blocks-style="outlineColor"
      [attr.aria-label]="label()('textBlocks.boxStyle.outlineColor')"
      [attr.list]="listId"
      [value]="state().outlineColor"
      [disabled]="!state().outline"
      (input)="setOutline(true, $any($event.target).value, state().widthPt)"
    />
    <input
      type="number"
      class="docx-text-blocks__style-width"
      data-docx-text-blocks-style="outlineWidth"
      min="0.25"
      max="1584"
      step="0.25"
      [attr.aria-label]="label()('textBlocks.boxStyle.outlineWidth')"
      [value]="state().widthPt"
      [disabled]="!state().outline"
      (change)="setOutline(true, state().outlineColor, $any($event.target).valueAsNumber)"
    />
    <datalist [id]="listId" data-docx-text-blocks-style="colors">
      @for (color of colors(); track color) {
        <option [value]="color"></option>
      }
    </datalist>
  `,
})
export class DocxTextBlockBoxStyleControlsComponent {
  /** The pane default style that the controls edit. */
  readonly value = input<DocxTextBlockBoxStyle | undefined>(undefined);
  /** The pane translator. */
  readonly label = input.required<DocxEditorTranslate>();
  /** Emits the new pane default style after each change. */
  readonly valueChange = output<DocxTextBlockBoxStyle>();

  private readonly brand = inject(DocxBrandState, { optional: true });

  /** @internal */
  protected readonly listId = `docx-text-blocks-colors-${nextListId++}`;
  /** The color suggestions, with the brand colors first. @internal */
  protected readonly colors: Signal<readonly string[]> = computed(() =>
    boxStyleColorSuggestions(this.brand?.activeBrand() ?? null)
  );

  /** @internal */
  protected readonly state: Signal<BoxStyleControlState> = computed(() => {
    const style = this.value();
    return {
      fill: shown(style?.fill),
      fillColor: inputColor(style?.fill?.color, DEFAULT_FILL),
      outline: shown(style?.outline),
      outlineColor: inputColor(style?.outline?.color, DEFAULT_OUTLINE),
      widthPt: style?.outline?.widthPt ?? DEFAULT_WIDTH_PT,
    };
  });

  /** @internal */
  protected setFill(on: boolean, color: string): void {
    const style = this.value();
    const fill = on ? { ...style?.fill, visible: true, color } : null;
    this.valueChange.emit(withSection(style, 'fill', fill));
  }

  /** @internal */
  protected setOutline(on: boolean, color: string, widthPt: number): void {
    const style = this.value();
    const width = Number.isFinite(widthPt)
      ? Math.min(MAX_WIDTH_PT, Math.max(MIN_WIDTH_PT, widthPt))
      : DEFAULT_WIDTH_PT;
    const outline = on ? { ...style?.outline, visible: true, color, widthPt: width } : null;
    this.valueChange.emit(withSection(style, 'outline', outline));
  }
}
