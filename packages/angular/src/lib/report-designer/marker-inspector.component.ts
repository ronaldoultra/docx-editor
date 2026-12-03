// The marker inspector of `<docx-report-designer>` (`angular-report-designer`: "Marker
// inspector").
//
// It shows the marker at the caret: its kind, its written path, and the schema format of its
// path. A kind or path change retags the marker in one undo step. A format change goes through
// the template lane's schema reader first: a format that the reader refuses, such as a bad date
// pattern, shows the schema error and leaves the schema as it was.

import {
  ChangeDetectionStrategy,
  Component,
  computed,
  input,
  linkedSignal,
  type InputSignal,
  type Signal,
} from '@angular/core';
import type { TemplateMarkerChange, TemplateOutlineEntry } from '@docx-editor.dev/core/editor';
import type { TranslationKey } from '@docx-editor.dev/core/i18n';
import type { TemplateSchemaProblem } from '@docx-editor.dev/core/template';
import { injectTranslation } from '../i18n';
import {
  VALUE_KINDS,
  catalogKeyOfEntry,
  type DocxReportFieldDefinition,
  type ReportDesignerState,
} from './report-designer-state';
import { REPORT_INSPECTOR_STYLES } from './report-designer-panes.styles';
import { refusalMessage } from './report-designer-refusals';

/** A kind of the outline. */
type EntryKind = TemplateOutlineEntry['kind'];

/** The marker kinds that a control can take, by its level. */
const INLINE_KINDS: readonly EntryKind[] = ['field', 'if', 'unless', 'image'];
const BAND_KINDS: readonly EntryKind[] = ['list', 'if', 'unless'];

/** The schema field types, in the order the type list shows them. */
const FIELD_TYPES = ['text', 'number', 'currency', 'date', 'boolean', 'image'] as const;

/** The currency code that a new currency format starts with. */
const DEFAULT_CURRENCY = 'USD';

/** The format options that the inspector edits as text. */
type FormatOption = 'decimals' | 'currency' | 'pattern' | 'trueLabel' | 'falseLabel';

/** The translation key of a schema reader detail, such as `bad-pattern:unknown-token`. */
function schemaErrorKey(problem: TemplateSchemaProblem): TranslationKey {
  const detail = problem.detail;
  if (detail.startsWith('bad-pattern')) return 'report.inspector.errors.badPattern';
  if (detail === 'bad-currency') return 'report.inspector.errors.badCurrency';
  if (detail === 'bad-decimals') return 'report.inspector.errors.badDecimals';
  if (detail === 'bad-label') return 'report.inspector.errors.badLabel';
  return 'report.inspector.errors.invalid';
}

/** An own string or number option of a definition, as the text an input shows. */
function optionText(definition: DocxReportFieldDefinition | null, option: string): string {
  if (!definition || !Object.hasOwn(definition, option)) return '';
  const value = definition[option];
  return typeof value === 'string' || typeof value === 'number' ? String(value) : '';
}

/** @internal */
@Component({
  selector: 'docx-report-marker-inspector',
  changeDetection: ChangeDetectionStrategy.OnPush,
  host: { class: 'docx-report-pane', 'data-testid': 'docx-report-marker-inspector' },
  styles: REPORT_INSPECTOR_STYLES,
  template: `
    <h2 class="docx-report-pane__title">{{ t()('report.panes.inspector') }}</h2>
    @if (entry(); as entry) {
      <div class="docx-report-form">
        <label class="docx-report-form__row">
          <span>{{ t()('report.inspector.kind') }}</span>
          @if (entry.form === 'control') {
            <select data-testid="docx-report-inspector-kind" (change)="onKindChange($event, entry)">
              @for (kind of kinds(); track kind) {
                <option
                  [value]="kind"
                  [selected]="kind === entry.kind"
                  [disabled]="kind === 'invalid'"
                >
                  {{ kindLabel(kind) }}
                </option>
              }
            </select>
          } @else {
            <span data-testid="docx-report-inspector-kind">{{ t()('report.kinds.keyword') }}</span>
          }
        </label>
        <label class="docx-report-form__row">
          <span>{{ t()('report.inspector.path') }}</span>
          <input
            data-testid="docx-report-inspector-path"
            [value]="entry.path"
            (change)="onPathChange($event, entry)"
          />
        </label>
      </div>
      <h3 class="docx-report-pane__subtitle">{{ t()('report.inspector.format') }}</h3>
      @if (schemaKey(); as key) {
        <p class="docx-report-pane__note">{{ t()('report.inspector.schemaKey', { key }) }}</p>
        <div class="docx-report-form">
          <label class="docx-report-form__row">
            <span>{{ t()('report.inspector.type') }}</span>
            <select data-testid="docx-report-inspector-type" (change)="onTypeChange($event)">
              <option value="" [selected]="formatType() === ''">
                {{ t()('report.inspector.types.inferred') }}
              </option>
              @for (type of fieldTypes; track type) {
                <option [value]="type" [selected]="type === formatType()">
                  {{ typeLabel(type) }}
                </option>
              }
            </select>
          </label>
          @for (option of options(); track option) {
            <label class="docx-report-form__row">
              <span>{{ optionLabel(option) }}</span>
              <input
                [attr.data-testid]="'docx-report-inspector-' + option"
                [attr.inputmode]="option === 'decimals' ? 'numeric' : null"
                [value]="optionValue(option)"
                (change)="onOptionChange($event, option)"
              />
            </label>
          }
        </div>
      } @else {
        <p class="docx-report-pane__empty">{{ t()('report.inspector.noFormat') }}</p>
      }
    } @else {
      <p class="docx-report-pane__empty">{{ t()('report.inspector.noMarker') }}</p>
    }
    <p
      class="docx-report-pane__status"
      data-testid="docx-report-inspector-status"
      role="status"
      aria-live="polite"
    >
      {{ status() }}
    </p>
  `,
})
export class DocxReportMarkerInspectorComponent {
  /** The designer state that the inspector reads and acts on. */
  readonly state: InputSignal<ReportDesignerState> = input.required<ReportDesignerState>();

  /** @internal */
  protected readonly t = injectTranslation().t;
  /** @internal */
  protected readonly fieldTypes = FIELD_TYPES;

  /** The marker at the caret. @internal */
  protected readonly entry: Signal<TemplateOutlineEntry | null> = computed(() =>
    this.state().markerAtCaret()
  );

  /** The schema key of the marker's path, or null for a kind with no format. @internal */
  protected readonly schemaKey: Signal<string | null> = computed(() => {
    const entry = this.entry();
    return entry && VALUE_KINDS.has(entry.kind) ? catalogKeyOfEntry(entry) : null;
  });

  /** The last refusal or schema error. A new marker at the caret clears it. @internal */
  protected readonly status = linkedSignal<string | null, string>({
    source: () => this.entry()?.nodeId ?? null,
    computation: () => '',
  });

  /** The kinds the kind list offers: the ones the control's level allows, and its own. @internal */
  protected readonly kinds: Signal<readonly EntryKind[]> = computed(() => {
    const entry = this.entry();
    if (!entry) return [];
    const allowed = entry.level === 'inline' ? INLINE_KINDS : BAND_KINDS;
    return allowed.includes(entry.kind) ? allowed : [entry.kind, ...allowed];
  });

  /** The schema definition of the marker's path, or null when it has none. @internal */
  protected readonly definition: Signal<DocxReportFieldDefinition | null> = computed(() => {
    const key = this.schemaKey();
    const fields = this.state().schema().fields;
    return key !== null && Object.hasOwn(fields, key) ? fields[key]! : null;
  });

  /** The format type, or `''` when the type comes from the data. @internal */
  protected readonly formatType: Signal<string> = computed(() => {
    const type = this.definition()?.['type'];
    return typeof type === 'string' ? type : '';
  });

  /** The options of the format type, in the order the form shows them. @internal */
  protected readonly options: Signal<readonly FormatOption[]> = computed(() => {
    switch (this.formatType()) {
      case 'number':
        return ['decimals'];
      case 'currency':
        return ['currency', 'decimals'];
      case 'date':
        return ['pattern'];
      case 'boolean':
        return ['trueLabel', 'falseLabel'];
      default:
        return [];
    }
  });

  /** Change the kind of the marker at the caret. */
  setKind(entry: TemplateOutlineEntry, kind: string): boolean {
    return this.retag(entry, { kind: kind as TemplateMarkerChange['kind'] });
  }

  /** Change the written path of the marker at the caret. */
  setPath(entry: TemplateOutlineEntry, path: string): boolean {
    return this.retag(entry, { path: path.trim() });
  }

  /**
   * Set the format type of the marker's path, or `''` to drop the format so that the type comes
   * from the data. Options that the new type shares with the old one stay.
   */
  setType(type: string): boolean {
    if (type === '') return this.applyFormat(null);
    const current = this.definition();
    const next: Record<string, unknown> = { type };
    if ((type === 'number' || type === 'currency') && optionText(current, 'decimals') !== '') {
      next['decimals'] = current!['decimals'];
    }
    if (type === 'currency') {
      next['currency'] = optionText(current, 'currency') || DEFAULT_CURRENCY;
    }
    return this.applyFormat(next);
  }

  /**
   * Set one option of the format. An empty value drops the option. The schema changes only when
   * the template lane reads the new format with no problem.
   */
  setOption(option: FormatOption, text: string): boolean {
    const next: Record<string, unknown> = { ...this.definition() };
    const value = option === 'trueLabel' || option === 'falseLabel' ? text : text.trim();
    if (value === '') delete next[option];
    else next[option] = option === 'decimals' ? Number(value) : value;
    return this.applyFormat(next);
  }

  /** @internal */
  protected kindLabel(kind: EntryKind): string {
    return this.t()(`report.kinds.${kind}`);
  }

  /** @internal */
  protected typeLabel(type: (typeof FIELD_TYPES)[number]): string {
    return this.t()(`report.inspector.types.${type}`);
  }

  /** @internal */
  protected optionLabel(option: FormatOption): string {
    return this.t()(`report.inspector.${option}`);
  }

  /** @internal */
  protected optionValue(option: FormatOption): string {
    return optionText(this.definition(), option);
  }

  /** @internal */
  protected onKindChange(event: Event, entry: TemplateOutlineEntry): void {
    const select = event.target as HTMLSelectElement;
    // A refused kind puts the list back on the marker's kind.
    if (!this.setKind(entry, select.value)) select.value = entry.kind;
  }

  /** @internal */
  protected onPathChange(event: Event, entry: TemplateOutlineEntry): void {
    this.setPath(entry, (event.target as HTMLInputElement).value);
  }

  /** @internal */
  protected onTypeChange(event: Event): void {
    const select = event.target as HTMLSelectElement;
    if (!this.setType(select.value)) select.value = this.formatType();
  }

  /** @internal */
  protected onOptionChange(event: Event, option: FormatOption): void {
    // A refused value stays in the input, so that the person can correct it.
    this.setOption(option, (event.target as HTMLInputElement).value);
  }

  private retag(entry: TemplateOutlineEntry, change: TemplateMarkerChange): boolean {
    const result = this.state().retagMarker(entry, change);
    this.status.set(refusalMessage(this.t(), result));
    return result.ok;
  }

  private applyFormat(definition: Record<string, unknown> | null): boolean {
    const key = this.schemaKey();
    if (key === null) return false;
    const problems = this.state().setFieldFormat(key, definition);
    const problem = problems[0] ?? null;
    const t = this.t();
    this.status.set(
      problem ? t('report.inspector.schemaError', { reason: t(schemaErrorKey(problem)) }) : ''
    );
    return problem === null;
  }
}
