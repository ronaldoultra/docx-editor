// The **Problems** pane of `<docx-report-designer>` (`angular-report-designer`: "Problems pane").
//
// It lists the problems of the live validation in document order, each with its severity, a
// translated message, and its path. The title shows the count of `error` problems. Activating a
// problem that has a position selects its control or keyword text in the document.
//
// The list has one tab stop: the arrow keys, Home, and End move it, and Enter or Space activates.

import {
  ChangeDetectionStrategy,
  Component,
  ElementRef,
  computed,
  inject,
  input,
  signal,
  type InputSignal,
  type Signal,
} from '@angular/core';
import type { TemplateDesignerProblem } from '@docx-editor.dev/core/editor';
import type { TFunction, TranslationKey } from '@docx-editor.dev/core/i18n';
import { injectTranslation } from '../i18n';
import type { ReportDesignerState } from './report-designer-state';
import { REPORT_PROBLEMS_PANE_STYLES } from './report-designer-panes.styles';

/** The translation key of the message of each problem code. */
const MESSAGE_KEYS: Readonly<Record<string, TranslationKey>> = {
  'invalid-template': 'report.problems.invalidTemplate',
  'invalid-tag': 'report.problems.invalidTag',
  'invalid-path': 'report.problems.invalidPath',
  'invalid-keyword': 'report.problems.invalidKeyword',
  'invalid-schema': 'report.problems.invalidSchema',
  'too-many-markers': 'report.problems.tooManyMarkers',
  'marker-control-mismatch': 'report.problems.markerControlMismatch',
  'marker-inside-field': 'report.problems.markerInsideField',
  'list-too-deep': 'report.problems.listTooDeep',
  'empty-list-prototype': 'report.problems.emptyListPrototype',
  'extra-list-items': 'report.problems.extraListItems',
  'unsupported-prototype-content': 'report.problems.unsupportedPrototypeContent',
  'unknown-field': 'report.problems.unknownField',
  'unused-field': 'report.problems.unusedField',
};

/**
 * The data path that a problem concerns: its `path`, or the path part of its `dx:` tag, such as
 * `total+tax` of `dx:field:total+tax`. `''` when it has neither.
 */
export function problemPath(problem: TemplateDesignerProblem): string {
  if (problem.path !== undefined) return problem.path;
  const tag = problem.tag ?? '';
  if (!tag.startsWith('dx:')) return '';
  const colon = tag.indexOf(':', 3);
  return colon < 0 ? '' : tag.slice(colon + 1);
}

/** The translated message of one problem. An unknown code gives the generic template message. */
export function problemMessage(t: TFunction, problem: TemplateDesignerProblem): string {
  const key = Object.hasOwn(MESSAGE_KEYS, problem.code)
    ? MESSAGE_KEYS[problem.code]!
    : 'report.problems.invalidTemplate';
  return t(key, { path: problemPath(problem), tag: problem.tag ?? '' });
}

/** One row of the list. */
interface ProblemRow {
  readonly problem: TemplateDesignerProblem;
  readonly message: string;
  /** The translated severity, such as "Error". */
  readonly severity: string;
  /** The path or the tag that the problem concerns, or `''`. */
  readonly detail: string;
  readonly located: boolean;
}

/** @internal */
@Component({
  selector: 'docx-report-problems-pane',
  changeDetection: ChangeDetectionStrategy.OnPush,
  host: { class: 'docx-report-pane', 'data-testid': 'docx-report-problems-pane' },
  styles: REPORT_PROBLEMS_PANE_STYLES,
  template: `
    <h2 class="docx-report-pane__title" [id]="titleId">
      {{ t()('report.panes.problems') }}
      @if (errorCount() > 0) {
        <span class="docx-report-problems__count" data-testid="docx-report-problems-count">{{
          t()('report.problems.errorCount', { count: errorCount() })
        }}</span>
      }
    </h2>
    @if (rows().length === 0) {
      @if (validated()) {
        <p class="docx-report-pane__empty">{{ t()('report.problems.empty') }}</p>
      }
    } @else {
      <ul
        class="docx-report-problems"
        [attr.aria-labelledby]="titleId"
        (keydown)="onKeydown($event)"
      >
        @for (row of rows(); track $index) {
          <li class="docx-report-problems__item">
            <button
              type="button"
              class="docx-report-problems__button"
              [class.docx-report-problems__button--error]="row.problem.severity === 'error'"
              [attr.data-code]="row.problem.code"
              [attr.data-severity]="row.problem.severity"
              [attr.aria-disabled]="row.located ? null : true"
              [attr.title]="row.located ? t()('report.problems.goTo') : null"
              [tabIndex]="$index === tabIndex() ? 0 : -1"
              (focus)="activeIndex.set($index)"
              (click)="activate(row)"
            >
              <span class="docx-report-problems__severity">{{ row.severity }}</span>
              <span class="docx-report-problems__message">{{ row.message }}</span>
              @if (row.detail !== '') {
                <span class="docx-report-problems__path">{{ row.detail }}</span>
              }
            </button>
          </li>
        }
      </ul>
    }
  `,
})
export class DocxReportProblemsPaneComponent {
  /** The designer state that the pane reads and acts on. */
  readonly state: InputSignal<ReportDesignerState> = input.required<ReportDesignerState>();

  /** @internal */
  protected readonly t = injectTranslation().t;
  /** @internal */
  protected readonly titleId = `docx-report-problems-${nextPaneId++}`;
  /** The index of the row that holds the tab stop. @internal */
  protected readonly activeIndex = signal(0);

  private readonly host = inject<ElementRef<HTMLElement>>(ElementRef);

  /** True after the first validation completed. @internal */
  protected readonly validated: Signal<boolean> = computed(
    () => this.state().validation() !== null
  );

  /** The number of `error` problems. @internal */
  protected readonly errorCount: Signal<number> = computed(
    () => this.state().validation()?.errorCount ?? 0
  );

  /** The rows, in the order of the validation. @internal */
  protected readonly rows: Signal<readonly ProblemRow[]> = computed(() => {
    const t = this.t();
    const problems = this.state().validation()?.problems ?? [];
    return problems.map((problem) => ({
      problem,
      message: problemMessage(t, problem),
      severity: t(`report.problems.severity.${problem.severity}`),
      detail: problemPath(problem) || (problem.tag ?? ''),
      located: problem.selection !== null,
    }));
  });

  /** The row index with the tab stop: the active row, or the first row. @internal */
  protected readonly tabIndex: Signal<number> = computed(() => {
    const count = this.rows().length;
    return Math.min(this.activeIndex(), Math.max(0, count - 1));
  });

  /** Select the position of a problem in the document. False when it has none. */
  activate(row: ProblemRow): boolean {
    return this.state().selectProblem(row.problem);
  }

  /** @internal */
  protected onKeydown(event: KeyboardEvent): void {
    const count = this.rows().length;
    if (count === 0) return;
    const current = this.tabIndex();
    let target: number;
    switch (event.key) {
      case 'ArrowDown':
        target = Math.min(count - 1, current + 1);
        break;
      case 'ArrowUp':
        target = Math.max(0, current - 1);
        break;
      case 'Home':
        target = 0;
        break;
      case 'End':
        target = count - 1;
        break;
      default:
        return;
    }
    event.preventDefault();
    this.activeIndex.set(target);
    this.host.nativeElement
      .querySelectorAll<HTMLElement>('.docx-report-problems__button')
      [target]?.focus();
  }
}

let nextPaneId = 0;
