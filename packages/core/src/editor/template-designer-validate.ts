// Live validation of the template designer (`report-template-designer` §3.6, design D5).
//
// The designer validates the open document on the main thread: validation walks the markers
// and does not fill. A request waits until the document has not changed for the delay (500 ms
// by default), then validates the current package of the store. A newer request drops the
// older one, so a result never describes a revision that the person has already left. Each
// problem maps to a selection through the node id of its control or keyword paragraph, read
// from the same package that validation read.

import type { SemanticSelection } from '../layout/semantic-interaction.ts';
import { findNode } from '../store/package/ooxml-edit.ts';
import type { OoxmlPackage } from '../store/package/ooxml-package.ts';
import type * as TemplateLane from '../template/index.ts';
import { hostTimers, type HostTimers } from './host-realm.ts';
import { controlSelection, markerSelection } from './template-designer-outline.ts';

/** The quiet time, in milliseconds, that validation waits for after the last change. */
export const TEMPLATE_VALIDATION_DELAY_MS = 500;

/** A validation problem with the text it concerns in the open document. */
export interface TemplateDesignerProblem extends TemplateLane.TemplateProblem {
  /**
   * The content of the control or the text of the keyword that the problem concerns, as the
   * editor selects it. Null for a problem of the schema alone, such as `unused-field`.
   */
  readonly selection: SemanticSelection | null;
}

/** The validation of one revision of the open document. */
export interface TemplateDesignerValidation {
  readonly problems: readonly TemplateDesignerProblem[];
  /** The number of problems with the `error` severity. */
  readonly errorCount: number;
}

/** What the scheduler reads from the designer at each run. */
export interface TemplateValidationSource {
  /** The current package of the open document, or null when no document is open (no problem). */
  currentPackage(): OoxmlPackage | null;
  /** The node whose window runs the timer, so a pop-out window keeps validation alive. */
  hostNode(): Node | null;
}

/** The position of one problem in `pkg`. Null when the problem names no node of it. */
function problemSelection(
  pkg: OoxmlPackage,
  validation: TemplateLane.TemplateValidation,
  problem: TemplateLane.TemplateProblem
): SemanticSelection | null {
  const part = problem.partName === undefined ? undefined : pkg.parts.get(problem.partName);
  if (part && problem.nodeId !== undefined) {
    const node = findNode(part, problem.nodeId);
    return node?.kind === 'contentControl' ? controlSelection(part, node) : null;
  }
  if (part && problem.paragraphId !== undefined) {
    if (findNode(part, problem.paragraphId)?.kind !== 'paragraph') return null;
    const start = problem.start ?? 0;
    return {
      anchor: { paragraphId: problem.paragraphId, offset: start },
      head: { paragraphId: problem.paragraphId, offset: problem.end ?? start },
    };
  }
  const marker = problem.marker === undefined ? undefined : validation.markers[problem.marker];
  return marker ? markerSelection(pkg, marker) : null;
}

/** Validate `pkg` and give each problem its selection. */
export function validateDesignedTemplate(
  template: typeof TemplateLane,
  pkg: OoxmlPackage,
  schema?: unknown
): TemplateDesignerValidation {
  const validation = template.validateTemplatePackage(pkg, schema);
  const problems = validation.problems.map((problem) =>
    Object.freeze({ ...problem, selection: problemSelection(pkg, validation, problem) })
  );
  return Object.freeze({
    problems: Object.freeze(problems),
    errorCount: problems.filter((problem) => problem.severity === 'error').length,
  });
}

const NO_DOCUMENT: TemplateDesignerValidation = Object.freeze({
  problems: Object.freeze([]),
  errorCount: 0,
});

interface PendingValidation {
  readonly schema: unknown;
  readonly resolve: (result: TemplateDesignerValidation | null) => void;
  /** The package when the timer was armed. A different one at the run means a new change. */
  armedOn: OoxmlPackage | null;
  timer: number | null;
}

/** One debounced validation at a time over the open document. */
export class TemplateValidationScheduler {
  private pending: PendingValidation | null = null;
  private readonly timers: HostTimers;

  constructor(
    private readonly template: typeof TemplateLane,
    private readonly source: TemplateValidationSource,
    private readonly delayMs: number
  ) {
    this.timers = hostTimers(() => source.hostNode());
  }

  /** Schedule a validation. The earlier pending one resolves `null`. */
  request(schema: unknown): Promise<TemplateDesignerValidation | null> {
    this.cancel();
    return new Promise((resolve) => {
      const pending: PendingValidation = { schema, resolve, armedOn: null, timer: null };
      this.pending = pending;
      this.arm(pending);
    });
  }

  /** Drop the pending validation. Its promise resolves `null`. */
  cancel(): void {
    const pending = this.pending;
    if (!pending) return;
    this.pending = null;
    this.timers.clearTimeout(pending.timer);
    pending.resolve(null);
  }

  private arm(pending: PendingValidation): void {
    pending.armedOn = this.source.currentPackage();
    pending.timer = this.timers.setTimeout(() => this.run(pending), this.delayMs);
  }

  private run(pending: PendingValidation): void {
    if (this.pending !== pending) return;
    const pkg = this.source.currentPackage();
    // A change during the wait starts the quiet time again.
    if (pkg !== pending.armedOn) {
      this.arm(pending);
      return;
    }
    this.pending = null;
    pending.resolve(
      pkg ? validateDesignedTemplate(this.template, pkg, pending.schema) : NO_DOCUMENT
    );
  }
}
