// `validateOpenTemplate` of the template designer (`report-template-designer` §3.6): the
// scenarios of "Live template validation", the debounce, and the drop of a stale result.

import { describe, expect, test } from 'bun:test';
import { readFileSync } from 'node:fs';
import { openTreeSession } from '../../binding/tree-session.ts';
import type { EditorCommand, ExecResult } from '../../contracts/editor.ts';
import type { SemanticSelection } from '../../layout/semantic-interaction.ts';
import { isContentControlEditorCommand, runContentControlCommand } from '../content-controls.ts';
import type { PaginatedSurface } from '../paginated-surface-contract.ts';
import {
  createTemplateDesigner,
  TEMPLATE_VALIDATION_DELAY_MS,
  type TemplateDesigner,
  type TemplateOutlineEntry,
} from '../template-designer.ts';

const FIXTURE = new URL(
  '../../template/__tests__/fixtures/template-sales-by-date.docx',
  import.meta.url
);

interface SalesDesigner {
  readonly designer: TemplateDesigner;
  readonly exec: (command: EditorCommand) => ExecResult;
}

async function salesDesigner(validationDelayMs: number): Promise<SalesDesigner> {
  const opened = openTreeSession(new Uint8Array(readFileSync(FIXTURE)));
  if (!opened.ok) throw new Error(`open failed: ${opened.reason}`);
  const session = opened.session;
  const caret = { paragraphId: '', offset: 0 };
  let selection: SemanticSelection = { anchor: caret, head: caret };
  const surface = {
    session,
    state: () => ({ selection }),
    setSelection: (next: SemanticSelection) => {
      selection = next;
    },
    flushPendingInput: () => {},
    layout: () => ({}),
  } as unknown as PaginatedSurface;
  const exec = (command: EditorCommand): ExecResult => {
    if (!isContentControlEditorCommand(command)) throw new Error(`unexpected ${command.type}`);
    return runContentControlCommand(command, surface, 'edit');
  };
  return { designer: await createTemplateDesigner({ surface, exec }, { validationDelayMs }), exec };
}

/** The first body field of the outline. */
function firstField(designer: TemplateDesigner): TemplateOutlineEntry {
  const field = designer
    .templateMarkers()
    .find((entry) => entry.kind === 'field' && entry.story === 'body');
  if (!field) throw new Error('no body field');
  return field;
}

function retag(designer: TemplateDesigner, nodeId: string, path: string): void {
  const entry = designer.templateMarkers().find((current) => current.nodeId === nodeId);
  if (!entry) throw new Error(`no marker ${nodeId}`);
  const result = designer.retagTemplateMarker(entry, { path });
  if (!result.ok) throw new Error(`retag refused: ${result.code}`);
}

const pathProblems = (result: Awaited<ReturnType<TemplateDesigner['validateOpenTemplate']>>) =>
  result?.problems.filter((problem) => problem.code === 'invalid-path') ?? [];

describe('validateOpenTemplate', () => {
  test('the sales template validates with no error', async () => {
    const { designer } = await salesDesigner(0);
    const result = await designer.validateOpenTemplate();
    expect(result).not.toBeNull();
    expect(result!.errorCount).toBe(0);
  });

  test('a broken path gives invalid-path at the position of its control (spec "Broken path")', async () => {
    const { designer } = await salesDesigner(0);
    const field = firstField(designer);
    retag(designer, field.nodeId, 'total+tax');

    const result = await designer.validateOpenTemplate();
    const problems = pathProblems(result);
    expect(problems).toHaveLength(1);
    expect(problems[0]).toMatchObject({
      code: 'invalid-path',
      severity: 'error',
      tag: 'dx:field:total+tax',
      nodeId: field.nodeId,
    });
    expect(problems[0]!.selection).toEqual(field.selection);
    expect(result!.errorCount).toBe(1);
  });

  test('the problem goes after the path is fixed (spec "Problem fixed")', async () => {
    const { designer, exec } = await salesDesigner(0);
    const field = firstField(designer);
    retag(designer, field.nodeId, 'total+tax');
    expect(pathProblems(await designer.validateOpenTemplate())).toHaveLength(1);

    // A control with a broken path is no marker, so the outline no longer lists it: the fix
    // goes through the control properties, as the problem's node id names them.
    const fixed = exec({
      type: 'setContentControlProperties',
      target: { controlId: field.nodeId },
      tag: 'dx:field:total',
    });
    expect(fixed.ok).toBe(true);
    const result = await designer.validateOpenTemplate();
    expect(pathProblems(result)).toEqual([]);
    expect(result!.errorCount).toBe(0);
  });

  test('a schema problem without a marker has no selection, a marker problem has one', async () => {
    const { designer } = await salesDesigner(0);
    const field = firstField(designer);
    retag(designer, field.nodeId, 'notInSchema');
    const result = await designer.validateOpenTemplate({
      version: 1,
      fields: { other: { type: 'text' } },
    });
    const unknown = result!.problems.find((problem) => problem.code === 'unknown-field');
    const unused = result!.problems.find((problem) => problem.code === 'unused-field');
    expect(unknown?.selection).toEqual(field.selection);
    expect(unused?.selection).toBeNull();
  });

  test('a newer request drops the pending one', async () => {
    const { designer } = await salesDesigner(20);
    const field = firstField(designer);
    const stale = designer.validateOpenTemplate();
    retag(designer, field.nodeId, 'total+tax');
    const current = designer.validateOpenTemplate();

    expect(await stale).toBeNull();
    expect(pathProblems(await current)).toHaveLength(1);
  });

  test('cancelValidation drops the pending request', async () => {
    const { designer } = await salesDesigner(20);
    const pending = designer.validateOpenTemplate();
    designer.cancelValidation();
    expect(await pending).toBeNull();
  });

  test('a change during the wait starts the quiet time again and the result is current', async () => {
    const { designer } = await salesDesigner(40);
    const field = firstField(designer);
    const started = performance.now();
    const pending = designer.validateOpenTemplate();
    await new Promise((resolve) => setTimeout(resolve, 20));
    retag(designer, field.nodeId, 'total+tax');

    const result = await pending;
    // The wait restarted at the first run after the change: two delays at least.
    expect(performance.now() - started).toBeGreaterThanOrEqual(75);
    expect(pathProblems(result)).toHaveLength(1);
  });

  test('the default delay is 500 ms', () => {
    expect(TEMPLATE_VALIDATION_DELAY_MS).toBe(500);
  });
});
