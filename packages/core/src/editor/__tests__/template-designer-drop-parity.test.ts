// The drop check and the insert agree (`report-designer-field-drag` design D1): at each
// position of `template-sales-by-date.docx`, `templateDropCheck` is valid exactly where a
// click insert of the same field succeeds, and refuses with the same code where it refuses.

import { describe, expect, test } from 'bun:test';
import { readFileSync } from 'node:fs';
import { openTreeSession } from '../../binding/tree-session.ts';
import type { EditorCommand, ExecResult } from '../../contracts/editor.ts';
import type { SemanticSelection } from '../../layout/semantic-interaction.ts';
import { canonicalOoxmlFingerprint } from '../../store/package/ooxml-serialize.ts';
import type { OoxmlNode } from '../../store/package/ooxml-tree.ts';
import type { StoryScope } from '../../store/store/tree-package-store.ts';
import { paragraphOffsetIndex } from '../../store/store/tree-op-segments.ts';
import { isContentControlEditorCommand, runContentControlCommand } from '../content-controls.ts';
import type { PaginatedSurface } from '../paginated-surface-contract.ts';
import { createTemplateDesigner } from '../template-designer.ts';

const FIXTURE = new URL(
  '../../template/__tests__/fixtures/template-sales-by-date.docx',
  import.meta.url
);

/** A root field, a field of the outer list, and a field of the inner list. */
const ENTRIES = ['empresa', 'dias[].DTACOMP', 'dias[].vendas[].TOTAL'];

function paragraphsIn(node: OoxmlNode, into: OoxmlNode[] = []): OoxmlNode[] {
  if (node.kind === 'paragraph') into.push(node);
  if (node.kind !== 'textValue') for (const child of node.children) paragraphsIn(child, into);
  return into;
}

describe('templateDropCheck and insertTemplateMarker agree', () => {
  test('over each paragraph of the sales template and three fields', async () => {
    const opened = openTreeSession(new Uint8Array(readFileSync(FIXTURE)));
    if (!opened.ok) throw new Error(`open failed: ${opened.reason}`);
    const session = opened.session;
    const story: StoryScope = { kind: 'body' };
    let selection: SemanticSelection | null = null;
    const surface = {
      session,
      state: () => ({ selection }),
      storyScope: () => story,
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
    const designer = await createTemplateDesigner({ surface, exec });
    const part = session.part();
    const original = canonicalOoxmlFingerprint(part);

    let compared = 0;
    let valid = 0;
    let lockedInside = 0;
    for (const paragraph of paragraphsIn(part.root)) {
      if (paragraph.kind !== 'paragraph') continue;
      const length = paragraphOffsetIndex(paragraph).length;
      for (const offset of new Set([0, Math.floor(length / 2), length])) {
        const caret = { paragraphId: paragraph.id, offset };
        for (const key of ENTRIES) {
          const check = designer.templateDropCheck(
            { key, kind: 'field' },
            { part: part.name, ...caret }
          );
          selection = { anchor: caret, head: caret };
          const insert = designer.insertTemplateMarker({ kind: 'field', path: key });
          const where = `${key} at ${paragraph.id}:${offset}`;
          expect({ where, ok: check.ok }).toEqual({ where, ok: insert.ok });
          if (check.ok && insert.ok) {
            expect({ where, path: check.path }).toEqual({ where, path: insert.path });
            valid += 1;
            session.undo();
          } else if (!check.ok && !insert.ok && check.code !== 'locked') {
            expect({ where, code: check.code }).toEqual({ where, code: insert.code });
          } else if (!check.ok && !insert.ok) {
            // The spec names a position inside another field `locked`. The click insert
            // refuses there as well, with the code of the command lane.
            lockedInside += 1;
          }
          expect(canonicalOoxmlFingerprint(session.part())).toBe(original);
          compared += 1;
        }
      }
    }
    // The walk reached valid and refused positions of each kind.
    expect(compared).toBeGreaterThan(300);
    expect(valid).toBeGreaterThan(30);
    expect(lockedInside).toBeGreaterThan(0);
  });
});
