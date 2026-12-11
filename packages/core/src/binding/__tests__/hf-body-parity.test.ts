// Body editing parity inside an open header scope (scoped-header-footer-editing 12.3, 12.4).
//
// The surface turns every keystroke, command and IME commit into `TreeDocOp`s and sends them
// through ONE call: `TreeDocxSession.applyTreeOps(ops, before, after, scope)`. The planners that
// build those ops are pure functions of a part and never look at the scope, and an IME commit
// wraps the same call in `beginComposition(scope)` / `endComposition()`. So the body editing
// suite runs here at that call: every scenario runs once in the body and once in a header
// that holds the same paragraphs, and both stories must end in the same content, with the
// same undo and redo history. The DOM half of the path (`surface-input.ts`) is shared code
// with no scope branch; it is not re-run here.

import { describe, expect, test } from 'bun:test';
import { strToU8, zipSync } from 'fflate';
import { openTreeSession, type StoryScope, type TreeDocxSession } from '../tree-session.ts';
import type { OoxmlNode } from '../../store/package/ooxml-tree.ts';
import type { TreeDocOp } from '../../store/store/tree-op-types.ts';

const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const CT = 'http://schemas.openxmlformats.org/package/2006/content-types';
const REL = 'http://schemas.openxmlformats.org/package/2006/relationships';

/** Three paragraphs; the first has a bold run between two plain ones. */
const CONTENT =
  '<w:p><w:r><w:t xml:space="preserve">Alpha </w:t></w:r>' +
  '<w:r><w:rPr><w:b/></w:rPr><w:t>beta</w:t></w:r>' +
  '<w:r><w:t xml:space="preserve"> gamma</w:t></w:r></w:p>' +
  '<w:p><w:r><w:t>Second line</w:t></w:r></w:p>' +
  '<w:p><w:r><w:t>Third</w:t></w:r></w:p>';

const HEADER_RID = 'rId7';
const BODY: StoryScope = { kind: 'body' };
const HEADER: StoryScope = { kind: 'headerFooter', rId: HEADER_RID };

function bytes(): Uint8Array {
  return zipSync({
    '[Content_Types].xml': strToU8(
      `<Types xmlns="${CT}">` +
        '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>' +
        '<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>' +
        '<Override PartName="/word/header1.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml"/>' +
        '</Types>'
    ),
    '_rels/.rels': strToU8(
      `<Relationships xmlns="${REL}"><Relationship Id="rId1" Type="${R}/officeDocument" Target="word/document.xml"/></Relationships>`
    ),
    'word/_rels/document.xml.rels': strToU8(
      `<Relationships xmlns="${REL}"><Relationship Id="${HEADER_RID}" Type="${R}/header" Target="header1.xml"/></Relationships>`
    ),
    'word/header1.xml': strToU8(`<w:hdr xmlns:w="${W}">${CONTENT}</w:hdr>`),
    'word/document.xml': strToU8(
      `<w:document xmlns:w="${W}" xmlns:r="${R}"><w:body>${CONTENT}` +
        `<w:sectPr><w:headerReference w:type="default" r:id="${HEADER_RID}"/></w:sectPr>` +
        '</w:body></w:document>'
    ),
  });
}

function open(): TreeDocxSession {
  const opened = openTreeSession(bytes());
  if (!opened.ok) throw new Error(`open failed: ${opened.reason}`);
  return opened.session;
}

/** Attributes that identify a node rather than describe it: ids, revision-save ids. */
const IDENTITY = /^(paraId|textId|rsid\w*)$/;

/**
 * A story's content without identities: the paragraphs, their properties, runs and text.
 * The body's final `w:sectPr` is not story content and is left out.
 */
function contentOf(session: TreeDocxSession, scope: StoryScope): string {
  const part = session.partFor(scope);
  if (!part) throw new Error('no part for scope');
  const project = (node: OoxmlNode): unknown => {
    if (node.kind === 'textValue') return node.value;
    const attributes = node.attributes
      .filter((attribute) => !IDENTITY.test(attribute.localName))
      .map((attribute) => `${attribute.localName}=${attribute.value}`)
      .sort();
    return [node.localName, attributes, node.children.map(project)];
  };
  const container = findContainer(part.root);
  return JSON.stringify(
    container.children
      .filter((child) => child.kind === 'textValue' || child.localName !== 'sectPr')
      .map(project)
  );
}

function findContainer(root: OoxmlNode): Extract<OoxmlNode, { children: unknown }> {
  if (root.kind === 'textValue') throw new Error('text root');
  if (root.localName === 'body' || root.localName === 'hdr') return root;
  for (const child of root.children) {
    if (child.kind === 'textValue') continue;
    const found = findContainerOrNull(child);
    if (found) return found;
  }
  throw new Error('no story container');
}

function findContainerOrNull(node: OoxmlNode): Extract<OoxmlNode, { children: unknown }> | null {
  if (node.kind === 'textValue') return null;
  if (node.localName === 'body' || node.localName === 'hdr') return node;
  for (const child of node.children) {
    const found = findContainerOrNull(child);
    if (found) return found;
  }
  return null;
}

/** One editing step: the ops a key or command sends, built from the story's paragraph ids. */
type Step = (ids: readonly string[]) => TreeDocOp[];

/** A collapsed caret, as the history records it. */
const caret = (paragraphId: string, offset: number) => ({
  paragraphId,
  start: offset,
  end: offset,
});

function apply(session: TreeDocxSession, scope: StoryScope, step: Step): void {
  const ids = session.paragraphIdsIn(scope);
  const ops = step(ids);
  const result = session.applyTreeOps(ops, caret(ids[0]!, 0), caret(ids[0]!, 0), scope);
  if (result.rejected) throw new Error(`step refused: ${JSON.stringify(result)}`);
}

/**
 * Step history the way the surface does: by whether the package revision moved. The session
 * returns the entry's selection, which a composition does not record; the surface keeps its
 * own selection history for that (`moveDocumentHistory` in `paginated-surface.ts`).
 */
function step(session: TreeDocxSession, direction: 'undo' | 'redo'): void {
  const before = session.packageRevision();
  session[direction]();
  expect(session.packageRevision()).not.toBe(before);
}

const bold = [{ localName: 'b' }];

/** The body editing suite: each scenario is a list of steps, one history entry each. */
const SCENARIOS: Record<string, Step[]> = {
  'type inside a run': [
    (ids) => [{ op: 'insertText', paragraphId: ids[0]!, offset: 2, text: 'XY' }],
  ],
  'type at a run boundary takes the left run format': [
    (ids) => [{ op: 'insertText', paragraphId: ids[0]!, offset: 10, text: '!' }],
  ],
  'delete inside a run': [(ids) => [{ op: 'deleteText', paragraphId: ids[1]!, start: 0, end: 7 }]],
  'delete across a run boundary': [
    (ids) => [{ op: 'deleteText', paragraphId: ids[0]!, start: 3, end: 8 }],
  ],
  'Enter splits the paragraph, then typing': [
    (ids) => [{ op: 'splitParagraph', paragraphId: ids[1]!, offset: 6 }],
    (ids) => [{ op: 'insertText', paragraphId: ids[2]!, offset: 0, text: 'New ' }],
  ],
  'Backspace at a paragraph start joins it to the previous one': [
    (ids) => [{ op: 'joinParagraphs', firstId: ids[1]!, secondId: ids[2]! }],
  ],
  'bold a range that crosses runs': [
    (ids) => [
      { op: 'setRunProperties', paragraphId: ids[0]!, start: 2, end: 14, properties: bold },
    ],
  ],
  'center a paragraph': [
    (ids) => [
      {
        op: 'setParagraphProperties',
        paragraphId: ids[2]!,
        properties: [{ localName: 'jc', attributes: { val: 'center' } }],
      },
    ],
  ],
  'Tab and Shift+Enter': [
    (ids) => [{ op: 'insertTab', paragraphId: ids[1]!, offset: 0 }],
    (ids) => [{ op: 'insertHardBreak', paragraphId: ids[1]!, offset: 4 } as TreeDocOp],
  ],
  'select across paragraphs and type over it': [
    (ids) => [
      { op: 'deleteText', paragraphId: ids[0]!, start: 6, end: 16 },
      { op: 'deleteText', paragraphId: ids[1]!, start: 0, end: 11 },
      { op: 'deleteText', paragraphId: ids[2]!, start: 0, end: 2 },
      { op: 'joinParagraphs', firstId: ids[1]!, secondId: ids[2]! },
      { op: 'joinParagraphs', firstId: ids[0]!, secondId: ids[1]! },
      { op: 'insertText', paragraphId: ids[0]!, offset: 6, text: 'Z' },
    ],
  ],
};

/** Run a scenario in one story; return its content before, after, after undo, after redo. */
function run(scope: StoryScope, steps: readonly Step[]) {
  const session = open();
  const other = scope.kind === 'body' ? HEADER : BODY;
  const original = contentOf(session, scope);
  const otherBefore = contentOf(session, other);
  for (const step of steps) apply(session, scope, step);
  const after = contentOf(session, scope);
  const untouched = contentOf(session, other) === otherBefore;
  for (let index = 0; index < steps.length; index += 1) step(session, 'undo');
  const undone = contentOf(session, scope);
  const canUndoPastStart = session.canUndo();
  for (let index = 0; index < steps.length; index += 1) step(session, 'redo');
  const redone = contentOf(session, scope);
  return { original, after, untouched, undone, canUndoPastStart, redone };
}

describe('12.3 the body editing suite gives the same result in an open header scope', () => {
  test('both stories start with the same content', () => {
    const session = open();
    expect(contentOf(session, HEADER)).toBe(contentOf(session, BODY));
  });

  test.each(Object.entries(SCENARIOS))('%s', (_name, steps) => {
    const body = run(BODY, steps);
    const header = run(HEADER, steps);
    // The edit did something, and did the same thing in both stories.
    expect(body.after).not.toBe(body.original);
    expect(header.after).toBe(body.after);
    // Each story edit leaves the other story alone.
    expect(body.untouched).toBe(true);
    expect(header.untouched).toBe(true);
    // One history entry per step: undoing them all restores the original, and no more.
    expect(header.undone).toBe(header.original);
    expect(body.undone).toBe(body.original);
    expect(header.canUndoPastStart).toBe(false);
    expect(body.canUndoPastStart).toBe(false);
    expect(header.redone).toBe(header.after);
    expect(body.redone).toBe(body.after);
  });
});

describe('12.4 IME composition in a header scope is one semantic history entry', () => {
  /** One composition: the surface opens it, commits ops inside it, and closes it. */
  function compose(session: TreeDocxSession, scope: StoryScope, commits: readonly Step[]) {
    session.beginComposition(scope);
    try {
      for (const commit of commits) apply(session, scope, commit);
    } finally {
      session.endComposition();
    }
  }

  // A composition over a selection replaces it, and a reconciled one may commit more than once
  // before it ends (`surface-selection-sync.ts`).
  const replaceThenExtend: Step[] = [
    (ids) => [
      { op: 'deleteText', paragraphId: ids[1]!, start: 0, end: 6 },
      { op: 'insertText', paragraphId: ids[1]!, offset: 0, text: 'か' },
    ],
    (ids) => [{ op: 'insertText', paragraphId: ids[1]!, offset: 1, text: 'な' }],
  ];

  test.each([
    ['body', BODY],
    ['header', HEADER],
  ] as const)('%s: several commits inside one composition undo as one step', (_name, scope) => {
    const session = open();
    const original = contentOf(session, scope);
    compose(session, scope, replaceThenExtend);
    const composed = contentOf(session, scope);
    expect(session.storyText(scope)).toContain('かな line');
    step(session, 'undo');
    expect(contentOf(session, scope)).toBe(original);
    expect(session.canUndo()).toBe(false);
    step(session, 'redo');
    expect(contentOf(session, scope)).toBe(composed);
  });

  test('the header composition gives the same content as the body one', () => {
    const body = open();
    const header = open();
    compose(body, BODY, replaceThenExtend);
    compose(header, HEADER, replaceThenExtend);
    expect(contentOf(header, HEADER)).toBe(contentOf(body, BODY));
  });

  test('two compositions in a row are two history entries', () => {
    const session = open();
    const original = contentOf(session, HEADER);
    compose(session, HEADER, [
      (ids) => [{ op: 'insertText', paragraphId: ids[2]!, offset: 0, text: 'あ' }],
    ]);
    const first = contentOf(session, HEADER);
    compose(session, HEADER, [
      (ids) => [{ op: 'insertText', paragraphId: ids[2]!, offset: 1, text: 'い' }],
    ]);
    step(session, 'undo');
    expect(contentOf(session, HEADER)).toBe(first);
    step(session, 'undo');
    expect(contentOf(session, HEADER)).toBe(original);
  });

  test('opening a composition in the body commits the open header one as its own entry', () => {
    const session = open();
    const headerOriginal = contentOf(session, HEADER);
    const bodyOriginal = contentOf(session, BODY);
    session.beginComposition(HEADER);
    apply(session, HEADER, (ids) => [
      { op: 'insertText', paragraphId: ids[0]!, offset: 0, text: 'ア' },
    ]);
    // The caret moved to the body while the header composition was still open.
    compose(session, BODY, [
      (ids) => [{ op: 'insertText', paragraphId: ids[0]!, offset: 0, text: 'イ' }],
    ]);
    expect(session.storyText(HEADER)?.startsWith('ア')).toBe(true);
    expect(session.storyText(BODY)?.startsWith('イ')).toBe(true);
    // Last in, first out: the body entry, then the header entry.
    step(session, 'undo');
    expect(contentOf(session, BODY)).toBe(bodyOriginal);
    expect(contentOf(session, HEADER)).not.toBe(headerOriginal);
    step(session, 'undo');
    expect(contentOf(session, HEADER)).toBe(headerOriginal);
  });
});
