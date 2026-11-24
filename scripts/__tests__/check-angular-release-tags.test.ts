import { expect, test } from 'bun:test';
import { mkdirSync, mkdtempSync, rmSync, writeFileSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { untaggedAngularExports } from '../check-angular-release-tags.mjs';

test('an Angular export without a TSDoc release tag fails', () => {
  const root = mkdtempSync(join(tmpdir(), 'angular-release-tags-'));
  try {
    mkdirSync(join(root, 'lib'));
    writeFileSync(
      join(root, 'public-api.ts'),
      [
        "export { Tagged, Untagged, type Shape } from './lib/parts';",
        "export * from './lib/more';",
        "export type { DocumentChange } from '@docx-editor.dev/core/contracts/editor';",
      ].join('\n')
    );
    writeFileSync(
      join(root, 'lib', 'parts.ts'),
      [
        '/**',
        ' * Tagged.',
        ' *',
        ' * @public',
        ' */',
        'export class Tagged {}',
        '/** No tag. */',
        'export class Untagged {}',
        'export type Shape = string;',
        'export class NotReexported {}',
      ].join('\n')
    );
    writeFileSync(
      join(root, 'lib', 'more.ts'),
      ['/** @beta */', 'export const tagged = 1;', 'export function untagged() {}'].join('\n')
    );
    const names = untaggedAngularExports(join(root, 'public-api.ts')).map(
      (entry: string) => entry.split(' ')[0]
    );
    expect(names).toEqual(['Shape', 'Untagged', 'untagged']);
  } finally {
    rmSync(root, { recursive: true, force: true });
  }
});
