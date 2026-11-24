import { expect, test } from 'bun:test';
import { mkdtempSync, realpathSync, rmSync, writeFileSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { fileURLToPath, pathToFileURL } from 'node:url';
import {
  declarationCandidates,
  packageName,
  publishedEntries,
} from '../build-core-declarations.mjs';
import { siblingsOf } from '../check-built-siblings.mjs';
import { declarationCompilerOptions } from '../declaration-options.mjs';

const paths = {
  '@docx-editor.dev/core': ['./src/index.ts'],
  '@docx-editor.dev/core/store': ['./src/store/index.ts'],
};

test('each export with a top-level types condition becomes one declaration entry', () => {
  const entries = publishedEntries(
    {
      exports: {
        '.': { types: './dist/index.d.ts', import: './dist/index.mjs' },
        './store': { types: './dist/store.d.ts', import: './dist/store.mjs' },
        './editor.css': './dist/editor.css',
        './package.json': './package.json',
      },
    },
    paths
  );
  expect(entries.map(({ specifier, name }) => [specifier, name])).toEqual([
    ['@docx-editor.dev/core', 'index'],
    ['@docx-editor.dev/core/store', 'store'],
  ]);
  expect(entries[1]!.source).toEndWith(join('/packages', 'core', 'src', 'store', 'index.ts'));
});

test('a subpath without a source path or with nested types fails instead of shipping no types', () => {
  expect(() =>
    publishedEntries({ exports: { './layout': { types: './dist/layout.d.ts' } } }, paths)
  ).toThrow('has no path for its source');
  expect(() =>
    publishedEntries(
      { exports: { './store': { import: { types: './dist/store.d.ts', default: './x.mjs' } } } },
      paths
    )
  ).toThrow('nests its types condition');
});

test('a bare import is checked against the package that owns it', () => {
  expect(packageName('prosemirror-model')).toBe('prosemirror-model');
  expect(packageName('fflate/browser')).toBe('fflate');
  expect(packageName('@docx-editor.dev/core/i18n')).toBe('@docx-editor.dev/core');
});

test('an import keeps its module kind when it resolves to a declaration file', () => {
  expect(declarationCandidates('/o/foo.ts')).toEqual(['/o/foo.d.ts']);
  expect(declarationCandidates('/o/foo.js')).toEqual(['/o/foo.d.ts']);
  expect(declarationCandidates('/o/foo.mts')).toEqual(['/o/foo.d.mts']);
  expect(declarationCandidates('/o/foo.cjs')).toEqual(['/o/foo.d.cts']);
  expect(declarationCandidates('/o/foo')).toEqual(['/o/foo.d.ts', join('/o/foo', 'index.d.ts')]);
});

test('declaration builds drop sibling source paths and keep local aliases', () => {
  // A package that reads core as a sibling reads it from dist.
  const dir = realpathSync(mkdtempSync(join(tmpdir(), 'docx-declaration-options-')));
  try {
    writeFileSync(
      join(dir, 'package.json'),
      JSON.stringify({ name: 'sample', peerDependencies: { '@docx-editor.dev/core': '*' } })
    );
    writeFileSync(
      join(dir, 'tsconfig.json'),
      JSON.stringify({
        compilerOptions: {
          paths: {
            '@docx-editor.dev/core': ['../core/src/index.ts'],
            '@docx-editor.dev/core/*': ['../core/src/*'],
            '@/*': ['./src/*'],
          },
        },
      })
    );
    const options = declarationCompilerOptions(pathToFileURL(join(dir, 'tsup.config.ts')));
    expect(options.paths).toEqual({ '@/*': ['./src/*'] });
  } finally {
    rmSync(dir, { recursive: true, force: true });
  }
});

test('a package checks every sibling it reads, including those behind core', () => {
  const siblings = (name: string) =>
    [
      ...siblingsOf(fileURLToPath(new URL(`../../packages/${name}`, import.meta.url))).keys(),
    ].sort();
  expect(siblings('angular')).toEqual(['@docx-editor.dev/core']);
});
