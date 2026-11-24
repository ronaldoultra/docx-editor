// What `@docx-editor.dev/angular` must be true about, checked against its manifest and sources.
// Ports the claims of `packages/vue/test/package-dependencies.test.ts`,
// `package-exports.test.ts`, `build-external.test.ts`, and the `v-html` scan of
// `security.test.ts`. The Angular specs run under the Angular builder in jsdom, which has no
// file system, so these claims run here under Bun.

import { describe, expect, test } from 'bun:test';
import { readdirSync, readFileSync, statSync } from 'node:fs';
import path from 'node:path';

const root = path.resolve(import.meta.dirname, '..', '..');
const pkgRoot = path.join(root, 'packages', 'angular');
const readJson = <T>(file: string): T => JSON.parse(readFileSync(file, 'utf8')) as T;

const manifest = readJson<{
  exports?: Record<string, unknown>;
  dependencies?: Record<string, string>;
  optionalDependencies?: Record<string, string>;
  peerDependencies?: Record<string, string>;
  peerDependenciesMeta?: Record<string, { optional?: boolean }>;
  devDependencies?: Record<string, string>;
}>(path.join(pkgRoot, 'package.json'));
const core = readJson<{ version: string }>(path.join(root, 'packages', 'core', 'package.json'));
const ngPackage = readJson<{ assets?: string[]; allowedNonPeerDependencies?: string[] }>(
  path.join(pkgRoot, 'ng-package.json')
);

// A tilde range on the engine's current minor: patch drift is allowed, a different minor is
// not. The floor patch may lag within the minor.
const requiresSameMinor = (range: string | undefined, version: string) => {
  const match = /^~(\d+)\.(\d+)\.(\d+)(?:-[0-9A-Za-z.-]+)?$/.exec(range ?? '');
  if (!match) return false;
  const [major, minor, patch] = version.split('.').map(Number);
  return Number(match[1]) === major && Number(match[2]) === minor && Number(match[3]) <= patch!;
};

describe('how the Angular package asks for the engine', () => {
  test('the engine is a required peer on the current minor, never a dependency', () => {
    expect(
      requiresSameMinor(manifest.peerDependencies?.['@docx-editor.dev/core'], core.version)
    ).toBe(true);
    expect(manifest.dependencies?.['@docx-editor.dev/core']).toBeUndefined();
    expect(manifest.peerDependenciesMeta?.['@docx-editor.dev/core']?.optional).toBeUndefined();
  });

  test('a workspace devDependency pins the engine for the build', () => {
    expect(manifest.devDependencies?.['@docx-editor.dev/core']).toBe('workspace:*');
  });

  test('installs no engine implementation dependencies and no export converters', () => {
    expect(manifest.dependencies?.harfbuzzjs).toBeUndefined();
    expect(manifest.dependencies?.['emf-converter']).toBeUndefined();
    for (const name of ['@docx-editor.dev/docx-to-markdown', '@docx-editor.dev/docx-to-pdf']) {
      expect(manifest.dependencies?.[name]).toBeUndefined();
      expect(manifest.optionalDependencies?.[name]).toBeUndefined();
      expect(manifest.peerDependencies?.[name]).toBeUndefined();
    }
  });

  // ng-packagr keeps every package import external, and it fails the build when a
  // dependency is not a peer and not in this list. So the bundle cannot carry the engine.
  test('the build allows no regular dependency except tslib', () => {
    expect(ngPackage.allowedNonPeerDependencies).toEqual(['tslib']);
    expect(Object.keys(manifest.dependencies ?? {})).toEqual(['tslib']);
  });
});

describe('the Angular export map', () => {
  test('styles.css is exported, packed, and imports the engine stylesheet', () => {
    expect(manifest.exports?.['./styles.css']).toBe('./styles.css');
    expect(ngPackage.assets).toContain('styles.css');
    const styles = readFileSync(path.join(pkgRoot, 'styles.css'), 'utf8');
    expect(styles).toContain("@import '@docx-editor.dev/core/styles/editor.css';");
  });
});

function sourceFiles(dir: string): string[] {
  return readdirSync(dir).flatMap((name) => {
    const file = path.join(dir, name);
    if (statSync(file).isDirectory()) return sourceFiles(file);
    return /\.(ts|html)$/.test(name) && !/\.spec\.ts$/.test(name) ? [file] : [];
  });
}

describe('Angular security sinks', () => {
  // The Angular counterpart of `v-html`: a template binding that parses a string as HTML, or a
  // call that turns off Angular's sanitizer. The lint rule `docx/no-html-sinks` sees only
  // script code, not the template strings.
  test('packages/angular/src binds no HTML from strings', () => {
    const files = sourceFiles(path.join(pkgRoot, 'src'));
    expect(files.length).toBeGreaterThan(0);
    const offenders = files.filter((file) =>
      /\[(innerHTML|outerHTML)\]|bypassSecurityTrust/.test(readFileSync(file, 'utf8'))
    );
    expect(offenders.map((file) => path.relative(root, file))).toEqual([]);
  });
});
