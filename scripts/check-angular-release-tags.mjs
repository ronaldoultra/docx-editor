#!/usr/bin/env node
// Check that each export of `@docx-editor.dev/angular` has a TSDoc release tag.
//
//   bun run check:angular-release-tags
//
// API Extractor reads the release tag (`@public`, `@beta`, `@alpha`, or `@internal`) of each
// export. The check walks the Angular entry point and its local re-exports, and fails on each
// export without a tag. Re-exports from other packages are skipped: their own API reports hold
// their tags.

import { existsSync, readFileSync } from 'node:fs';
import { dirname, join, relative, resolve } from 'node:path';
import { fileURLToPath } from 'node:url';
import ts from 'typescript';

const ROOT = resolve(dirname(fileURLToPath(import.meta.url)), '..');
export const ANGULAR_ENTRY = 'packages/angular/src/public-api.ts';

const RELEASE_TAGS = ['@public', '@beta', '@alpha', '@internal'];

/** The TSDoc release tags in the doc comments directly above `node`. */
function releaseTags(node, source) {
  const tags = [];
  for (const range of ts.getLeadingCommentRanges(source.text, node.getFullStart()) ?? []) {
    const comment = source.text.slice(range.pos, range.end);
    if (!comment.startsWith('/**')) continue;
    for (const tag of RELEASE_TAGS) if (new RegExp(`${tag}\\b`).test(comment)) tags.push(tag);
  }
  return tags;
}

/** The top-level declarations of a file, by name. */
function declarations(source) {
  const found = new Map();
  for (const statement of source.statements) {
    if (ts.isVariableStatement(statement)) {
      for (const declaration of statement.declarationList.declarations) {
        if (ts.isIdentifier(declaration.name)) found.set(declaration.name.text, statement);
      }
    } else if ('name' in statement && statement.name && ts.isIdentifier(statement.name)) {
      found.set(statement.name.text, statement);
    }
  }
  return found;
}

function readSource(file) {
  return ts.createSourceFile(file, readFileSync(file, 'utf8'), ts.ScriptTarget.Latest, true);
}

/** `specifier` from `from`, as a `.ts` file, or null when it leaves the package. */
function resolveLocal(from, specifier) {
  if (!specifier.startsWith('.')) return null;
  const base = resolve(dirname(from), specifier).replace(/\.(m?js)$/, '');
  for (const candidate of [`${base}.ts`, join(base, 'index.ts')]) {
    if (existsSync(candidate)) return candidate;
  }
  return null;
}

/**
 * The exports of the Angular entry that carry no TSDoc release tag. Re-exports from other
 * packages are skipped: their own API reports hold their tags.
 */
export function untaggedAngularExports(entry = join(ROOT, ANGULAR_ENTRY)) {
  const untagged = [];
  const visit = (file, names, trail) => {
    const source = readSource(file);
    const local = declarations(source);
    for (const statement of source.statements) {
      if (!ts.isExportDeclaration(statement)) continue;
      const specifier = statement.moduleSpecifier;
      const target =
        specifier && ts.isStringLiteral(specifier) ? resolveLocal(file, specifier.text) : null;
      if (specifier && !target) continue;
      const clause = statement.exportClause;
      if (!clause) {
        visit(target, names, trail);
        continue;
      }
      if (!ts.isNamedExports(clause)) continue;
      for (const element of clause.elements) {
        const exported = element.name.text;
        if (names && !names.has(exported)) continue;
        const original = (element.propertyName ?? element.name).text;
        if (target) visit(target, new Set([original]), [...trail, exported]);
        else check(local.get(original), source, exported, file);
      }
    }
    for (const [name, node] of local) {
      const isExported = node.modifiers?.some(
        (modifier) => modifier.kind === ts.SyntaxKind.ExportKeyword
      );
      if (isExported && (!names || names.has(name))) check(node, source, name, file);
    }
  };
  const check = (node, source, name, file) => {
    if (!node || releaseTags(node, source).length > 0) return;
    untagged.push(`${name} (${relative(ROOT, file).replaceAll('\\', '/')})`);
  };
  visit(entry, null, []);
  return [...new Set(untagged)].sort();
}

function main() {
  const untagged = untaggedAngularExports();
  if (untagged.length === 0) {
    console.log('Angular release tags: every export has a TSDoc release tag.');
    return 0;
  }
  for (const name of untagged) console.error(`  Angular export ${name} has no TSDoc release tag`);
  console.error(`check:angular-release-tags found ${untagged.length} problems.`);
  return 1;
}

if (process.argv[1] === fileURLToPath(import.meta.url)) process.exit(main());
