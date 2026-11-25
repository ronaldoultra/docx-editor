// Verifies the fonts lane in the BUILT core package, not just TypeScript source. Browser
// bundlers consume the ESM/import condition and need literal `new URL(..., import.meta.url)`
// expressions.
//
// The faces live in `packages/core/src/fonts/assets/` and the core build copies them to
// `dist/assets/`. The manifest must land in a chunk at the ROOT of `dist/`, because its
// literal `./assets/<face>` URLs resolve against the file that holds them.
//
// Run after `bun run --filter '@docx-editor.dev/core' build`.

import assert from 'node:assert/strict';
import { mkdtempSync, readFileSync, readdirSync, rmSync, writeFileSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { dirname, join } from 'node:path';
import { fileURLToPath, pathToFileURL } from 'node:url';

const packageRoot = join(dirname(fileURLToPath(import.meta.url)), '..', '..', 'packages', 'core');
const sourceAssetsDir = join(packageRoot, 'src', 'fonts', 'assets');
const distDir = join(packageRoot, 'dist');
const assetsDir = join(distDir, 'assets');
const assetFiles = readdirSync(sourceAssetsDir)
  .filter((file) => file.endsWith('.ttf') || file.endsWith('.otf'))
  .sort();

const esm = readdirSync(distDir)
  .filter((file) => file.endsWith('.js'))
  .map((file) => readFileSync(join(distDir, file), 'utf8'))
  .join('\n');
const emittedUrls = [
  ...esm.matchAll(
    /new URL\(\s*['"]\.\/assets\/([^'"]+\.(?:ttf|otf))['"]\s*,\s*import\.meta\.url\s*\)/g
  ),
]
  .map((match) => match[1])
  .sort();

assert.deepEqual(
  emittedUrls,
  assetFiles,
  'ESM build must preserve one literal import.meta.url expression per packaged face'
);
assert.deepEqual(
  readdirSync(assetsDir).sort(),
  assetFiles,
  'the core build must copy every packaged face, and nothing else, into dist/assets/'
);
for (const nested of readdirSync(distDir, { withFileTypes: true }).filter((e) => e.isDirectory())) {
  if (nested.name === 'assets') continue;
  for (const file of readdirSync(join(distDir, nested.name)).filter((f) => f.endsWith('.js'))) {
    assert.ok(
      !readFileSync(join(distDir, nested.name, file), 'utf8').includes('./assets/'),
      `dist/${nested.name}/${file} holds a packaged face URL; it would resolve below dist/`
    );
  }
}

// The ESM build must survive a bundler, and "survive" means IMPORTING AT ALL.
//
// webpack and Turbopack do not leave `new URL('./assets/x.ttf', import.meta.url)` alone.
// They emit the asset and replace the whole expression with a bare RELATIVE path string
// for it. Any module-scope code that then treats an entry as a `URL` throws while the
// module is still evaluating, which is uncatchable: it takes down the entire client
// bundle rather than degrading font loading.
//
// That shipped once. `@docx-editor.dev/fonts@2.15.0` derived an asset root with a
// single-argument `new URL()` and answered every page of a production site with
// "URL constructor: /_next/static/media/Caladea-Bold.d6e01b80.ttf is not a valid URL".
//
// So: rewrite the built ESM exactly the way those bundlers do, then import it.
const bundlerScratch = mkdtempSync(join(tmpdir(), 'docx-fonts-bundler-'));
try {
  // `dist/*.js` is ESM, and a directory with no `package.json` is CommonJS to Node.
  // Without this the import fails with "Cannot use import statement outside a module" on
  // any Node before 22.7, which reads as a broken check rather than a broken package.
  writeFileSync(join(bundlerScratch, 'package.json'), '{"type":"module"}\n');

  const rewritten = [];
  for (const file of readdirSync(distDir).filter((name) => name.endsWith('.js'))) {
    const source = readFileSync(join(distDir, file), 'utf8').replace(
      /new URL\(\s*['"]\.\/assets\/([^'"]+\.(?:ttf|otf))['"]\s*,\s*import\.meta\.url\s*\)/g,
      (_match, asset) => {
        rewritten.push(asset);
        return JSON.stringify(
          `/_next/static/media/${asset.replace(/\.(ttf|otf)$/, '.d6e01b80.$1')}`
        );
      }
    );
    writeFileSync(join(bundlerScratch, file), source);
  }
  assert.deepEqual(
    rewritten.sort(),
    assetFiles,
    'the bundler simulation must rewrite every packaged face, or it is testing nothing'
  );

  const bundled = await import(pathToFileURL(join(bundlerScratch, 'fonts.js')).href);

  // Importing without throwing IS the assertion. The rest pins why the value is safe to
  // hand to `createPackagedFileFetch`: a bundler moved the faces, so there is no trusted
  // LOCAL directory, and every consumer gates on exactly this.
  assert.notEqual(
    bundled.FONT_ASSET_ROOT.protocol,
    'file:',
    'a bundled build must not claim a local asset directory it cannot have'
  );
} finally {
  rmSync(bundlerScratch, { recursive: true, force: true });
}

console.log(
  `built font assets OK (${assetFiles.length} ESM URLs, ` +
    `${assetFiles.length} bundler-rewritten URLs import cleanly)`
);
