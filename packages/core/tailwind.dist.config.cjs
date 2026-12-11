/**
 * Tailwind config for the SHIPPED stylesheet build only (scripts/build-core-styles.mjs).
 *
 * dist/editor.css must be self-contained and collision-proof in a host application:
 *
 * - `important: '.docx-editor'` (the v3 SELECTOR strategy — no `!important` is emitted)
 *   rewrites every utility to `.docx-editor .flex { ... }`. Inside the editor chrome our
 *   utilities win over a host Tailwind's same-named classes by specificity; outside
 *   `.docx-editor` they can never match at all.
 * - `content` scans no source file. The Angular adapter puts no Tailwind utility class
 *   on editor chrome, so the build emits no utilities. The one empty `raw` entry only
 *   stops Tailwind from warning that `content` is empty. The examples are deliberately
 *   excluded — they run their own Tailwind build in dev.
 * - `preflight: false` + the build script's `@tailwind base` prepend emit ONLY the
 *   `--tw-*` custom-property defaults (translate/ring/etc. depend on them), and
 *   `optimizeUniversalDefaults` grafts those onto the scoped utility selectors instead
 *   of a global `*, ::before, ::after` rule. Nothing in the output resets host styles.
 *
 * No safelist. If chrome ever needs a Tailwind class, add its source to `content`; if
 * you compose a Tailwind class name dynamically, safelist it here.
 */
module.exports = {
  presets: [require('./tailwind-preset.cjs')],
  important: '.docx-editor',
  corePlugins: { preflight: false },
  experimental: { optimizeUniversalDefaults: true },
  content: [{ raw: '' }],
};
