# Tasks

## 1. Core brand types and validation

- [x] 1.1 Add the `DocxBrand`, `DocxBrandColors`, `DocxBrandFonts`, `DocxBrandLogo`, and `DocxBrandFurniture` types and the `applyBrand: { brand: DocxBrand | null }` command to `packages/core/src/contracts/editor.ts`, with `@public` TSDoc; verify `bun run build:packages` passes
- [x] 1.2 Add `packages/core/src/store/package/brand-validate.ts` with the checks and clamps of design D6 (colors, font names, logo magic bytes and 2 MB cap, sizes, text lines, brand id); verify with spec cases in task 4.5 that each bad field returns `invalidArgs` with the field name

## 2. Core package writes

- [x] 2.1 Add `packages/core/src/store/package/brand-theme.ts`: create `word/theme/theme1.xml` with the full Office theme structure when it is missing (part, relationship, content type), and write `a:clrScheme` and `a:fontScheme` from the brand; verify that a saved blank document with a brand opens in Word without a repair prompt
- [x] 2.2 Add `packages/core/src/store/package/brand-styles.ts`: write `w:docDefaults` run fonts and the `Title`, `Heading1`, `Heading2`, `Heading3`, and `Hyperlink` styles with literal values and theme references (design D2), and create a missing style; verify that `Heading1` paints in the brand font and color in a spec
- [x] 2.3 Add `packages/core/src/store/package/brand-furniture.ts`: create the missing `default` header and footer of each section, and write the brand block content control (`docx-brand:<id>` tag, alias, `sdtContentLocked` unless `locked: false`) first in the header and last in the footer, with text lines, alignment, color, a bottom rule, and `PAGE` / `NUMPAGES` fields; verify that user header paragraphs stay in a spec
- [x] 2.4 Add the logo to `brand-furniture.ts`: one media part `word/media/brand-<hash>.<ext>`, one relationship from each header, and an inline drawing with alternative text and a tab stop layout (design D4); verify the saved package holds one media part
- [x] 2.5 Add `packages/core/src/store/package/brand-package.ts` with `applyPackageBrand(pkg, write)` (apply, replace by tag, and remove with `null`) and `readPackageBrandId(pkg)`; verify that brand B replaces brand A and that `null` removes every `docx-brand:` content control in a spec
- [x] 2.6 Add the `applyDocumentBrand` op to `HeaderFooterLifecycleOp` in `packages/core/src/store/package/hf-lifecycle.ts` and route it to `applyPackageBrand` as one package undo unit; verify that `bun run lint` reports no `max-lines` error

## 3. Core command and open-time apply

- [x] 3.1 Add `packages/core/src/editor/docx-editor-brand.ts` with `execApplyBrand` and wire the `applyBrand` command in `createDocxEditor`; refuse in view mode with the engine reason; verify that one undo restores the earlier package in a spec
- [x] 3.2 Add the pure function `brandDocumentBytes(bytes, brand, policy)` (design D5) to the `@docx-editor.dev/core/editor` exports; `'blank'` skips a package where `readPackageBrandId` finds a brand; verify that the result opens with no undo step
- [x] 3.3 Check that `sdtContentLocked` blocks typing and deletion inside a header and footer content control (`packages/core/src/editor/surface-hf-editing.ts`); add the check when it is missing; verify with a spec that types into locked brand text
- [x] 3.4 Add the chrome slot `design.brand` to `CHROME_GROUPS` in `packages/core/src/editor/chrome-controls.ts`, disabled with a reason when no brand list is registered or the mode is `view`
- [x] 3.5 Add the `brand.*` keys (`picker.label`, `picker.none`, `applyFailed`, `disabled.noBrands`) to `packages/core/src/i18n/en.json` and `pt-BR.json`; verify that both files have the same keys
- [x] 3.6 Run `bun run build:packages`, then the core API snapshot check, and verify that only the brand exports and the new slot id change

## 4. Angular `brand` input

- [x] 4.1 Add `packages/angular/src/lib/brand/brand-options.ts` with `DocxEditorBrandOptions` (`brands`, `active`, `apply`, `picker`, `onActiveChange`) and the `brandOption` transform (brand, list, options, `false`); verify with `brand-options.spec.ts`
- [x] 4.2 Add `packages/angular/src/lib/brand/brand-state.ts` as a root service in `DocxEditorRootDirective`: run `brandDocumentBytes` on the document input with the policy, merge the brand font sources into the fonts, and run `applyBrand` when `active` changes outside `'manual'`
- [x] 4.3 Add the `brand` input, the `brandApply` and `brandActiveChange` outputs, and `applyBrand(id)` to `packages/angular/src/lib/docx-editor.component.ts`; keep the file under its line cap by moving code into `brand/`; export the public types from `packages/angular/src/public-api.ts`
- [x] 4.4 Add `packages/angular/src/lib/brand/brand-picker.component.ts` as a `SHAPED_PARTS` toolbar part for `design.brand`: **None** plus each brand name as text, a controlled and an uncontrolled `active`, disabled with the engine reason
- [x] 4.5 Add `packages/angular/src/lib/brand/brand.spec.ts` for each scenario in `specs/document-brand/spec.md` and `brand-state.spec.ts` and `brand-picker.spec.ts` for each scenario in `specs/angular-client-brand/spec.md`, zoneless included; verify with `node local/test-angular-quiet.mjs src/lib/brand`
- [x] 4.6 Check that the text block box style controls list the brand colors first and that the keywords pane lists placeholders in brand text; add specs for both
- [x] 4.7 Document the `brand` input in `packages/angular/README.md` (section "Client brand") with a sample; build Angular and run the Angular API snapshot check

## 5. Angular example with three standards

- [ ] 5.1 Add three PNG logos to `examples/angular/public/brands/` and `examples/angular/src/app/brands/sample-brands.ts` with Lima & Associados Advocacia, Clínica Aurora, and Construtora Horizonte (colors, fonts from `packagedFonts()`, headers, footers, and the `{{ paciente }}` and `{{ obra }}` placeholders)
- [ ] 5.2 Add the **Cliente** select (**Nenhum** plus the three names) to `examples/angular/src/app/app.component.ts` and pass `[brand]="{ brands, active: client(), picker: true }"`; **Novo documento** opens with the selected standard; verify that `bun run lint` passes for `examples/angular/src`
- [ ] 5.3 Add `examples/angular/e2e/brand.e2e.ts`: for each standard, check the logo, the header text, and a heading color; switch the client and undo; save and open again; verify with `bun run test:e2e:angular` after an example build

## 6. Integration checks

- [ ] 6.1 Run `bun run typecheck`, `bun run lint`, `bun run build:packages`, `bun run test:angular`, and `openspec validate angular-client-brand --strict`, and compare the results with the baseline of the active change
- [ ] 6.2 Open a saved file of each standard in Word and verify the logo, the fonts, the colors, the header, the footer, and the page numbers, with no repair prompt; put the screenshots in `screenshots/`

## Workflow follow-up

- Archive the change after review.
