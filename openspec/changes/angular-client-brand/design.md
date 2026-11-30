# Design

## Context

See `proposal.md` for the motivation and `specs/` for the requirements.

The current state that shapes the approach:

- Header and footer lifecycle ops live in `packages/core/src/store/package/hf-lifecycle.ts`. They are package-level: one op touches the document, the part, the relationships, and `[Content_Types].xml` in one undo unit. `setWatermark` already uses this lane, and `applyPackageWatermark` with `CreateSectionHeader` (`store/package/watermark-package.ts`) creates a missing default header.
- No op writes `styles.xml` or the theme part. `packageThemeRoot` (`store/package/theme-color-resolution.ts`) only reads `word/theme/theme1.xml`.
- `blankDocumentBytes()` writes no theme part. Its `w:docDefaults` names Calibri, and its headings have literal hex colors (`packages/core/src/editor/blank-document.ts`).
- The Angular inputs `keywords` and `textBlocks` use a transform function (`keywordsOption`, `textBlocksOption`) that turns a short form into an options object.
- Layout caches are keyed by object identity, and the theme fonts feed `themeCacheMaterial`. A new theme part must give a new cache key.

## Goals / Non-Goals

**Goals:**

- One core op that applies, replaces, and removes a brand, with the D9 oracles green after save and open.
- An automatic apply at open that is not an undo step.
- A brand that the Angular adapter sets without new engine state in the component.

**Non-Goals:**

- First-page and even-page header variants (`w:titlePg`, `w:evenAndOddHeaders`). The brand writes only the `default` variant.
- Brand values for table styles, list styles, page size, or margins.
- A brand editor UI. The host defines the brands.
- A remote logo URL. The host gives bytes.
- The Vue and React adapters. They can use the same core command later.

## Decisions

### D1. One package-level op in the header and footer lifecycle lane

Add `{ op: 'applyDocumentBrand'; brand: PackageBrandWrite | null }` to `HeaderFooterLifecycleOp`. It writes the theme, `styles.xml`, the header and footer parts, the media, the relationships, and the content types in one pure package transform.

_Why:_ this lane already owns package undo units that create header parts and touch `settings.xml`. The watermark op is the closest model.

_Alternative:_ a sequence of tree ops (`createHeaderFooter`, `replaceStoryBlocks`, `insertDrawing`) plus new style ops. It gives several undo units, and no style op exists. Refused.

Put the work in new files, so no file passes its `max-lines` cap:

- `store/package/brand-validate.ts`: checks and clamps (D6).
- `store/package/brand-theme.ts`: creates or updates `a:clrScheme` and `a:fontScheme`, and the theme relationship and content type.
- `store/package/brand-styles.ts`: `w:docDefaults` run fonts and the five styles.
- `store/package/brand-furniture.ts`: the brand content control in the header and footer, the logo drawing, and the page fields.
- `store/package/brand-package.ts`: `applyPackageBrand(pkg, write)` that calls the four parts, and `readPackageBrandId(pkg)`.
- `editor/docx-editor-brand.ts`: `execApplyBrand`, the `applyBrand` command in `contracts/editor.ts`.

### D2. Write styles as literal values and as theme references

`w:rFonts` gets `w:ascii`, `w:hAnsi`, `w:cs`, and `w:eastAsia` with the brand names, and also `w:asciiTheme` and `w:hAnsiTheme` (`minorHAnsi` for the body, `majorHAnsi` for headings). The heading color gets `w:val` with the hex value and `w:themeColor="accent1"`.

_Why:_ `style-cascade.ts` resolves a theme reference through the theme part. Word prefers the theme attribute when both are present. The literal value is a fallback for readers that do not have the theme part. The values are the same, so both readers paint the same result.

### D3. Brand content control as the ownership mark

The brand content in each header and footer is one block `w:sdt` with `w:tag w:val="docx-brand:<id>"` and `w:alias` equal to the brand name. With `locked` not `false`, it gets `w:lock w:val="sdtContentLocked"`.

The header content control is the first block, and the footer content control is the last block. A replace finds each content control by its tag prefix and writes the new content in the same place. A remove deletes the content control. A header or footer that is then empty and was created by the brand stays, because the section references it, and an empty header has no visible result.

_Why:_ the tag survives save and open, so a replace works on a file from an earlier session. A paragraph style or a bookmark is easier for the user to break.

_Alternative:_ write the full header and replace all of it. Refused, because it deletes user content (see the spec scenario "User header content stays").

### D4. Logo as an inline drawing in a table-free paragraph

The logo is an inline `w:drawing` in the first paragraph of the header content control, and the paragraph alignment gives the placement. When the header has text lines and the placement is `header-left` or `header-right`, the text goes into the same paragraph after a right-aligned or left-aligned tab stop at the content width.

_Why:_ inline pictures already lay out and paint in headers, and a tab stop needs no table. An anchored picture needs wrap logic in the header band.

The media part name comes from the brand id and a content hash (`word/media/brand-<hash>.png`). Each header that shows the logo gets its own relationship to the same part.

### D5. Automatic apply before the engine starts

The Angular adapter applies the brand at open with a new pure core function `brandDocumentBytes(bytes, brand, policy)`. It reads the package, checks the policy (`'blank'` skips a package where `readPackageBrandId` finds a brand), runs `applyPackageBrand`, and writes the bytes. The engine then opens the result, so the apply is not an undo step and emits no `change`.

A change of `active` on an open document runs the `applyBrand` command, which is one undo step.

_Alternative:_ run the command after load and clear the history. Refused: no history clear API exists, and the `change` output would emit.

### D6. Validation at the command boundary

`brand-validate.ts` checks the brand before any write:

- Colors: `^[0-9A-Fa-f]{6}$`. Written in upper case.
- Font names: 1 to 31 characters (Word's limit), no control characters, no `;`, `{`, `}`, or `<`. They go into XML through the tree builder and never into CSS without the existing font escape.
- Logo: PNG (`89 50 4E 47`) or JPEG (`FF D8 FF`) magic bytes, at most 2 MB. Width and height finite and positive, clamped to the content width and to 200 pt high, with the aspect ratio kept.
- Text: at most 8 lines of 500 characters for each header and footer. Control characters are removed.
- Brand id: `^[a-z0-9-]{1,64}$`, because it goes into the tag.

A failed check returns `invalidArgs` with the field name in `reason`.

### D7. Angular shape

`packages/angular/src/lib/brand/` holds:

- `brand-options.ts`: `DocxBrand` re-export, `DocxEditorBrandOptions`, and `brandOption` (the input transform).
- `brand-state.ts`: a root service that resolves the active brand, runs the policy on the document input, and runs `applyBrand` when `active` changes.
- `brand-picker.component.ts`: a toolbar part for the new chrome slot `design.brand`, through `SHAPED_PARTS` in `toolbar/toolbar-parts.ts`.

`DocxEditorComponent` gets the `brand` input, the `brandApply` and `brandActiveChange` outputs, and `applyBrand(id)`. Font sources of the active brand merge into the `fonts` input value before the engine starts.

### D8. Example data

`examples/angular/src/app/brands/sample-brands.ts` defines three standards. The logos are small PNG files in `examples/angular/public/brands/`, read with `fetch` at start. The fonts are families that `packagedFonts()` already substitutes, so the font notice does not show.

## Risks / Trade-offs

- [The theme part changes the layout cache key of every block] → Expected. A brand apply is a full relayout, like a watermark change.
- [`sdtContentLocked` in a header is not enforced in the header and footer editing story] → Check the lock path in `surface-hf-editing.ts` first. If it is missing, add the check in the same change and add a spec scenario.
- [A document with its own theme loses its theme colors] → The brand replaces only the color and font schemes, not the format scheme. `'blank'` is the default policy, so an opened client file keeps its theme.
- [`brandDocumentBytes` parses and writes the package one more time at open] → The cost is one read and one write of the package. It happens only when the policy applies.
- [Word can ask to repair a file with a bad theme part] → The new theme part copies the full Office theme structure (`a:themeElements` with `a:fmtScheme`), and a manual Word check is a task.

## Migration Plan

The change adds API only. A host without the `brand` input sees no change. Rollback is the removal of the input and the command.
