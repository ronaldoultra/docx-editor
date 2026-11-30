# Proposal

## Why

A host that writes documents for many clients must give each document the visual identity of its client: logo, colors, fonts, header, and footer. Today the user must set each item by hand in each document, so documents drift from the client standard.

The engine already creates header and footer parts (`createHeaderFooter`), writes story content (`replaceStoryBlocks`, `insertDrawing`), and reads the theme (`packageThemeRoot`). It has no write path for `word/theme/theme1.xml` or for `w:docDefaults` and the heading styles in `styles.xml`. The blank document (`packages/core/src/editor/blank-document.ts`) has no theme part and writes literal fonts and heading colors, so a theme write alone does not change what it paints.

## What Changes

- Add a host-defined brand standard (`DocxBrand`): an id, a name, colors (primary, secondary, accents, text, hyperlink), fonts (headings, body, optional font sources), an optional logo (PNG or JPEG bytes, size, placement, alternative text), and optional header and footer content (text lines, alignment, color, a rule, and a page number field).
- Add one engine command `applyBrand` over a new package-level op `applyDocumentBrand`. One undo unit writes:
  - the theme color scheme and font scheme, and creates `theme1.xml` when the package has none;
  - `w:docDefaults` run fonts, and the `Title`, `Heading1` to `Heading3`, and `Hyperlink` styles, as literal values and as theme references;
  - the brand content of the `default` header and footer of each section, inside one block content control with the tag `docx-brand:<id>`, with the logo as a media part.
- A new brand replaces only the content of an earlier brand content control. User content in the header and footer stays. `applyBrand` with `null` removes the brand content controls and keeps the theme and styles.
- The brand content controls are locked by default (`w:lock` `sdtContentLocked`), so the user cannot edit the client standard. A brand can set `locked: false`.
- Add a `brand` input on `<docx-editor>`, like `keywords` and `textBlocks`. It takes a `DocxBrand`, a `DocxBrand[]`, `DocxEditorBrandOptions`, or `false`. An `apply` policy (`'blank'` by default, `'open'`, or `'manual'`) sets when the brand applies automatically. The `active` field selects the brand. A change of `active` on an open document applies the new brand as one undo step.
- Add an optional brand picker control in the chrome, the `brandApply` and `brandActiveChange` outputs, and the `applyBrand(id)` method on `DocxEditorComponent`.
- The keywords pane finds placeholders such as `{{ cliente }}` in brand header and footer text. The text block box style controls list the brand colors first.
- Update `examples/angular` with three fictional client standards and a **Cliente** select. **Novo documento** opens with the selected standard.

## Capabilities

### New Capabilities

- `document-brand`: The engine command and package op that apply a host brand standard to a document (theme, default fonts, heading styles, header and footer content with a logo) as one undo unit, replace an earlier brand, remove it, and refuse values that are not valid.
- `angular-client-brand`: The `brand` input, apply policy, active brand, picker control, outputs, and method of `<docx-editor>`, and the three standards of the Angular example.

### Modified Capabilities

None.

## Impact

- **Code**: new files in `packages/core/src/store/package/` (brand theme, brand styles, brand furniture, op apply), `packages/core/src/editor/docx-editor-brand.ts`, the `applyBrand` command in `packages/core/src/contracts/editor.ts`, a new `packages/angular/src/lib/brand/` directory, the `brand` input on `packages/angular/src/lib/docx-editor.component.ts`, exports in `packages/angular/src/public-api.ts`, and `examples/angular/src/app/brands/`.
- **Public API**: `@docx-editor.dev/core` gains the `applyBrand` command, the `DocxBrand` types, and one `ChromeSlotId` for the picker. `@docx-editor.dev/angular` gains the `brand` input, outputs, method, and types. Both API snapshots change.
- **i18n**: new `brand.*` keys in `packages/core/src/i18n/en.json` and `pt-BR.json`.
- **Security**: brand values come from the host, but logo bytes, font names, and text still pass the same checks as file data.
- **Dependencies**: none.
- **Tests**: Angular specs in `packages/angular/src/lib/brand/` and a Playwright test `examples/angular/e2e/brand.e2e.ts`.
