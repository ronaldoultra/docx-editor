# Tasks

## 1. Library functions

- [ ] 1.1 Add `DocxSnippet`, `insertDocxSnippet`, and `insertDocxSnippetAtPoint` in `packages/angular/src/lib/snippets/snippet-insert.ts`, with `@public` TSDoc tags, and verify `bun run typecheck` passes
- [ ] 1.2 Export the three symbols from `packages/angular/src/public-api.ts` and verify `bun run check:angular-parity` reports the release tags
- [ ] 1.3 Add `packages/angular/src/lib/snippets/snippet-insert.spec.ts` covering: bold heading and paragraph land at the caret; one undo removes the snippet; suggesting mode lands a tracked insertion; viewing mode returns `false` with no change; a point outside the pages returns `false` with no change; a point inside a paragraph lands the snippet there; a header selection lands plain text; script, `onclick`, and a `javascript:` link do not reach the document. Verify with `node local/test-angular-quiet.mjs src/lib/snippets/snippet-insert.spec.ts`
- [ ] 1.4 Build the Angular package and refresh its API snapshot (`cd packages/angular && bun run build`, then `node scripts/api-extractor.mjs --package @docx-editor.dev/angular --local`), and verify the check without `--local` passes
- [ ] 1.5 Document the two functions in `packages/angular/README.md` with a short example, and verify the sample compiles as written

## 2. Example panel

- [ ] 2.1 Add `@angular/cdk` `~20.3.0` to `examples/angular/package.json`, run `bun install`, and verify `bun.lock` lists it
- [ ] 2.2 Add the two Portuguese snippets in `examples/angular/src/app/snippets/snippets.ts` ("Cláusula de confidencialidade" and "Bloco de assinatura") and verify they hold no i18n keys
- [ ] 2.3 Add `examples/angular/src/app/snippets/snippets-panel.component.ts` with a name filter, a `cdkDropList` with sorting disabled, `cdkDrag` items, a `cdkDragPreview`, click insertion, and `cdkDragEnded` insertion at `dropPoint`; mount it beside the editor in `app.component.ts`, and verify `bun run --cwd examples/angular typecheck` passes
- [ ] 2.4 Add a Playwright test in `examples/angular/e2e/` that clicks one snippet and drags the other onto the first page, then checks both texts and the bold heading; verify with `bun run test:e2e:angular` after an example build

## 3. Integration checks

- [ ] 3.1 Run `bun run lint`, `bun run typecheck`, `bun run test:angular`, `bun run api:check`, and `openspec validate angular-text-snippets --strict`, and verify all pass against the active baseline
