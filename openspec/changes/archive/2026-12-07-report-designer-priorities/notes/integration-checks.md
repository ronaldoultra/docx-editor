# Integration checks

Results of section 5 of `tasks.md`, recorded on 2026-12-07.

## 5.1 Repository checks

Each command ran on branch `angular-adapter` with the work of sections 1 to 4 in place.

| Command | Result |
| --- | --- |
| `bun run typecheck` | Passes for every package that declares the script. |
| `bun run lint` | 0 errors and 10 `no-unused-vars` warnings, all in files that this change does not touch. |
| `bun run build:packages` | Passes. The declaration build prints its known notes about private shared types (`DocumentThemeColorEntry`, `TableCommandPlan`, `TreeDocColorValue`, and six layout types). None of them comes from this change. |
| `bun run test:core` | 833 pass, 0 fail, across 60 files. |
| `bun run test:angular` | 106 spec files, 999 pass, 2 skipped, 0 fail. |

The baseline of the active change (`typed-ooxml-paragraph-editor/baseline.md`) records 0 failures. This run adds no failure and no lint error.

## 5.2 A designed report through Word

### Designed through the facade

A script designed a report through the designer facade only, over a real tree session with the "Sales by date" schema. It used these calls:

1. `insertListTable` for `formas`, with the columns `FORMA`, `QTD`, and `TOTAL` and a totals row that sums `QTD` and `TOTAL`.
2. `wrapTemplateMarker` for the block lists `dias` and `vendas`, and for a `dx:if` on `TOTAL`.
3. `retagTemplateMarker` with the comparison `<0`, which gives `dx:if:TOTAL<0`.
4. `insertTemplateMarker` for the fields `DTACOMP` and `NUMERO`, and for the day sum `dx:sum:vendas.TOTAL`.
5. `insertSystemField('now')` in the header.

The page fields need the mounted header and footer editor. The headless script has no such editor, so the source footer already held "Página `PAGE` de `NUMPAGES`" as complex fields.

The saved template has these tags: `dx:list:formas`, `dx:field:FORMA`, `dx:field:QTD`, `dx:field:TOTAL`, `dx:sum:formas.QTD`, `dx:sum:formas.TOTAL`, `dx:list:dias`, `dx:field:DTACOMP`, `dx:sum:vendas.TOTAL`, `dx:list:vendas`, `dx:field:NUMERO`, `dx:if:TOTAL<0`, and `dx:sys:now`. The table has `w:tblHeader`, and the footer has the `PAGE` and `NUMPAGES` fields.

- A save and reopen in the engine keeps every tag and field.
- Validation against the schema gives only `unused-field` warnings.
- The fill with the sample data, grouped by date, and the first sale made negative, succeeds with no warning. The day sums show R$ 272,30 and R$ 804,52, the totals row shows 9 and R$ 1.111,46, and the condition shows its text for the negative sale only.

### In Word

Word is not installed on the machine that ran the checks. The reviewer closed task 5.2 without a Word result in this record.

## 5.3 OpenSpec

`openspec validate report-designer-priorities --strict` reports that the change is valid.
