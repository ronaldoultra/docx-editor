# docx-editor

A WYSIWYG DOCX editor for Angular.

## Setup

Use the Bun version in `.bun-version` and Node.js `^20.16.0 || >=22.3.0`. Run these commands from the repository root:

```bash
bun install
bun run build:packages
```

## Commands

| Command | What it does |
| --- | --- |
| `bun run dev` | Starts the Angular example at `http://localhost:4200/`. |
| `bun run build` | Builds the packages and the Angular example. |
| `bun run build:packages` | Builds `core` and `angular`. |
| `bun run typecheck` | Type-checks every workspace. |
| `bun run lint` | Runs oxlint and the line-cap checks. |
| `bun run format` | Formats the source files with Prettier. |
| `bun run test` | Runs the Bun test suite in parallel. |
| `bun run test:changed` | Runs only the tests that a change affects. |
| `bun run test:angular` | Runs the Angular specs. Run `build:packages` first. |
| `bun run test:e2e:angular` | Runs the Playwright tests. Build the example first. |
| `bun run api:check` | Checks the public API snapshots. |
| `bun run i18n:validate` | Checks the translation catalogs. |

Add `?zone` to the example URL to start it with zone.js.

## Use the component

Add the stylesheet to `angular.json`, or import it from your global stylesheet:

```css
@import '@docx-editor.dev/angular/styles.css';
```

Then add `<docx-editor>` to a component:

```ts
import { Component, signal, viewChild } from '@angular/core';
import { DocxEditorComponent } from '@docx-editor.dev/angular';

@Component({
  selector: 'app-root',
  imports: [DocxEditorComponent],
  template: `
    <input type="file" accept=".docx" (change)="open($event)" />
    <button type="button" (click)="save()">Save</button>
    <docx-editor [document]="bytes()" mode="edit" style="height: 80vh" />
  `,
})
export class AppComponent {
  protected readonly bytes = signal<ArrayBuffer | null>(null);
  private readonly editor = viewChild.required(DocxEditorComponent);

  protected async open(event: Event) {
    const file = (event.target as HTMLInputElement).files?.[0];
    if (file) this.bytes.set(await file.arrayBuffer());
  }

  protected async save() {
    const buffer = await this.editor().save();
    // Write `buffer` to a Blob and download it.
  }
}
```

The engine also needs `harfbuzz.wasm` served as an asset. For this step and the full API, see [`packages/angular/README.md`](packages/angular/README.md).

## License

See [`LICENSE`](LICENSE) and [`packages/core/licenses`](packages/core/licenses).
