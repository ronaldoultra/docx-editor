# @docx-editor.dev/angular

An Angular component for the `@docx-editor.dev/core` DOCX engine. The engine reads the file, lays out and paints the pages, handles text input, and writes the file again. The component owns only the DOM element and the engine lifetime.

The package has two levels:

- `<docx-editor>` is a packaged component for a page that needs only the pages.
- The composition API is a set of parts that you put together in your own layout. Use it to add your own controls.

The package has a title bar, a menu bar, a formatting toolbar, and a context menu. It has no dialogs yet. `<docx-editor>` shows the title bar, the menu bar, and the toolbar above the pages, in a `.docx-editor` wrapper that carries the color mode and the chrome direction. A right-click on the pages opens the context menu.

## Requirements

- Angular 19 or 20, with or without zone.js.
- `@docx-editor.dev/core` 2.39.
- `@angular/cdk` 19 or 20, for the drag-and-drop of the text-blocks pane.

## Install

```bash
npm install @docx-editor.dev/angular @docx-editor.dev/core @angular/cdk
```

## Add the styles

Add the package stylesheet to the `styles` array in `angular.json`, or import it from your global stylesheet:

```css
@import '@docx-editor.dev/angular/styles.css';
```

The stylesheet imports the engine stylesheet from `@docx-editor.dev/core`. Give `<docx-editor>` a height, because its pages scroll inside it.

## Serve the text shaper

The engine measures text with HarfBuzz, which it loads from `harfbuzz.wasm`. The Angular builder does not copy that file. Copy it with an `assets` entry in `angular.json`:

```json
{
  "glob": "harfbuzz.wasm",
  "input": "node_modules/@docx-editor.dev/core/dist",
  "output": "/"
}
```

Then set its URL before the first editor starts, for example in `main.ts`:

```ts
import { setHarfBuzzWasmUrl } from '@docx-editor.dev/core/layout';

setHarfBuzzWasmUrl(new URL('harfbuzz.wasm', document.baseURI));
```

## Use the component

The following component opens a file that the user selects, and downloads the edited file:

```ts
import { Component, signal, viewChild } from '@angular/core';
import { DocxEditorComponent } from '@docx-editor.dev/angular';

@Component({
  selector: 'app-root',
  imports: [DocxEditorComponent],
  template: `
    <input type="file" accept=".docx" (change)="open($event)" />
    <button type="button" (click)="download()">Save</button>
    <docx-editor [document]="bytes()" mode="edit" (change)="dirty.set(true)" />
  `,
})
export class AppComponent {
  protected readonly bytes = signal<ArrayBuffer | null>(null);
  protected readonly dirty = signal(false);
  private readonly editor = viewChild.required(DocxEditorComponent);

  protected async open(event: Event) {
    const file = (event.target as HTMLInputElement).files?.[0];
    if (file) this.bytes.set(await file.arrayBuffer());
  }

  protected async download() {
    const buffer = await this.editor().save();
    // Write `buffer` to a Blob and download it.
  }
}
```

## Compose your own editor

The composition API has three parts:

- `docxEditorRoot` is a directive. It creates one engine and provides it to the elements inside it. It renders no element, so you can put it on an `ng-container`.
- `<docx-editor-viewport>` is the scroll container of the pages. It is a named `region`.
- `<docx-editor-content>` is the element that the engine paints the pages into.

The following component puts a custom control above the pages:

```ts
import { Component, signal } from '@angular/core';
import {
  DocxEditorContentComponent,
  DocxEditorRootDirective,
  DocxEditorViewportComponent,
} from '@docx-editor.dev/angular';
import { BoldButtonComponent } from './bold-button.component';

@Component({
  selector: 'app-editor',
  imports: [
    DocxEditorRootDirective,
    DocxEditorViewportComponent,
    DocxEditorContentComponent,
    BoldButtonComponent,
  ],
  template: `
    <ng-container docxEditorRoot [document]="bytes()" mode="edit" (change)="dirty.set(true)">
      <app-bold-button />
      <docx-editor-viewport style="height: 80vh">
        <docx-editor-content />
      </docx-editor-viewport>
    </ng-container>
  `,
})
export class EditorComponent {
  protected readonly bytes = signal<ArrayBuffer | null>(null);
  protected readonly dirty = signal(false);
}
```

Two roots on one page have two independent engines. When Angular destroys the root, the root destroys its engine. When only `<docx-editor-content>` leaves the view, the engine keeps its document, undo history, and selection. A new content element attaches the engine again.

The root has these inputs and outputs:

| Member | Kind | Description |
| --- | --- | --- |
| `document` | input | The DOCX bytes. A new value opens the new document in the same engine. |
| `mode` | input | `'edit'`, `'view'`, or `'suggesting'`. Omit it to let the document's tracking setting select the mode. |
| `colorMode` | input | `'light'`, `'dark'`, or `'system'` for the chrome. The pages keep the look that Word gives them. |
| `locale` | input | The BCP-47 locale for dates and labels that the engine makes. |
| `translate` | input | A translation function for labels that the engine paints. Defaults to the active translations. |
| `author` | input | The author of later comments, replies, and tracked changes. |
| `tableInteractionLabel` | input | A function for the accessible names of the table furniture on the pages, such as the insert-row button. Defaults to `translate`, so the names follow the language. |
| `ready` | output | Emits once, when the first document is open. |
| `change` | output | Emits for each change that the engine commits. |

### Write a control

Controls read engine state through `inject…` functions. Call them in an injection context, such as a field initializer. Each function returns signals, so a template reads the state directly.

The following control toggles bold. Its enabled state comes from the engine, so it follows the editing mode and the selection:

```ts
import { Component } from '@angular/core';
import { injectEditorCommand } from '@docx-editor.dev/angular';

@Component({
  selector: 'app-bold-button',
  template: `
    <button
      type="button"
      [disabled]="!bold.isEnabled()"
      [attr.aria-pressed]="bold.isActive()"
      [title]="bold.disabledReason() ?? ''"
      (mousedown)="$event.preventDefault()"
      (click)="bold.execute()"
    >
      Bold
    </button>
  `,
})
export class BoldButtonComponent {
  protected readonly bold = injectEditorCommand('text.bold');
}
```

The control prevents the default `mousedown` action, so the press does not move the caret out of the pages.

The state functions are:

| Function | Returns |
| --- | --- |
| `injectEditorState(selector, isEqual?)` | A signal of one value from the engine snapshot. It notifies only when `isEqual` says that the value changed. |
| `injectEditorCommand(target)` | The enabled, active, and disabled-reason signals of a chrome slot or an engine command, and `execute`. |
| `injectEditorValueCommand(slotId)` | The current value and options of a value slot, such as `font.size`, and `execute(value)`. |
| `injectEditorEvent(event, handler)` | Nothing. It listens to an engine event until Angular destroys the caller. |
| `injectHistoryGroup(options)` | A binding that makes a run of changes from one control one undo step. |
| `injectDocxEditor()` | A signal of the engine instance, or `null`. |
| `injectEditorCaret()` | A signal of the current caret position (`blockId`, `offset`), or `null`. |
| `injectEditorHostDocument()` | A signal of the document that the pages are in. Use it in place of the global `document`. |
| `injectScopedChromeAnchor(chrome, findAnchor, placement)` | A style-map signal that positions custom contextual chrome beside a painted story. |

All signals under one root share one set of engine listeners. They read the snapshot after the engine publishes its layout. Outside a root, they read the engine's empty values, and commands are disabled.

### Translate the chrome

The chrome uses the Portuguese (Brazil) strings from `@docx-editor.dev/core/i18n` by default. Keys that the Portuguese catalog does not have fall back to English. To use another catalog, add `provideDocxEditorI18n()` to the providers of a component:

```ts
import { en } from '@docx-editor.dev/core/i18n';
import { provideDocxEditorI18n } from '@docx-editor.dev/angular';

@Component({ providers: [provideDocxEditorI18n(en)], … })
```

To change the catalog at run time, use the `docxEditorI18n` directive on an element around the root. Missing keys fall back to the outer provider, then to Portuguese (Brazil), then to English. The `docxEditorDir` input sets the direction of the chrome:

```html
<section [docxEditorI18n]="catalog()" docxEditorDir="rtl">
  <ng-container docxEditorRoot [document]="bytes()">…</ng-container>
</section>
```

In your own controls, `injectTranslation()` returns the `t`, `lang`, and `dir` signals of the active catalog. `injectChromeTranslate(overrides?)` returns a signal of a lookup function that checks `overrides` first and falls back to `injectTranslation().t`.

### Match the color mode

The viewport carries the `docx-editor` scope class, and the `dark` class under a dark root. A part that you build outside the viewport reads the same classes from `injectScopeClassName()`. `injectEditorColorMode()` returns the resolved `'light'` or `'dark'` theme.

### Move the editor to another window

`<docx-editor-window>` shows its panel in a pop-out window while `open` is `true`, and in place otherwise. Give the panel as an `ng-template`. The root stays in your window, so the editor keeps its document, undo history, and selection when it moves. When the user closes the window, the panel comes back, and the component emits `openChange` with `false`.

The following template adds a button that moves the pages to a pop-out window:

```html
<ng-container docxEditorRoot [document]="bytes()">
  <button type="button" (click)="popped.set(!popped())">Pop out</button>
  <docx-editor-window [(open)]="popped">
    <ng-template>
      <docx-editor-viewport><docx-editor-content /></docx-editor-viewport>
    </ng-template>
  </docx-editor-window>
</ng-container>
```

## Add the toolbar

`fieldset[docxEditorToolbar]` is the formatting toolbar. Put it inside an editor root. It renders the engine's default groups and controls in registry order, and each control carries its slot id, such as `text.bold`, in `data-slot`. The engine decides whether a control is enabled. A disabled control shows the localized engine reason as its title.

The following template puts the toolbar above the pages:

```html
<ng-container docxEditorRoot [document]="bytes()">
  <fieldset docxEditorToolbar></fieldset>
  <docx-editor-viewport style="height: 80vh">
    <docx-editor-content />
  </docx-editor-viewport>
</ng-container>
```

When the bar has no room, controls leave from the end of the groups in collapse order, into a "⋯" panel. Set `[overflow]="false"` to let the bar wrap instead.

The toolbar has these inputs:

| Input | Description |
| --- | --- |
| `preset` | `true` (default) renders the default arrangement. `false` renders only your content. |
| `overflow` | `true` (default) collapses the controls that do not fit into the "⋯" panel. |
| `t` | A function that returns your own label for a key, or `undefined` to use the active catalog. |

### Change the default controls

Put `ng-template` elements inside the toolbar to change the default arrangement. You do not copy the arrangement.

- `<ng-template docxSlot="text.bold">` replaces one control in its place. `[docxSlotOverflow]` gives the content of its "⋯" panel row.
- `<ng-template docxSlot="text.strike" docxSlotHidden />` removes one control.
- `<ng-template docxToolbarGroup="mine" label="Mine">` adds a group of your own. It is measured with the other groups and collapses into a labeled section of the "⋯" panel. `priority`, `pinned`, and `after` place it.
- `<ng-template docxToolbarGroup="font">` adds content to a built-in group. `hidden` removes the group.

Other content of the toolbar renders after the groups, in a block that does not collapse.

The following toolbar replaces the bold control, removes strikethrough, and adds a group with a host action:

```html
<fieldset docxEditorToolbar>
  <ng-template docxSlot="text.bold">
    <button docxToolbarButton="text.bold" class="my-bold"></button>
  </ng-template>
  <ng-template docxSlot="text.strike" docxSlotHidden />
  <ng-template docxToolbarGroup="review-nav" label="Review" [priority]="15">
    <button docxToolbarAction label="Next change" (select)="next()">
      <svg [docxChromeIcon]="nextIcon"></svg>
    </button>
  </ng-template>
</fieldset>
```

In the "⋯" panel, a `docxToolbarAction` button renders as a panel row with its icon and label.

### Toolbar parts

Each part is a standalone component that you can also place yourself, for example in a toolbar with `[preset]="false"`:

| Part | Slot |
| --- | --- |
| `button[docxToolbarButton]` | Any command slot, such as `history.undo`, `text.bold`, `list.bullet`, `text.link`, or `direction.rtl`. |
| `button[docxToolbarAction]` | Your own action, with `label` and a `select` output. |
| `div[docxToolbarSeparator]` | A separator. |
| `div[docxToolbarFontFamily]` | `font.family` |
| `span[docxToolbarFontSize]` | `font.size` |
| `div[docxToolbarParagraphStyle]` | `styles.style` |
| `span[docxToolbarZoom]` | `zoom.level` |
| `div[docxToolbarFontColor]`, `div[docxToolbarHighlight]` | `text.color`, `text.highlight` |
| `div[docxToolbarAlignment]` | The alignment dropdown. |
| `span[docxToolbarLineSpacing]` | `list.lineSpacing` |
| `div[docxToolbarEditingMode]` | `review.editingMode` |
| `docx-toolbar-add-comment` | `review.addComment`. Renders only while a review rail is mounted. |
| `span[docxToolbarTableInsert]` | `table.insert` |
| `button[docxToolbarImageInsert]` | `image.insert` |
| `button[docxToolbarImageProperties]`, `div[docxToolbarImageWrap]`, `div[docxToolbarImageAltText]` | `image.properties`, `image.wrap`, `image.altText`. They act on the selected picture. |
| `div[docxToolbarChartInsert]` | `insert.chart` |
| `div[docxToolbarTableBorderTarget]`, `div[docxToolbarTableBorderStyle]`, `div[docxToolbarTableBorderWidth]`, `div[docxToolbarTableBorderColor]`, `div[docxToolbarTableCellFill]` | The table border and fill slots. They render only while the selection is in a table. |

To build a picker of your own, read its state with `injectFontFamily`, `injectParagraphStyle`, or `injectZoom`, and replace the slot with `docxSlot`.

## Add the menu bar and the context menu

`div[docxEditorMenu]` is the menu bar. Put it inside an editor root. It renders the engine's menus (`CHROME_MENUS`): File, Format, Insert, Review, and Help. Each menu carries its id in `data-menu`, and each row carries its slot id in `data-slot`. When the menus do not fit on one line, the menus at the end move into one "⋯" menu.

`div[docxEditorContextMenu]` is the menu that a right-click on the pages opens. Put it inside `<docx-editor-viewport>`. It holds the clipboard, format painter, delete, select all, and link rows. In a table, it adds the table rows. On a table of contents, it adds the table of contents rows. Each row asks the engine whether it is enabled.

The following template adds both menus:

```html
<ng-container docxEditorRoot [document]="bytes()">
  <div docxEditorMenu fileName="Report" [saveHandler]="save"></div>
  <fieldset docxEditorToolbar></fieldset>
  <docx-editor-viewport>
    <docx-editor-content />
    <div docxEditorContextMenu (openChange)="menuOpen.set($event)"></div>
  </docx-editor-viewport>
</ng-container>
```

File > Open and Ctrl+O open a file picker. File > Save and Ctrl+S download the document. Set `openHandler` or `saveHandler` to replace them.

### Change the default menus

Put `docx-menu` elements inside the menu bar to change its menus:

- `<docx-menu menu="file">` replaces the File menu in its place. Write the id as a plain attribute, so that the bar can put the menu in its place.
- `<docx-menu menu="review" hidden />` removes the Review menu.
- `<docx-menu menu="tools" label="Tools">` adds a menu after the registry menus.

The following template adds a Tools menu with one row:

```html
<div docxEditorMenu>
  <docx-menu menu="tools" label="Tools">
    <button docxMenuRow="tools.count" (activate)="countWords()">Count words</button>
  </docx-menu>
</div>
```

Inside a menu, use `docx-menu-item` with a `slotId` for a registry row, `docx-menu-submenu` for a submenu, `button[docxMenuRow]` for your own row, `div[docxMenuSeparator]`, and `div[docxMenuGroup]`. `ng-template[docxSlot]` replaces one registry row. With `[preset]="false"`, the bar renders only your content.

### Change the context menu rows

Put content inside the context menu to change its rows:

- `<ng-template docxContextMenuRow="edit.cut">` replaces one row. `docxContextMenuRowHidden` removes it.
- `ng-template[docxSlot]` does the same for a chrome slot row, such as `text.link`.
- `docx-context-menu-start` holds rows that go above the packaged rows.
- `docx-context-menu-item` and other content go after the packaged rows.

The following template adds a row at the end:

```html
<div docxEditorContextMenu>
  <docx-context-menu-item label="Look up" (activate)="lookUp()" />
</div>
```

With `[preset]="false"`, the menu holds only your content. With `disabled`, a right-click shows the browser's menu.

## Add popups and dialogs

The popup registry names the component that the editor renders for each popup and dialog, by id. Provide it with `provideDocxEditorPopups` for each editor below the provider, or set it on one root with the `popups` input. An entry of the `popups` input replaces the same provided entry. The following provider replaces the hyperlink popup and turns off the equation popup:

```ts
import { provideDocxEditorPopups } from '@docx-editor.dev/angular';

providers: [provideDocxEditorPopups({ hyperlink: MyLinkPopupComponent, equation: false })];
```

Each entry is one of these values:

- A standalone component. The editor renders it inside the content and sets the inputs that it declares, such as `session` or `closeHandler`.
- An object with `component` and static `inputs`. The editor's own inputs win a collision.
- `false`, which turns the popup off.

An omitted entry keeps the default: a packaged dialog, such as `<docx-editor-paragraph-dialog>`, or the engine's own UI. A popup component reads the editor with `injectDocxEditor()`. A new registry object with the same component keeps the rendered instance. A new session renders a new instance, so no draft of the earlier session stays.

In a composed editor, put a nonmodal popup, such as `<docx-editor-hyperlink>`, inside `<docx-editor-viewport>`, or name it in the registry.

## Add the navigation pane

`<docx-editor-navigation>` is the pane beside the pages. It has three tabs: Headings, Find, and Go to for bookmarks. Put it inside `<docx-editor-viewport>`, before or after the content. The pane opens beside the page and moves the page only when the left gutter is too narrow. On a narrow viewport, it covers the page.

The following template adds the pane and controls its open state:

```html
<docx-editor-viewport>
  <docx-editor-navigation [(open)]="navigationOpen" />
  <docx-editor-content />
</docx-editor-viewport>
```

While focus is in the editor, Ctrl+F (Cmd+F on macOS) opens the Find tab, and Ctrl+G (Cmd+Option+G on macOS) opens the Go to tab. Set `[findShortcut]="false"` or `[goToShortcut]="false"` to leave a shortcut to the browser. Without `[(open)]` and `[(tab)]`, the pane keeps its own state. Use `defaultOpen` and `defaultTab` to set the state at the start.

Content replaces the packaged parts: `div[docxNavigationHeader]`, `div[docxNavigationTabs]`, `div[docxNavigationHeadings]`, `div[docxNavigationFind]`, and `div[docxNavigationGoTo]`. To build a pane of your own, use these functions in an injection context:

- `injectNavigationPane` gives the open state, the tab, and the shift that moves the page clear of the pane.
- `injectNavigationShift` gives the live inline-start padding, in px, that keeps pages clear of an open pane.
- `injectDocumentSearch` gives the search of the root. The Find tab uses the same search.
- `injectGoToBookmark` filters the bookmarks by name and jumps to one.
- `injectDocumentOutline` gives the headings and puts the caret at a heading.
- `injectHighlights` marks text ranges as a named set, and `injectHighlightAt` gives the highlight under the pointer.

`<docx-editor-document-outline>` is a smaller headings list without tabs. Put it inside an editor root.

## Add text blocks

Text blocks are pieces of text that your application owns, such as form sections or standard clauses. The text-blocks pane shows them as cards. The user drags a card onto a page, or clicks a card to insert it at the caret. Enter and Space on a focused card also insert it. The pane uses Angular CDK drag-and-drop.

Pass the blocks to `<docx-editor>` with the `textBlocks` input. The following component loads the blocks, lets the user create blocks in the pane, stores each new block, and logs refused insertions:

```ts
import { Component, signal } from '@angular/core';
import {
  DocxEditorComponent,
  type DocxTextBlock,
  type DocxTextBlockInsertEvent,
} from '@docx-editor.dev/angular';

@Component({
  selector: 'app-contract-editor',
  imports: [DocxEditorComponent],
  template: `
    <docx-editor
      [document]="bytes()"
      [textBlocks]="{ blocks: blocks(), defaultOpen: true, creatable: true }"
      (textBlockCreate)="onCreate($event)"
      (textBlockInsert)="onInsert($event)"
    />
  `,
})
export class ContractEditorComponent {
  readonly bytes = signal<Uint8Array | null>(null);
  readonly blocks = signal<readonly DocxTextBlock[]>([
    { id: 'client', name: 'Client details', text: 'Name:\nTax ID:' },
    { id: 'clause', name: 'Standard clause', text: 'The parties agree.' },
  ]);

  onCreate(block: DocxTextBlock): void {
    // Store the block in your back end here.
    console.info(`${block.name} was created`);
  }

  onInsert(event: DocxTextBlockInsertEvent): void {
    if (!event.result.ok)
      console.warn(`${event.block.name} was not inserted: ${event.result.reason}`);
  }
}
```

With `creatable` set to `true`, the pane shows two buttons under the cards: **New block** and **Create from selection**. **Create from selection** creates a block from the selected text, with a numbered default name. **New block** opens a form with a **Block name** field, a **Text** field, a **Cancel** button, and an **Add block** button. **Add block**, or Ctrl+Enter in the text, creates a block from the name and the text and closes the form. **Cancel**, or Escape, closes the form and clears it. Each new block gets a new `id` and the translated `textBlocks.create.category` category.

The pane keeps each new block and shows it after `blocks`. It also calls `onBlockCreate` and emits `textBlockCreate`, so you can store the block. When you pass the block back in `blocks`, the pane shows it once: a block of `blocks` replaces a created block with the same `id`. The created blocks stay only while the pane exists.

To create a block from your own control, call `captureTextBlockFromSelection(name)` on `<docx-editor>`. Add the block to `blocks`.

`captureTextBlockFromSelection` and **Create from selection** read the selection as plain `text`. The block has no `html`, so the capture does not keep bold, italic, color, or other formatting. The public editor contract gives no HTML form of the selection. To store a formatted block, write its `html` in your application.

A new `blocks` array updates the cards. The engine, the document, and the undo history stay. Without `textBlocks`, or with `false`, the editor shows no pane. An array shows the pane with its defaults. A `DocxEditorTextBlocksOptions` object also sets `title`, `side`, `paneWidth`, `searchable`, `toggle`, the open state, the insertion mode, the text box style, `creatable`, and the `onOpenChange`, `onInsertModeChange`, `onInsert`, and `onBlockCreate` callbacks.

The pane has an **Insert as** switch with two `DocxTextBlockInsertMode` values:

- `'text'` (default) inserts the block at the drop point or at the caret. The insertion is one undo step. A table cell is a valid target.
- `'textbox'` inserts a floating text box anchored to the target paragraph, with the block in it. From a click, the text box starts at the left edge of the column and the top of the paragraph. From a drop, it goes where its outline showed during the drag. It takes the size of its text. The insertion is five undo steps. See [Size of the text box](#size-of-the-text-box), [Style the text box](#style-the-text-box), and [Snap and alignment guides](#snap-and-alignment-guides).

A block without `html` inserts its plain `text`. The text takes the formatting of the target paragraph, and each `\n` starts a new paragraph. Markup in `text` stays literal text, so `text` cannot add HTML, scripts, or links to the document. To keep formatting, see [Add formatted text blocks](#add-formatted-text-blocks). Set `defaultInsertMode` for the first mode, or bind `insertMode` to control it. Set `insertModeToggle` to `false` to hide the switch.

While the user drags a card, the pane checks the target under the pointer and does not move the caret. An invalid target shows its reason on the drag preview. Over a closed header or footer, or over a table in text box mode, the pane also outlines that region. A drop on an invalid target changes nothing, and the caret stays where it was. The reasons are `DocxTextBlockDropReason` values:

| Reason           | When                                                                     |
| ---------------- | ------------------------------------------------------------------------ |
| `outsidePage`    | The pointer is not over a page, or it is over a closed header or footer. |
| `readOnly`       | The editor is in `'view'` mode.                                          |
| `suggestingMode` | Text box mode, while the editor is in `'suggesting'` mode.               |
| `nonBodyStory`   | Text box mode, while the user edits a header, a footer, or a note.       |
| `insideTable`    | Text box mode, over a table.                                             |

Each insertion, from a card or from a method, emits `textBlockInsert` with the block, the mode, the result, and the drop point for a drop. `insertTextBlock` and `insertTextBlockAtPoint` take the mode as their last argument, and use `'text'` without it.

### Add formatted text blocks

To keep bold, italic, underline, color, font, size, lists, or several paragraphs, give the block an `html` field. Keep `text` as the plain form of the same content. The pane filter matches `text`, and the engine uses `text` when `html` gives no content.

The following block inserts a bold label, a red word, and an italic paragraph:

```ts
const notice: DocxTextBlock = {
  id: 'notice',
  name: 'Notice',
  text: 'Note: fill in every field.\nFields with * are required.',
  html:
    '<p><b>Note:</b> fill in <span style="color:#C00000">every</span> field.</p>' +
    '<p><i>Fields with * are required.</i></p>',
};
```

A block with `html` enters the document through the engine `paste` command, the same path as a paste from the clipboard. Note the following:

- The engine sanitizes `html` as it sanitizes any pasted HTML. Scripts, event handlers, `javascript:` and `data:` links, and remote images and styles do not reach the document.
- The pane never renders `html`. The default card shows `description` or `text`. In a custom `docxTextBlockCard` template, do not bind `html` to `[innerHTML]`.
- In `'text'` mode the block keeps its formatting, in one undo step.
- In `'textbox'` mode the block arrives as its plain `text`, with its paragraphs but without run formatting. The engine keeps HTML formatting only in the body of the document.
- When the engine refuses the HTML, for example with `unsupported-content`, the document does not change, the caret goes back, and `(textBlockInsert)` reports the reason.

### Size of the text box

In `'textbox'` mode, the text box takes the size of its text, as Word's **Resize shape to fit text** does:

- The width is the longest line of the block, plus the inner margins of the box. For several paragraphs, the widest paragraph sets the width.
- The width is at most half the width of the page. A longer line wraps at that width.
- The height is the height of the text. When you type in the box, the height follows the text, and the width stays the same.
- A box that passes the bottom of the page moves up onto the page.
- A block without `text` or `html` keeps the default size of an empty text box.

The engine command `fitTextBoxToText` does the fit, so the fit is one undo step. If the engine refuses the fit, the text stays and the box keeps its starting size. The **Text box** button of the toolbar does not fit its box.

### Style the text box

In `'textbox'` mode you can set the fill and the outline of the new text box with a `DocxTextBlockBoxStyle`. Set a default for the pane with `textBoxStyle`, and set the style of one block with `boxStyle`. Each field of `boxStyle` replaces the same field of `textBoxStyle`. `'text'` mode ignores both.

The following options give every text box a light fill and a blue outline, and give one block a green dashed outline:

```ts
const options: DocxEditorTextBlocksOptions = {
  blocks: [
    { id: 'name', name: 'Name', text: 'Name:' },
    {
      id: 'note',
      name: 'Note',
      text: 'Note:',
      boxStyle: { outline: { color: '00B050', widthPt: 2, dash: 'dash' } },
    },
  ],
  textBoxStyle: {
    fill: { color: 'FFF2CC' },
    outline: { color: '1F3864', widthPt: 1.5 },
  },
};
```

The style takes the values of the engine `setShapeFill` and `setShapeOutline` commands:

| Field | Values |
| --- | --- |
| `fill.color` | `RRGGBB`, `#RRGGBB`, or a theme color such as `{ theme: 'accent1', shift: 40 }`. |
| `fill.transparency` | From 0 (opaque) to 1 (clear). |
| `fill.visible` | `false` gives the box no fill. |
| `outline.color` | The same values as `fill.color`. |
| `outline.widthPt` | From 0.25 to 1584 points. |
| `outline.dash` | A preset such as `'solid'`, `'dash'`, `'dot'`, or `'sysDot'`. |
| `outline.visible` | `false` hides the outline. |

Note the following:

- Without `fill`, the box is transparent. Without `outline`, the box has no outline. In a section that sets a value, a field that you leave out keeps the engine default: a white fill or a 1 pt black outline.
- A value that is not valid is skipped. The style never refuses the insertion of the text.
- Text box mode is five undo steps: the box, the text, the fit, the fill, and the outline.
- After the style, the caret goes back into the text box, so the user can type there.

To let the user pick the default style, set `textBoxStyleControls` to `true`. In text box mode, the pane then shows a **Fill** switch with a color, and an **Outline** switch with a color and a width in points. The controls start from `textBoxStyle` and change the default for the next text boxes. Each change calls `onTextBoxStyleChange` with the new style, or emits `textBoxStyleChange` on `<docx-editor-text-blocks>`. A new `textBoxStyle` replaces the pick. The `boxStyle` of a block stays over the pick.

### Snap and alignment guides

When the user moves a floating box, or drags a card in `'textbox'` mode, the box snaps to near targets, and guide lines show why. The targets are the tops and bottoms of text lines, the edges and centers of the other floating boxes, the page and margin edges, the page center, and the drawing grid that the document sets. During a card drag, a dashed outline shows the box that the drop makes.

Hold Alt during the drag to place the box exactly at the pointer, with no guides.

A box from a drop anchors to the margin on both axes, so it keeps its place on the page when the text above it changes. A moved box keeps the anchoring of the file. On an axis where the file aligns the box, for example centered, the move does not snap.

Set the `snap` input of `<docx-editor>` to change the targets. `false` turns snapping off, and `true` or no value uses the defaults. The following editor also snaps to a grid of 12 columns with a 12 pt gutter:

```html
<docx-editor [document]="bytes()" [snap]="{ columnGrid: { columns: 12, gutterPt: 12 } }" />
```

A `DocxEditorSnapOptions` object takes these fields. A field that you leave out keeps its default.

| Field | Default | What |
| --- | --- | --- |
| `lines` | `true` | Snap to the tops and bottoms of text lines. |
| `objects` | `true` | Snap to the edges and centers of the other floating boxes. |
| `page` | `true` | Snap to the page edges, the margin edges, the page center, and the column edges. |
| `drawingGrid` | `true` | Snap to the drawing grid in the `settings.xml` part of the document. |
| `columnGrid` | `null` | A grid of `columns` (1–24) with `gutterPt` (0–72) between them over the margin box. Add `rowPitchPt` for row lines. |
| `thresholdPx` | `6` | The largest snap distance, in CSS pixels. It stays the same at each zoom. |

The grids are not painted and are not saved. The guides are not printed or saved.

To use other options for card drops, set `snap` in `DocxEditorTextBlocksOptions`, or bind `snap` on `<docx-editor-text-blocks>`. Without it, the pane uses the `snap` input of the editor. In an editor of your own, set `snap` on the element with `docxEditorRoot`.

### Compose the text-blocks pane

In an editor of your own, put `<docx-editor-text-blocks>` inside `<docx-editor-viewport>`, beside the content. Without `[(open)]`, the pane keeps its own open state. Set `creatable` to show the **New block** form, and listen to `blockCreate` to store each new block. To replace the content of each card, put an `<ng-template docxTextBlockCard>` inside the pane. The pane keeps the drag-and-drop, the insertion, and the invalid-target feedback around your template:

```html
<docx-editor-viewport>
  <docx-editor-content />
  <docx-editor-text-blocks [blocks]="blocks()" [(open)]="blocksOpen" (insert)="onInsert($event)">
    <ng-template docxTextBlockCard let-block>
      <strong>{{ block.name }}</strong>
    </ng-template>
  </docx-editor-text-blocks>
</docx-editor-viewport>
```

To insert blocks from a user interface of your own, call these functions with the engine `Editor`:

- `insertDocxTextBlock` inserts a block at the selection.
- `insertDocxTextBlockAtPoint` inserts a block at client pixels. On a refusal, the document and the selection do not change. In `'textbox'` mode, an optional `DocxTextBlockBoxPosition` after the style puts the box at that place, in points from the margin box, anchored to the margin.
- `evaluateTextBlockDropTarget` checks a point without moving the caret, and gives the reason and the region to outline for an invalid target.

Each function takes an optional `DocxTextBlockInsertMode` after its other arguments. Without it, the mode is `'text'`. `insertDocxTextBlock` and `insertDocxTextBlockAtPoint` then take an optional `DocxTextBlockBoxStyle`, the default style of the text box. Bind `textBoxStyle` on `<docx-editor-text-blocks>` for the same default in the pane.

`<docx-editor-text-block-drop-overlay>` draws the outline and the reason for a `DocxTextBlockDropTarget`.

## Add pictures, charts, and shapes

The toolbar parts for pictures insert a picture, set its wrap and alt text, and open its properties dialog. Insert > Picture and Insert > Chart in the menu bar do the same work. `div[docxToolbarChartInsert]` is the Insert chart part for a toolbar of your own. It opens a menu of chart types. A pick inserts the chart at the caret and selects it.

`aside[docxEditorSidePanel]` is the panel beside the pages for the selected object. It shows the Chart pane for a chart and the Format shape pane for a shape. Each change in a pane is one undo step. Insert > Chart opens the panel without the focus. Edit chart and Format shape move the focus into the pane.

The panel is not in `<docx-editor>`. Put it inside an editor root and show it when the editor asks for a pane. The following component opens the panel on a request:

```ts
readonly panelOpen = signal(false);

constructor() {
  injectPaneRequest(() => this.panelOpen.set(true), { panes: ['chart', 'shape'] });
}
```

The following template shows the panel next to the pages:

```html
@if (panelOpen()) {
<aside docxEditorSidePanel closable (closeRequest)="panelOpen.set(false)"></aside>
}
```

Without a pane listener or a mounted panel, the editor hides Edit chart and Format shape, because the request has nowhere to go.

The pages draw a chart only when a chart renderer is installed. This package has none yet, so each chart shows as a placeholder. Until then, the editor hides Insert > Chart, the Insert chart part, and Edit chart. `chartsRenderable()` tells you if a renderer is installed.

Content of the panel replaces the packaged panes. Use `div[docxEditorChartPane]`, `div[docxEditorShapePane]`, `docx-editor-pane-sections`, or single parts, such as `<docx-chart-type>` and `<docx-shape-fill>`. `injectSelectedChart` and `injectSelectedShape` give the selected object and its commands.

## Edit headers and footers

A double-click on a header or footer opens it for editing. `<docx-editor-header-footer-chrome>` is the bar on the open region. It shows the region name, such as **First page header**, and **Same as previous** when the section inherits the part from the section before it. Its **Options** menu does these tasks:

- Insert the page number, the page count, the section page count, or "Page X of Y".
- Set a different first page, and different odd and even pages.
- Link the part to the previous section, or unlink it.
- Set the header and footer distances from the page edge, in inches.
- Remove the header or footer, and close the region.

The bar shows only while a header or footer is open, and it follows the painted region. The packaged `<docx-editor>` shows it with its chrome. In a composed editor, put it inside `<docx-editor-viewport>`, as the following template shows:

```html
<docx-editor-viewport>
  <docx-editor-header-footer-chrome />
  <docx-editor-content />
</docx-editor-viewport>
```

To build a bar of your own, call `injectHeaderFooterState()` in an injection context. It gives the open region, its variant, and the section options. `editing` is `null` while the caret is in the body.

## Edit footnotes and endnotes

`<docx-editor-notes-chrome>` adds the note tools to the pages:

- A click on a note reference mark opens its note. The bar on the open note shows its name, such as **Footnote 1**. Its **Options** menu opens the note properties and closes the note.
- A hover on a reference mark shows the note text in `<docx-editor-note-preview>`.
- A right-click on a reference mark, or on a note that is not open, shows `<docx-editor-notes-context-menu>`. It deletes the note, converts it, converts all notes of its kind, and opens the note properties. A right-click in the open note shows the document menu.
- `<docx-editor-note-properties-dialog>` sets the number format, the restart rule, and the position of footnotes and endnotes, for the whole document or for the caret section.

The packaged `<docx-editor>` shows the note chrome with its chrome. In a composed editor, put it inside `<docx-editor-viewport>`, as the following template shows:

```html
<docx-editor-viewport>
  <docx-editor-notes-chrome />
  <docx-editor-content />
</docx-editor-viewport>
```

The popup registry entries `notePreview`, `notesContextMenu`, and `noteProperties` replace the packaged parts. Each entry gets the inputs of the part that it replaces. `false` turns a part off. `injectNoteScopeState()` gives the open note, and `injectNotePropertiesState()` gives the note numbering of the caret section.

## Edit content controls

The **Content control properties** toolbar button opens `<docx-editor-content-control>`. This inspector shows the alias, tag, type, lock, placeholder, and binding of the control at the caret. Its **Remove** action removes the control and keeps its content. Escape, a press outside, or a caret that leaves the control closes it.

The packaged `<docx-editor>` renders the inspector as the `contentControl` popup. In a composed editor, put it inside `<docx-editor-viewport>`. `injectContentControl()` gives the same state to your own controls: the control at the caret, the show-all and form-fill toggles, and the inspector.

The engine paints its own value pickers for drop-down lists, combo boxes, dates, and galleries. To render them in Angular, name `DocxEditorContentControlWidgetComponent` as the `contentControlWidget` popup entry, as the following example shows:

```ts
providers: [
  provideDocxEditorPopups({ contentControlWidget: DocxEditorContentControlWidgetComponent }),
];
```

The component renders the same arrangement as the engine, from the same stylesheet classes. Restyle or replace one part with a `docxContentControlWidgetPart` template, as the following template shows:

```html
<docx-editor-content-control-widget [session]="session()">
  <ng-template docxContentControlWidgetPart="list" className="brand-list" keepContent />
  <ng-template docxContentControlWidgetPart="cancel" asChild>
    <a href="#close" docxContentControlWidgetCancel>Close</a>
  </ng-template>
</docx-editor-content-control-widget>
```

With `[preset]="false"`, only your content renders. Compose it from `<docx-editor-content-control-widget-part name="…">`, the `docxContentControlWidget*` wiring directives, and `injectContentControlWidget()`. Name the same component as the `contentControlCheckbox` or `contentControlPicture` entry to handle checkbox and picture presses: without your content, it toggles a checkbox at once and opens the file dialog for a picture.

## Replace keyword placeholders

A template can hold keyword placeholders, such as `{{ person }}` or `{{person}}`. Five functions find them, replace them with values, put them back, and insert new ones:

- `findDocxKeywords(editor)` returns each placeholder of the body, tables, content controls, headers, footers, notes, and supported text boxes. A placeholder that Word splits across runs counts as one.
- `replaceDocxKeywords(editor, values)` replaces each placeholder that has a value, in one undo step. Each value takes the formatting of the first character of its placeholder.
- `restoreDocxKeywords(editor, applied)` puts the placeholders of a replacement back over their values, in one undo step.
- `insertDocxKeyword(editor, key)` inserts a placeholder, such as `{{ person }}`, at the selection.
- `injectDocxKeywords()` gives the placeholders of an editor root as signals.

The following component replaces `{{ person }}` with `JOÃO` in the packaged editor:

```ts
import { Component, signal, viewChild } from '@angular/core';
import { DocxEditorComponent, replaceDocxKeywords } from '@docx-editor.dev/angular';

@Component({
  selector: 'app-letter-editor',
  imports: [DocxEditorComponent],
  template: `
    <button type="button" (click)="fill()">Fill in the name</button>
    <docx-editor [document]="bytes()" />
  `,
})
export class LetterEditorComponent {
  readonly bytes = signal<Uint8Array | null>(null);
  readonly docxEditor = viewChild.required(DocxEditorComponent);

  fill(): void {
    const editor = this.docxEditor().getEditor();
    if (!editor) return;
    const outcome = replaceDocxKeywords(editor, { person: 'JOÃO' });
    if (outcome.missingKeys.length > 0)
      console.info(`No value for ${outcome.missingKeys.join(', ')}`);
  }
}
```

One `undo` restores every replaced placeholder. The scan runs once before the first write, so a value that holds a placeholder stays as written. A placeholder without a value stays, and its key is in `missingKeys`. In `'suggesting'` mode, each replacement is a tracked change.

`replaceDocxKeywords` skips a placeholder in locked content, and a value with a line break or U+FFFC. In `'view'` mode, it changes nothing. Each skipped placeholder is in `refused`, with a `code` and a `reason`. Only own properties of the `values` object count, so a placeholder such as `{{ constructor }}` never reads `Object.prototype`. You can also pass a `Map`.

### Restore the placeholders

The `applied` field of the replace outcome tells where each value is. Keep it, and pass it to `restoreDocxKeywords` to put the placeholders back. The following functions replace and then restore:

```ts
import {
  replaceDocxKeywords,
  restoreDocxKeywords,
  type DocxEditorInstance,
  type DocxKeywordApplied,
} from '@docx-editor.dev/angular';

let applied: readonly DocxKeywordApplied[] = [];

export function fill(editor: DocxEditorInstance): void {
  applied = replaceDocxKeywords(editor, { person: 'JOÃO' }).applied;
}

export function unfill(editor: DocxEditorInstance): void {
  const outcome = restoreDocxKeywords(editor, applied);
  if (outcome.skipped > 0) console.info(`${outcome.skipped} values were changed`);
}
```

Each entry follows the edits that you make after the replacement, so text typed before a value does not stop the restore. A value that you changed stays in the document, and its entry is in `refused` with the code `changed`. A value that already reads its placeholder counts in neither `restored` nor `skipped`. In `'view'` mode, `restoreDocxKeywords` changes nothing. The record lives in memory only, so it does not survive a save and a reopen.

In a composed editor, call `injectDocxKeywords` in a component inside the editor root. The following component lists the keys, marks the placeholders on the pages, and replaces them:

```ts
import { Component } from '@angular/core';
import { injectDocxKeywords } from '@docx-editor.dev/angular';

@Component({
  selector: 'app-keywords',
  template: `
    <p>Keys: {{ keywords.keys().join(', ') }}</p>
    <button type="button" [disabled]="!keywords.canReplace()" (click)="replace()">Replace</button>
  `,
})
export class KeywordsComponent {
  readonly keywords = injectDocxKeywords(() => ({ highlight: true }));

  replace(): void {
    this.keywords.replaceAll({ person: 'JOÃO' });
  }
}
```

`matches` and `keys` update after each document change. With `highlight: true`, the placeholders are marked as the `docx-keywords` highlight set until the component is destroyed. Set `highlightName` and `highlightOptions` to change the set. `select(match)` selects one placeholder, and `insert(key)` inserts one at the selection.

`replaceAll` also keeps the record of the replacement. `applied` holds the values that the document still shows, and `mode` is `'values'` while `applied` is not empty, else `'keys'`. `restoreAll()` puts the placeholders back, and `selectApplied(entry)` selects one value. An undo that removes the values sets `mode` to `'keys'`, and a new document clears the record. With `highlight: true`, the `'values'` mode marks the values in place of the placeholders.

Set `open` and `close` for other delimiters, such as `[[` and `]]`, and `caseSensitive: false` to match keys in any case.

### Add the keywords pane

`<docx-editor>` has a keywords pane beside the pages. **Insert** > **Keywords** and the **Keywords** toolbar button open and close it. The pane lists each key, a value field, an insert button, and the matches in the document. **Replace keywords** fills every placeholder that has a value, in one undo step. The button then reads **Restore keywords**, and a click puts every placeholder back over its value, also in one undo step. The value fields keep their text, so the next **Replace keywords** fills the placeholders again. A value that the user changed in the document stays, and the summary reports it as not restored. The pane marks the placeholders on the pages while it is open, and the values while the button reads **Restore keywords**.

The `keywords` input takes `true` (default), `false`, or a `DocxEditorKeywordsOptions` object. `false` removes the pane and disables the control. The following component fills the pane from a service record:

```ts
import { Component, signal } from '@angular/core';
import {
  DocxEditorComponent,
  type DocxEditorKeywordsOptions,
  type DocxKeywordReplaceOutcome,
  type DocxKeywordRestoreOutcome,
} from '@docx-editor.dev/angular';

@Component({
  selector: 'app-service-record-editor',
  imports: [DocxEditorComponent],
  template: `<docx-editor [document]="bytes()" [keywords]="keywords" />`,
})
export class ServiceRecordEditorComponent {
  readonly bytes = signal<Uint8Array | null>(null);

  readonly keywords: DocxEditorKeywordsOptions = {
    keys: [
      { key: 'person', label: 'Customer' },
      { key: 'service', label: 'Service', description: 'The service of the record.' },
    ],
    values: { person: 'João', service: 'Maintenance' },
    defaultOpen: true,
    onReplace: (outcome: DocxKeywordReplaceOutcome) =>
      console.info(`Replaced ${outcome.replaced} placeholders`),
    onRestore: (outcome: DocxKeywordRestoreOutcome) =>
      console.info(`Restored ${outcome.restored} placeholders`),
  };
}
```

The pane lists the `keys` first, and then each other key that it finds in the document. A key that the document does not contain shows as not found. `values` fills the value fields. A new `values` object replaces only the fields that the user did not change. `onValuesChange` receives the value map after each edit. Set `open` and `onOpenChange` to control the open state. In `'view'` mode, the pane is read-only.

In a composed editor, put `<docx-editor-keywords>` inside `<docx-editor-viewport>`. Its inputs have the same names as the option fields. Its outputs are `openChange`, `valuesChange`, `replace`, and `restore`. The pane keeps the record of the last replacement, so a close and a reopen keep the **Restore keywords** state:

```html
<docx-editor-viewport>
  <docx-editor-keywords
    [keys]="keys"
    [values]="values"
    (replace)="log($event)"
    (restore)="log($event)"
  />
  <docx-editor-content />
</docx-editor-viewport>
```

The pane registers with the engine. Without a registered pane, the `insert.keywords` control is disabled and `toggleKeywordsPane` refuses.

## Apply a client brand

A client brand is the visual identity of a client: colors, fonts, a logo, a header, and a footer. You define the brands as `DocxBrand` objects. The editor writes the active brand into the document as standard OOXML:

- The colors and fonts go into the theme, the default run fonts, and the `Title`, `Heading1` to `Heading3`, and `Hyperlink` styles.
- The header and footer content goes into one block content control with the tag `docx-brand:<id>`, in the `default` header and footer of each section. Other header and footer content stays.
- The content control is locked against edits, unless the brand sets `locked: false`.

The `brand` input takes one `DocxBrand`, a `DocxBrand[]`, a `DocxEditorBrandOptions` object, or `false`. One brand, or a list with one brand, is the active brand. The following component lists two brands and shows the brand control in the toolbar:

```ts
import { Component, signal } from '@angular/core';
import {
  DocxEditorComponent,
  type DocxBrand,
  type DocxBrandApplyEvent,
} from '@docx-editor.dev/angular';

const AURORA: DocxBrand = {
  id: 'aurora',
  name: 'Clínica Aurora',
  colors: { primary: '1F3A5F', secondary: '7FB3D5' },
  fonts: { headings: 'Cambria', body: 'Arial' },
  header: { lines: ['Clínica Aurora', 'Rua das Flores, 100'], rule: true },
  footer: { lines: ['Paciente: {{ paciente }}'], pageNumber: 'page-of-pages' },
};

const HORIZONTE: DocxBrand = {
  id: 'horizonte',
  name: 'Construtora Horizonte',
  colors: { primary: 'C0392B' },
  fonts: { headings: 'Georgia', body: 'Verdana' },
  header: { lines: ['Construtora Horizonte'], align: 'right' },
};

@Component({
  selector: 'app-client-editor',
  imports: [DocxEditorComponent],
  template: `<docx-editor
    [document]="bytes()"
    [brand]="{ brands, active: client(), picker: true }"
    (brandActiveChange)="client.set($event)"
    (brandApply)="report($event)"
  />`,
})
export class ClientEditorComponent {
  readonly bytes = signal<Uint8Array | null>(null);
  readonly brands = [AURORA, HORIZONTE];
  readonly client = signal<string | null>('aurora');

  report(event: DocxBrandApplyEvent): void {
    if (!event.ok) console.warn(`The brand ${event.id} was not applied: ${event.reason}`);
  }
}
```

The `apply` field sets when the active brand applies automatically:

- `'blank'` (default) applies it to a document that has no brand.
- `'open'` applies it to each document that opens, and replaces an earlier brand.
- `'manual'` applies it only on a choice in the brand control or an `applyBrand(id)` call.

The automatic apply runs on the bytes before the engine opens them. It is not an undo step, and `change` does not emit for it. A change of `active` on an open document applies the new brand as one undo step. `active: null` removes the brand content and keeps the theme and the styles.

Set `active` to control the active brand. A choice in the brand control then only emits `brandActiveChange`, and the new value of `active` applies the brand. A choice of the brand that `active` already names applies it at once, for example after an undo. Without `active`, a choice applies the brand at once. The brand control shows only with `picker: true` and two or more brands. It is disabled with the engine reason in `'view'` mode.

The `applyBrand(id)` method applies a brand from the list, or removes the brand with `null`. It returns the engine result and emits `brandApply`. An unknown id returns a `notFound` refusal and changes nothing. A brand that is not valid, such as a color that is not six hexadecimal digits or a logo that is not a PNG or JPEG, returns an `invalidArgs` refusal that names the field.

The keywords pane lists the placeholders in the brand header and footer text, such as `paciente`. The text box style controls of the text-blocks pane suggest the brand colors first. Font bytes in `fonts.sources` of the active brand join the `fonts` input.

## Review comments and tracked changes

The review pane shows one card for each comment thread and each tracked change, beside the text that the card is about. It needs a review module. `createReviewModule()` from `@docx-editor.dev/core/editor` builds one. Pass it in `modules`, and give an `author` for the comments and tracked changes that the reader makes:

```ts
import { Component } from '@angular/core';
import { DocxEditorComponent } from '@docx-editor.dev/angular';
import { createReviewModule, type EditorModule } from '@docx-editor.dev/core/editor';

@Component({
  selector: 'app-review',
  imports: [DocxEditorComponent],
  template: `<docx-editor [document]="bytes" author="Ana" [modules]="modules" />`,
})
export class ReviewComponent {
  bytes: Uint8Array | null = null;
  // Keep one array for the life of the editor: a new array creates a new engine.
  readonly modules: readonly EditorModule[] = [createReviewModule()];
}
```

With a review module, `<docx-editor>` mounts the pane. The toolbar shows the **Comments** toggle, the context menu shows **Add comment**, and the editing mode menu offers **Suggesting**. On a comment card, the reader can reply, edit, resolve, reopen, and delete the thread. On a tracked change card, the reader can accept, reject, and reply. Each action is one undo step. A click on a card puts the caret at the start of its text, and a caret in a commented or changed range marks its card as active. Set `[reviewPane]="false"` to leave the pane out. The Comments toggle and Add comment then stay hidden.

To compose your own editor, put `<docx-editor-review-pane>` inside `<docx-editor-viewport>`, after `<docx-editor-content>`. The cards scroll with the pages:

```html
<ng-container docxEditorRoot [document]="bytes" author="Ana" [modules]="modules">
  <docx-editor-viewport>
    <docx-editor-content />
    <docx-editor-review-pane />
  </docx-editor-viewport>
</ng-container>
```

The pane registers with `ReviewRailContext`. While it is mounted, the viewport reserves the review gutter, and the Add comment controls open a comment draft in the pane.

## Set the revision markup

The revision markup sets how insertions, deletions, moves, format changes, and changed table cells look. These settings belong to the viewer. They never go into the file.

The **Track changes options** toolbar control and the `openRevisionMarkupDialog` command open `<docx-editor-revision-markup-dialog>`. The dialog edits a draft. **OK** applies the draft, **Cancel** drops it, and **Reset to defaults** resets only the draft. To render your own dialog, name it as the `revisionMarkup` popup entry. It gets the engine session as its `session` input.

To control all the settings from your app, set the `revisionMarkup` input of `<docx-editor>` or of the root. The editor emits each change from the dialog as `revisionMarkupChange`, and then applies its input again. Write the value back to keep the change, as the following template shows:

```html
<ng-container
  docxEditorRoot
  [document]="bytes"
  [revisionMarkup]="markup()"
  (revisionMarkupChange)="markup.set($event)"
>
  …
</ng-container>
```

To set only some of the settings, put `<docx-editor-revision-markup>` inside the editor. The settings that it omits stay with the viewer:

```html
<docx-editor [document]="bytes">
  <docx-editor-revision-markup [movedTo]="{ mark: 'bold' }" />
</docx-editor>
```

## Compare documents

With the review module, **Review > Compare documents** and the `openCompareDocumentsDialog` command open `<docx-editor-compare-documents-dialog>`. Choose another version of the open document, and **Compare** records the differences as tracked changes. One undo removes the result. A compare that finds no differences keeps the dialog open and says so. Customize parts with `docxDialogPart` templates (`header`, `title`, `trackedChanges`, `body`, `field:revised`, `field:authorName`, `field:detectFormatChanges`, `progress`, `error`, `notice`, `footer`, `cancel`, `apply`), or build a custom layout with `[preset]="false"`, `docxDialogOutlet`, and `injectCompareDocumentsDialog()`. To render your own dialog, name it as the `compareDocuments` popup entry. It gets the engine session as its `session` input. A `false` entry cancels each session.

## Refresh the document from a server

`createDocumentRefresh` sends the open document to a processor and applies its answer as one undoable step. Call `capture()` for a submission, and then `applyUpdate()` with the processor's bytes:

```ts
import { createDocumentRefresh } from '@docx-editor.dev/angular';

const refresh = createDocumentRefresh(editor);
const submission = await refresh.capture();
const bytes = await processOnServer(submission);
const result = await refresh.applyUpdate({ submission, sequence: 1, bytes, mode: 'edit' });
```

The toolbar's undo and redo see the update as one step.

## Load a document and its fonts

`injectDocxSource` loads a document from bytes or from a URL, and holds it back until its eager fonts settle. An eager font origin is a configuration, a fragment, a promise, or a loader with no argument. A resolver from `defineFontResolver` needs the open document, so the document opens at once and the resolver answers for each document. Call `injectDocxSource` in an injection context:

```ts
import { injectDocxSource } from '@docx-editor.dev/angular';

export class AppComponent {
  readonly url = signal('/files/report.docx');
  readonly source = injectDocxSource(() => this.url(), { fonts: myFonts });
}
```

Bind both values to the editor:

```html
<docx-editor [document]="source.document()" [fonts]="source.fonts()" />
```

`injectFonts` composes several font origins into one resolver. The first origin wins for a face that two origins supply. A signal origin is read again for each document. Any other function is a resolver, so to build an origin lazily, pass a `computed`:

```ts
readonly fonts = injectFonts(brandFonts, computed(() => this.extraFonts()));
```

## Packaged component API

`<docx-editor>` composes the same public parts that the previous sections describe: `docxEditorRoot`, `div[docxEditorMenu]`, `fieldset[docxEditorToolbar]`, `<docx-editor-viewport>`, `<docx-editor-navigation>`, `<docx-editor-text-blocks>`, `<docx-editor-keywords>`, `<docx-editor-content>`, `div[docxEditorContextMenu]`, `<docx-editor-hyperlink>`, `<docx-editor-equation>`, `<docx-editor-content-control>`, `<docx-editor-header-footer-chrome>`, `<docx-editor-notes-chrome>`, `<docx-editor-horizontal-ruler>`, `<docx-editor-vertical-ruler>`, and `<docx-editor-open-failure>`. The root inputs have the same names and the same behavior. Set `[chrome]="false"` to show only the pages.

The `menu`, `contextMenu`, `navigation`, and `openFailure` inputs take `true`, `false`, or an options object. Each field of the object sets the input of the part with the same name. The outputs of the parts are callbacks: `onOpenFile` for the menu bar, `onOpenChange` for the context menu, and `onOpenChange` and `onTabChange` for the navigation pane, and `onDismiss` for the open-failure dialog. The following template saves with a host handler and logs each context menu opening:

```html
<docx-editor
  [document]="bytes()"
  [(title)]="title"
  [menu]="{ saveHandler: save }"
  [contextMenu]="{ onOpenChange: log }"
/>
```

To add custom content before or after the title and menu bar while `chrome` is `true`, put `<ng-template docxTitleBarLeft>` or `<ng-template docxTitleBarRight>` inside `<docx-editor>`.

### Add panes beside the pages

To add your own pane before or after the pages, put `<ng-template docxWorkspaceStart>` or `<ng-template docxWorkspaceEnd>` inside `<docx-editor>`. The panes show below the toolbar and only while `chrome` is `true`. They do not scroll with the pages.

The panes follow the chrome direction. In a right-to-left interface, the start pane shows at the right edge, and the end pane shows at the left edge.

A pane renders inside the editor, so it can call `injectDocxEditor()` and the other `inject...()` functions. The following example adds a pane that shows whether the document is editable, and a notes pane after the pages:

```ts
import { ChangeDetectionStrategy, Component, input, signal } from '@angular/core';
import {
  DocxEditorComponent,
  DocxWorkspaceEndDirective,
  DocxWorkspaceStartDirective,
  injectEditorState,
} from '@docx-editor.dev/angular';

@Component({
  selector: 'app-edit-state-pane',
  changeDetection: ChangeDetectionStrategy.OnPush,
  template: `<aside class="app-pane">{{ editable() ? 'Editing' : 'Read-only' }}</aside>`,
})
export class EditStatePaneComponent {
  protected readonly editable = injectEditorState((snapshot) => snapshot.editable);
}

@Component({
  selector: 'app-editor-with-panes',
  changeDetection: ChangeDetectionStrategy.OnPush,
  imports: [
    DocxEditorComponent,
    DocxWorkspaceStartDirective,
    DocxWorkspaceEndDirective,
    EditStatePaneComponent,
  ],
  template: `
    <docx-editor [document]="bytes()">
      <ng-template docxWorkspaceStart><app-edit-state-pane /></ng-template>
      <ng-template docxWorkspaceEnd>
        <aside class="app-pane">{{ notes() }}</aside>
      </ng-template>
    </docx-editor>
  `,
})
export class EditorWithPanesComponent {
  readonly bytes = input.required<Uint8Array>();
  readonly notes = signal('Check the totals before you send the report.');
}
```

Give the pane a fixed width, for example `flex: none; width: 240px`, because the workspace is a flex row.

To add your own buttons to the open-failure dialog, put an `<ng-template docxOpenFailureActions>` inside the element. The template replaces the `actions` option. Put `docxOpenFailureAction` on each button or link to give it the dialog style:

```html
<docx-editor [document]="bytes()">
  <ng-template docxOpenFailureActions let-failure="failure">
    <a docxOpenFailureAction [href]="'/support?code=' + failure.code">Get help</a>
  </ng-template>
</docx-editor>
```

The `openFailure` input and the `openFailure` output have the same name. Bind them separately: `[openFailure]` sets the dialog, and `(openFailure)` receives the refused open.

### Inputs that apply live

A change to one of these inputs applies to the open document without a reload. The engine, the edits, and the undo history stay.

| Input | Description |
| --- | --- |
| `document` | `ArrayBuffer` or `Uint8Array` with the DOCX bytes. A new value opens the new document in the same engine. `null` destroys the engine and its document. |
| `chrome` | `true` (default) shows the title bar, the menu bar, and the formatting toolbar above the pages. `false` shows only the pages. |
| `title` | The document title in the title bar. The reader can edit it, so bind it with `[(title)]`. File > Save uses it as the file name, unless `menu` gives a `fileName`. |
| `menu` | `true` (default) shows the menu bar when `chrome` is on. `false` removes it. A `DocxEditorMenuOptions` object sets its options. |
| `contextMenu` | `true` (default) opens the context menu on a right-click, with or without `chrome`. `false` removes it. A `DocxEditorContextMenuOptions` object sets its options. |
| `navigation` | `true` (default) shows the navigation pane beside the pages when `chrome` is on. Ctrl+F opens its Find tab. `false` removes it, and the browser keeps Ctrl+F. A `DocxEditorNavigationOptions` object sets its options, such as `{ findShortcut: false }`. |
| `textBlocks` | An array of `DocxTextBlock` shows the text-blocks pane, with or without `chrome`. A `DocxEditorTextBlocksOptions` object sets its options. `false` or no value removes it. A new array updates the cards. See [Add text blocks](#add-text-blocks). |
| `brand` | The client brand: one `DocxBrand`, a list, a `DocxEditorBrandOptions` object, or `false` (default). A change of the active brand applies it as one undo step. See [Apply a client brand](#apply-a-client-brand). |
| `keywords` | `true` (default) shows the keywords pane beside the pages, with or without `chrome`. **Insert** > **Keywords** opens it. `false` removes it and disables the control. A `DocxEditorKeywordsOptions` object sets its options. See [Add the keywords pane](#add-the-keywords-pane). |
| `rulers` | `true` (default) allows the horizontal ruler above the pages and the vertical ruler beside them when `chrome` is on. The rulers start hidden. The reader shows and hides them with **Review** > **Show rulers** (the `review.rulers` slot, which runs `toggleRulers`). `false` removes them and the row has no effect. |
| `openFailure` | `true` (default) shows a dialog when the engine refuses to open a document, with or without `chrome`. `false` removes it, for a host that reports the failure itself with `injectOpenFailure`. A `DocxEditorOpenFailureOptions` object sets its options, such as `{ title: 'Cannot open' }`. |
| `hyperlinkPopup` | `true` (default) shows the hyperlink popup. `false` removes it, and the link controls are disabled until you register your own link UI. A `hyperlink` entry of the popup registry wins over this input. |
| `popups` | The popup registry of this editor. Each entry replaces the same entry of a provided `DOCX_EDITOR_POPUPS` and of the packaged hyperlink and equation popups. A `contextMenu` entry replaces the packaged context menu, and the `contextMenu` input then has no effect. |
| `mode` | `'edit'` (default), `'view'`, or `'suggesting'`. Suggesting needs a review module in `modules` and an `author`. Without an author, the editor stays in editing until `author` has a value. |
| `author` | The author of later comments, replies, and tracked changes. |
| `colorMode` | `'light'` (default), `'dark'`, or `'system'`, which follows the operating system. |
| `i18n` | A translation catalog. Missing keys fall back to an outer `docxEditorI18n` provider, then to Portuguese (Brazil), then to English. |
| `translate` | A function for the labels that the engine paints. Defaults to the active catalog. |
| `locale` | The BCP-47 locale for date input and the labels that the engine makes. Defaults to the language (`_lang`) of the active catalog, which is `pt-BR` without `i18n`. |
| `zoom` | The zoom factor, where `1` is 100 percent. |
| `zoomMode` | A fixed zoom, or a zoom that fits the page or its width to the viewport. |
| `fonts` | Font sources: a configuration, fragments, or a resolver. A new value replaces the fonts of the same engine. See `injectFonts` and `injectDocxSource`. |
| `revisionMarkup` | The viewer's revision markup. With a value, the input controls the settings. See [Set the revision markup](#set-the-revision-markup). |
| `reviewPane` | `true` (default) mounts the review pane when `modules` has a review module. `false` leaves it out, and the Comments toggle and Add comment stay hidden. See [Review comments and tracked changes](#review-comments-and-tracked-changes). |

### Inputs that create a new engine

A change to one of these inputs creates a new engine. The new engine opens the `document` input again, so edits that you did not save are lost.

| Input | Description |
| --- | --- |
| `modules` | Engine modules, such as a review module. Keep one array for the life of the editor. |
| `fontShaping` | Font shaping limits. Only a changed `maxFontBytes` creates a new engine. |
| `imageDecodePort` | The decoder for raster images. Destroying the engine aborts the decodes that still run. |

### Inputs that the engine reads once

The engine reads these inputs when it is created. A later change has no effect, and a development build warns once.

| Input | Description |
| --- | --- |
| `fieldResults` | `'atomic'` (default) keeps each field one unit. `'editable'` allows edits inside the saved result. |
| `contentLockPolicy` | `{ allowFormattingInLockedContent: true }` lets readers format locked content controls. |
| `lockedControlNavigation` | `'characters'` (default) or `'atomic'`: how the caret moves through a locked inline control. |
| `reviewDisplayMode` | The first review display: `'all-markup'`, `'simple-markup'`, `'proposed'`, or `'original'`. A markup display needs a review module in `modules`. Without a value, the editor shows all markup when it has a review module. The viewer then changes the display from the Review menu. |

### Outputs

| Output | Description |
| --- | --- |
| `ready` | Emits once for each engine, when it finished opening its first document. |
| `titleChange` | The title after each edit in the title bar. |
| `change` | The engine `change` event: an edit, undo, redo, or load. |
| `selectionChange` | The engine snapshot after each selection change. |
| `error` | The errors that the engine publishes, such as a refused command or document. |
| `openFailure` | The reason when the engine refuses to open a document: damaged, not DOCX, or too large. |
| `fontError` | A font that failed to load. The engine keeps measuring with its fallback. |
| `textBlockInsert` | A `DocxTextBlockInsertEvent` after each text block insertion or refusal, from a card or from a method. |
| `textBlockCreate` | The `DocxTextBlock` that the user creates in the `textBlocks` pane. |
| `brandApply` | A `DocxBrandApplyEvent` after each brand apply by a command, and after a refused automatic apply. |
| `brandActiveChange` | The brand id that the user picks in the brand control, or `null` for **None**. |
| `revisionMarkupChange` | The resolved revision markup after a change from the engine, such as the Track changes options dialog. The `revisionMarkup` input does not emit it. |

### Methods

Get the component with `viewChild(DocxEditorComponent)`, then call these methods:

| Method | Description |
| --- | --- |
| `save()` | Returns `Promise<ArrayBuffer>` with the DOCX bytes. Rejects without a document, and when the engine refuses, for example for a form field value that its format does not accept. |
| `load(document)` | Opens another document in the same engine. The `document` input does not change. |
| `exec(command, options)` | Runs an engine command. Without an engine, returns a `notFound` refusal. |
| `snapshot(options)` | The engine snapshot. Without an engine, the empty loading snapshot. |
| `focus()` | Moves the keyboard focus to the pages. |
| `getEditor()` | The engine instance, or `null`. |
| `getDocumentHandle()` | A handle on the open document, or `null`. |
| `insertTextBlock(block)` | Inserts a text block at the selection and emits `textBlockInsert`. Returns the `DocxTextBlockInsertResult`. |
| `insertTextBlockAtPoint(block, clientX, clientY)` | Inserts a text block at client pixels and emits `textBlockInsert`. On a refusal, the document and the selection do not change. |
| `captureTextBlockFromSelection(name, options)` | The selected text as a new `DocxTextBlock` with a new `id`, or `null` for a collapsed selection. |
| `applyBrand(id)` | Applies the brand with `id` from the `brand` input, or removes the brand with `null`, as one undo step. Emits `brandApply` and returns the `ExecResult`. |

## Zone.js

The engine runs outside the Angular zone. Only the outputs and the state signals that templates read enter the zone again, so a DOM event on the pages does not start change detection. Without zone.js, the parts use signals and need no zone.

## Build

```bash
bun run --filter '@docx-editor.dev/angular' build
```

The build uses `ng-packagr` and writes the Angular Package Format to `dist/`.
