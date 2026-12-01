// The styles of `<docx-editor-keywords>` and its panel. The pane ships with the Angular adapter
// only, so its rules live with the components, scoped by Angular view encapsulation. Every color
// is a `--doc-*` token from the core stylesheet, so light, dark, and host themes apply.
//
// The pane is sticky in the scroll container, like `<docx-editor-text-blocks>`: a zero-height
// strip pinned to the top of the scrollport, which holds the panel at the content height that
// `publishViewportSize` publishes (`--docx-nav-block-size`, `--docx-nav-inline-size`).

/** @internal */
export const KEYWORDS_PANE_STYLES = `
  :host {
    position: sticky;
    order: -1;
    flex: none;
    align-self: stretch;
    inset-block: 0 auto;
    height: 0;
    z-index: var(--doc-z-chrome);
    pointer-events: none;
    font-size: 13px;
    color: var(--doc-text);
  }

  :host([data-open='false']) {
    display: none;
  }
`;

/** @internal */
export const KEYWORDS_PANEL_STYLES = `
  :host {
    position: absolute;
    inset-block-start: 0;
    inset-inline-end: 16px;
    box-sizing: border-box;
    display: flex;
    flex-direction: column;
    gap: 10px;
    width: min(var(--docx-keywords-width, 300px), calc(var(--docx-nav-inline-size, 100%) - 32px));
    height: var(--docx-nav-block-size, 100vh);
    padding: 12px;
    overflow: auto;
    pointer-events: auto;
    background: var(--doc-bg);
    border: 1px solid var(--doc-border);
    border-radius: 15px;
    box-shadow: 0 4px 16px var(--doc-shadow);
  }

  :host-context([data-side='start']) {
    inset-inline-start: 16px;
    inset-inline-end: auto;
  }

  .docx-keywords__header {
    display: flex;
    align-items: center;
    justify-content: space-between;
    gap: 8px;
  }

  .docx-keywords__title {
    font-size: 14px;
    font-weight: 600;
  }

  .docx-keywords__icon-button {
    display: flex;
    align-items: center;
    justify-content: center;
    width: 28px;
    height: 28px;
    padding: 0;
    border: none;
    border-radius: 50%;
    background: transparent;
    color: var(--doc-text-muted);
    cursor: pointer;
  }

  .docx-keywords__icon-button:hover {
    background: var(--doc-bg-hover);
    color: var(--doc-text);
  }

  .docx-keywords__section {
    display: flex;
    flex-direction: column;
    gap: 6px;
  }

  .docx-keywords__heading {
    margin: 0;
    font-size: 12px;
    font-weight: 600;
    color: var(--doc-text-muted);
  }

  .docx-keywords__chips {
    display: flex;
    flex-wrap: wrap;
    gap: 4px;
  }

  .docx-keywords__chip,
  .docx-keywords__goto,
  .docx-keywords__replace {
    padding: 4px 8px;
    border: 1px solid var(--doc-border);
    border-radius: 4px;
    background: var(--doc-bg-input);
    color: var(--doc-text);
    font: inherit;
    cursor: pointer;
  }

  .docx-keywords__chip {
    font-family: var(--doc-font-mono, monospace);
    font-size: 11px;
  }

  .docx-keywords__chip:hover:not(:disabled),
  .docx-keywords__goto:hover,
  .docx-keywords__replace:hover:not(:disabled) {
    background: var(--doc-bg-hover);
  }

  .docx-keywords__chip:disabled,
  .docx-keywords__replace:disabled {
    color: var(--doc-text-subtle);
    cursor: default;
  }

  .docx-keywords__switch {
    display: flex;
    align-items: center;
    gap: 6px;
  }

  :host > * {
    flex: none;
  }

  /* Only the list scrolls, so the header, the switch, and the replace button stay in view. Without
     its own overflow, the rows spill out of the list box and paint under the button. */
  :host > .docx-keywords__list {
    flex: 1 1 auto;
    min-height: 0;
    overflow-y: auto;
  }

  .docx-keywords__row {
    display: flex;
    flex-direction: column;
    gap: 4px;
    padding: 8px;
    border: 1px solid var(--doc-border);
    border-radius: 6px;
  }

  .docx-keywords__row-head {
    display: flex;
    align-items: baseline;
    justify-content: space-between;
    gap: 8px;
  }

  .docx-keywords__label {
    font-weight: 600;
    overflow-wrap: anywhere;
  }

  .docx-keywords__count,
  .docx-keywords__description,
  .docx-keywords__empty,
  .docx-keywords__summary {
    margin: 0;
    font-size: 12px;
    color: var(--doc-text-subtle);
  }

  .docx-keywords__row[data-found='false'] .docx-keywords__count {
    color: var(--doc-text-muted);
    font-style: italic;
  }

  .docx-keywords__row-edit {
    display: flex;
    gap: 6px;
  }

  .docx-keywords__row-edit input {
    flex: 1;
    min-width: 0;
    padding: 4px 6px;
    border: 1px solid var(--doc-border);
    border-radius: 4px;
    background: var(--doc-bg-input);
    color: var(--doc-text);
    font: inherit;
  }

  .docx-keywords__replace {
    align-self: stretch;
    font-weight: 600;
  }
`;
