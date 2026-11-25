// The styles of `<docx-editor-text-blocks>`. The pane ships with the Angular adapter only, so its
// rules live with the component, scoped by Angular view encapsulation. Every color is a
// `--doc-*` token from the core stylesheet, so light, dark, and host themes apply.
//
// The pane is sticky in the scroll container, like `<docx-editor-navigation>`: a zero-height
// strip pinned to the top of the scrollport, which holds the panel at the content height that
// `publishViewportSize` publishes (`--docx-nav-block-size`, `--docx-nav-inline-size`).

/** @internal */
export const TEXT_BLOCKS_STYLES = `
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

  .docx-text-blocks__toggle,
  .docx-text-blocks__panel {
    pointer-events: auto;
  }

  .docx-text-blocks__toggle {
    position: absolute;
    inset-block-start: 24px;
    inset-inline-end: 32px;
    display: flex;
    align-items: center;
    justify-content: center;
    width: 36px;
    height: 36px;
    padding: 0;
    border-radius: 50%;
    border: 1px solid var(--doc-border-light);
    background: var(--doc-bg-hover);
    color: var(--doc-text-muted);
    cursor: pointer;
  }

  :host([data-side='start']) .docx-text-blocks__toggle {
    inset-inline-start: 32px;
    inset-inline-end: auto;
  }

  .docx-text-blocks__toggle:hover {
    background: var(--doc-border);
    color: var(--doc-text);
    box-shadow: 0 1px 3px var(--doc-shadow);
  }

  /* Collapsed, the panel stays mounted: the filter text and the scroll survive a reopen. */
  .docx-text-blocks__panel {
    display: none;
    position: absolute;
    inset-block-start: 0;
    inset-inline-end: 16px;
    box-sizing: border-box;
    width: min(var(--docx-text-blocks-width, 260px), calc(var(--docx-nav-inline-size, 100%) - 32px));
    height: var(--docx-nav-block-size, 100vh);
    flex-direction: column;
    gap: 8px;
    padding: 12px;
    background: var(--doc-bg);
    border-inline-start: 1px solid var(--doc-border);
    box-shadow: 0 4px 16px var(--doc-shadow);
  }

  :host([data-side='start']) .docx-text-blocks__panel {
    inset-inline-start: 16px;
    inset-inline-end: auto;
    border-inline-start: none;
    border-inline-end: 1px solid var(--doc-border);
  }

  :host([data-open='true']) .docx-text-blocks__panel {
    display: flex;
  }

  .docx-text-blocks__header {
    display: flex;
    align-items: center;
    justify-content: space-between;
    gap: 8px;
  }

  .docx-text-blocks__title {
    font-size: 14px;
    font-weight: 600;
  }

  .docx-text-blocks__icon-button {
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

  .docx-text-blocks__icon-button:hover {
    background: var(--doc-bg-hover);
    color: var(--doc-text);
  }

  .docx-text-blocks__search {
    display: flex;
    align-items: center;
    gap: 6px;
    padding: 4px 8px;
    border: 1px solid var(--doc-border);
    border-radius: 4px;
    background: var(--doc-bg-input);
    color: var(--doc-text-muted);
  }

  .docx-text-blocks__search input {
    flex: 1;
    min-width: 0;
    border: none;
    outline: none;
    background: transparent;
    color: var(--doc-text);
    font: inherit;
  }

  .docx-text-blocks__hint,
  .docx-text-blocks__empty {
    margin: 0;
    font-size: 12px;
    color: var(--doc-text-subtle);
  }

  .docx-text-blocks__mode {
    display: flex;
    padding: 2px;
    border: 1px solid var(--doc-border);
    border-radius: 6px;
    background: var(--doc-bg-input);
  }

  .docx-text-blocks__mode-option {
    flex: 1;
    padding: 4px 6px;
    border: 0;
    border-radius: 4px;
    background: transparent;
    color: var(--doc-text-muted);
    font: inherit;
    font-size: 12px;
    cursor: pointer;
  }

  .docx-text-blocks__mode-option:hover {
    background: var(--doc-bg-hover);
  }

  .docx-text-blocks__mode-option[aria-checked='true'] {
    background: var(--doc-primary-light);
    color: var(--doc-text);
    font-weight: 600;
  }

  .docx-text-blocks__mode-option:focus-visible {
    outline: 2px solid var(--doc-primary);
  }

  .docx-text-blocks__list {
    display: flex;
    flex: 1;
    min-height: 0;
    flex-direction: column;
    gap: 6px;
    overflow-y: auto;
  }

  .docx-text-blocks__card,
  .docx-text-blocks__preview {
    display: flex;
    flex-direction: column;
    align-items: flex-start;
    gap: 2px;
    box-sizing: border-box;
    padding: 8px 10px;
    border: 1px solid var(--doc-border);
    border-radius: 6px;
    background: var(--doc-surface);
    color: var(--doc-text);
    font: inherit;
    text-align: start;
  }

  .docx-text-blocks__card {
    width: 100%;
    cursor: grab;
  }

  .docx-text-blocks__card:hover {
    background: var(--doc-surface-hover);
  }

  .docx-text-blocks__card[aria-disabled='true'] {
    cursor: not-allowed;
    opacity: 0.6;
  }

  .docx-text-blocks__toggle:focus-visible,
  .docx-text-blocks__icon-button:focus-visible,
  .docx-text-blocks__card:focus-visible {
    outline: 2px solid var(--doc-primary);
  }

  .docx-text-blocks__card-name {
    font-weight: 600;
  }

  .docx-text-blocks__card-summary {
    max-width: 100%;
    overflow: hidden;
    white-space: nowrap;
    text-overflow: ellipsis;
    color: var(--doc-text-muted);
  }

  .docx-text-blocks__card-category {
    font-size: 11px;
    color: var(--doc-text-subtle);
  }

  .docx-text-blocks__preview {
    box-shadow: 0 4px 16px var(--doc-shadow);
    cursor: grabbing;
  }

  .docx-text-blocks__preview[data-invalid] {
    border: 2px dashed var(--doc-danger);
    background: var(--doc-error-bg);
    cursor: no-drop;
  }

  .docx-text-blocks__preview-reason {
    font-size: 12px;
    color: var(--doc-danger);
  }

  .cdk-drag-placeholder {
    opacity: 0.4;
  }

  @media (prefers-reduced-motion: reduce) {
    .cdk-drag-animating {
      transition: none;
    }
  }
`;
