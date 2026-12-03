// The styles of the `<docx-report-designer>` panes. The panes ship with the Angular adapter only,
// so their rules live with the components, scoped by Angular view encapsulation. Every color is
// a `--doc-*` token from the core stylesheet, so light, dark, and host themes apply.

/** The frame and the title that every pane shares. @internal */
const PANE_STYLES = `
  :host {
    display: flex;
    flex-direction: column;
    gap: 6px;
    min-height: 0;
    padding: 8px;
    font-size: 13px;
    color: var(--doc-text);
  }
  .docx-report-pane__title {
    margin: 0;
    font-size: 13px;
    font-weight: 600;
  }
  .docx-report-pane__empty {
    margin: 0;
    color: var(--doc-text-muted);
  }
  .docx-report-pane__status {
    margin: 0;
    min-height: 1em;
    color: var(--doc-warning-text);
  }
  .docx-report-pane__status:empty {
    display: none;
  }
`;

/** The tree that the Fields and Structure panes share. @internal */
const TREE_STYLES = `
  .docx-report-tree {
    margin: 0;
    padding: 0;
    list-style: none;
    overflow: auto;
  }
  .docx-report-tree__item {
    display: flex;
    flex-direction: column;
    gap: 2px;
    padding-block: 3px;
    padding-inline-end: 6px;
    border-radius: 4px;
    cursor: pointer;
    outline: none;
  }
  .docx-report-tree__item:hover {
    background: var(--doc-bg-hover);
  }
  .docx-report-tree__item:focus-visible {
    box-shadow: 0 0 0 2px var(--doc-focus-ring);
  }
  .docx-report-tree__item--unavailable {
    color: var(--doc-text-muted);
    cursor: default;
  }
  .docx-report-tree__label {
    display: flex;
    align-items: center;
    gap: 6px;
    min-width: 0;
  }
  .docx-report-tree__twisty {
    width: 10px;
    color: var(--doc-text-muted);
  }
  .docx-report-tree__name {
    overflow: hidden;
    text-overflow: ellipsis;
    white-space: nowrap;
  }
  .docx-report-tree__type {
    color: var(--doc-text-subtle);
    font-size: 11px;
  }
  .docx-report-tree__action {
    margin-inline-start: auto;
    padding: 1px 6px;
    font: inherit;
    font-size: 11px;
    color: var(--doc-primary);
    background: transparent;
    border: 1px solid var(--doc-border);
    border-radius: 4px;
    cursor: pointer;
  }
  .docx-report-tree__reason {
    font-size: 11px;
    color: var(--doc-text-muted);
  }
`;

/** @internal */
export const REPORT_FIELDS_PANE_STYLES = PANE_STYLES + TREE_STYLES;
