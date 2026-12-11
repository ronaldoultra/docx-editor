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

/** The action button and its note at the top of the Fields pane. @internal */
const FIELDS_STYLES = `
  .docx-report-pane__button {
    align-self: flex-start;
    padding: 2px 8px;
    font: inherit;
    color: var(--doc-text);
    background: var(--doc-bg-input);
    border: 1px solid var(--doc-border-input);
    border-radius: 4px;
    cursor: pointer;
  }
  .docx-report-pane__button:disabled {
    color: var(--doc-text-muted);
    cursor: default;
  }
  .docx-report-pane__button:focus-visible {
    outline: none;
    box-shadow: 0 0 0 2px var(--doc-focus-ring);
  }
  .docx-report-pane__note {
    margin: 0;
    font-size: 11px;
    color: var(--doc-text-subtle);
  }
  .docx-report-fields__mode {
    display: flex;
    padding: 2px;
    border: 1px solid var(--doc-border);
    border-radius: 6px;
    background: var(--doc-bg-input);
  }
  .docx-report-fields__mode-option {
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
  .docx-report-fields__mode-option:hover {
    background: var(--doc-bg-hover);
  }
  .docx-report-fields__mode-option[aria-checked='true'] {
    background: var(--doc-primary-light);
    color: var(--doc-text);
    font-weight: 600;
  }
  .docx-report-fields__mode-option:focus-visible {
    outline: 2px solid var(--doc-primary);
  }
  .docx-report-fields__preview {
    display: flex;
    flex-direction: column;
    gap: 2px;
    box-sizing: border-box;
    max-width: 280px;
    padding: 4px 8px;
    font: inherit;
    font-size: 12px;
    color: var(--doc-text);
    background: var(--doc-surface);
    border: 1px solid var(--doc-border);
    border-radius: 4px;
    box-shadow: 0 4px 16px var(--doc-shadow);
    cursor: grabbing;
  }
  .docx-report-fields__preview[data-invalid] {
    border: 2px dashed var(--doc-danger);
    background: var(--doc-error-bg);
    cursor: no-drop;
  }
  .docx-report-fields__preview-reason {
    color: var(--doc-danger);
  }
  .docx-report-tree .cdk-drag-placeholder {
    opacity: 0.4;
  }
  @media (prefers-reduced-motion: reduce) {
    .docx-report-tree .cdk-drag-animating {
      transition: none;
    }
  }
`;

/** The tree that the Fields and Structure panes share. @internal */
const TREE_STYLES = `
  .docx-report-tree {
    flex: 1 1 auto;
    min-height: 0;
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
  .docx-report-tree__item:hover,
  .docx-report-tree__item[aria-selected='true'] {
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
    flex: none;
    width: 10px;
    color: var(--doc-text-muted);
    cursor: pointer;
  }
  .docx-report-tree__name {
    min-width: 0;
    overflow: hidden;
    text-overflow: ellipsis;
    white-space: nowrap;
  }
  .docx-report-tree__type {
    color: var(--doc-text-subtle);
    font-size: 11px;
  }
  .docx-report-tree__action {
    flex: none;
    margin-inline-start: auto;
    padding: 0 6px;
    font: inherit;
    font-size: 11px;
    line-height: 18px;
    white-space: nowrap;
    color: var(--doc-primary);
    background: transparent;
    border: 1px solid transparent;
    border-radius: 4px;
    cursor: pointer;
  }
  .docx-report-tree__action:hover {
    background: var(--doc-surface);
    border-color: var(--doc-border);
  }
  /* The row actions show on the row under the pointer and on the selected row. A device with
     no hover shows them always. */
  @media (hover: hover) {
    .docx-report-tree__action,
    .docx-report-tree__actions {
      visibility: hidden;
    }
    .docx-report-tree__item:hover .docx-report-tree__action,
    .docx-report-tree__item:hover .docx-report-tree__actions,
    .docx-report-tree__item[aria-selected='true'] .docx-report-tree__action,
    .docx-report-tree__item[aria-selected='true'] .docx-report-tree__actions {
      visibility: visible;
    }
  }
  .docx-report-tree__reason {
    font-size: 11px;
    color: var(--doc-text-muted);
  }
`;

/** The rename editor and the row actions of the Structure pane. @internal */
const STRUCTURE_STYLES = `
  .docx-report-tree__item--invalid .docx-report-tree__type {
    color: var(--doc-error);
  }
  .docx-report-tree__actions {
    flex: none;
    display: flex;
    gap: 2px;
    margin-inline-start: auto;
  }
  .docx-report-tree__actions .docx-report-tree__action {
    margin-inline-start: 0;
  }
  .docx-report-tree__action[data-testid='docx-report-remove'] {
    color: var(--doc-error);
  }
  .docx-report-tree__rename {
    flex: 1;
    min-width: 0;
    padding: 1px 4px;
    font: inherit;
    color: var(--doc-text);
    background: var(--doc-bg-input);
    border: 1px solid var(--doc-border-input);
    border-radius: 4px;
  }
`;

/** The labeled form of the marker inspector. @internal */
const INSPECTOR_STYLES = `
  .docx-report-pane__subtitle {
    margin: 4px 0 0;
    font-size: 12px;
    font-weight: 600;
  }
  .docx-report-pane__note {
    margin: 0;
    font-size: 11px;
    color: var(--doc-text-subtle);
    overflow-wrap: anywhere;
  }
  .docx-report-form {
    display: flex;
    flex-direction: column;
    gap: 6px;
  }
  .docx-report-form__row {
    display: grid;
    grid-template-columns: 96px minmax(0, 1fr);
    align-items: center;
    gap: 6px;
  }
  .docx-report-form__row input,
  .docx-report-form__row select {
    min-width: 0;
    padding: 2px 4px;
    font: inherit;
    color: var(--doc-text);
    background: var(--doc-bg-input);
    border: 1px solid var(--doc-border-input);
    border-radius: 4px;
  }
`;

/** The problem list of the Problems pane. @internal */
const PROBLEMS_STYLES = `
  .docx-report-problems__count {
    margin-inline-start: 6px;
    font-weight: 400;
    color: var(--doc-error);
  }
  .docx-report-problems {
    flex: 1 1 auto;
    min-height: 0;
    margin: 0;
    padding: 0;
    list-style: none;
    overflow: auto;
  }
  .docx-report-problems__button {
    display: grid;
    grid-template-columns: auto minmax(0, 1fr);
    gap: 2px 6px;
    width: 100%;
    padding: 3px 6px;
    font: inherit;
    text-align: start;
    color: var(--doc-text);
    background: transparent;
    border: 0;
    border-radius: 4px;
    cursor: pointer;
    outline: none;
  }
  .docx-report-problems__button:hover {
    background: var(--doc-bg-hover);
  }
  .docx-report-problems__button:focus-visible {
    box-shadow: 0 0 0 2px var(--doc-focus-ring);
  }
  .docx-report-problems__button[aria-disabled='true'] {
    cursor: default;
  }
  .docx-report-problems__severity {
    font-size: 11px;
    font-weight: 600;
    color: var(--doc-warning-text);
  }
  .docx-report-problems__button--error .docx-report-problems__severity {
    color: var(--doc-error);
  }
  .docx-report-problems__path {
    grid-column: 2;
    font-size: 11px;
    color: var(--doc-text-subtle);
    overflow-wrap: anywhere;
  }
`;

/** @internal */
export const REPORT_FIELDS_PANE_STYLES = PANE_STYLES + FIELDS_STYLES + TREE_STYLES;

/** @internal */
export const REPORT_STRUCTURE_PANE_STYLES = PANE_STYLES + TREE_STYLES + STRUCTURE_STYLES;

/** @internal */
export const REPORT_INSPECTOR_STYLES = PANE_STYLES + INSPECTOR_STYLES;

/** @internal */
export const REPORT_PROBLEMS_PANE_STYLES = PANE_STYLES + PROBLEMS_STYLES;

/** The **Insert list table** dialog, inside the Fields pane. @internal */
const LIST_TABLE_DIALOG_STYLES = `
  :host {
    display: block;
    font-size: 13px;
    color: var(--doc-text);
  }
  .docx-report-pane__empty {
    margin: 0;
    color: var(--doc-text-muted);
  }
  .docx-report-pane__status {
    margin: 0;
    color: var(--doc-warning-text);
  }
  .docx-report-pane__status:empty {
    display: none;
  }
  .docx-report-dialog {
    display: flex;
    flex-direction: column;
    gap: 6px;
    padding: 8px;
    background: var(--doc-bg);
    border: 1px solid var(--doc-border);
    border-radius: 6px;
  }
  .docx-report-dialog__columns {
    display: flex;
    flex-direction: column;
    gap: 4px;
    margin: 0;
    padding: 4px 6px;
    border: 1px solid var(--doc-border);
    border-radius: 4px;
  }
  .docx-report-dialog__column {
    display: grid;
    grid-template-columns: auto minmax(0, 1fr) minmax(0, 1fr) auto auto;
    align-items: center;
    gap: 4px;
  }
  .docx-report-dialog__sum {
    grid-column: 2 / -1;
    font-size: 12px;
  }
  .docx-report-dialog input[type='text'],
  .docx-report-dialog select,
  .docx-report-dialog button {
    min-width: 0;
    padding: 2px 4px;
    font: inherit;
    color: var(--doc-text);
    background: var(--doc-bg-input);
    border: 1px solid var(--doc-border-input);
    border-radius: 4px;
  }
  .docx-report-dialog button:focus-visible,
  .docx-report-dialog input:focus-visible,
  .docx-report-dialog select:focus-visible {
    outline: none;
    box-shadow: 0 0 0 2px var(--doc-focus-ring);
  }
  .docx-report-dialog__buttons {
    display: flex;
    justify-content: flex-end;
    gap: 6px;
  }
`;

/** @internal */
export const REPORT_LIST_TABLE_DIALOG_STYLES = INSPECTOR_STYLES + LIST_TABLE_DIALOG_STYLES;
