/**
 * The layout of the `<docx-report-designer>` shell: the frame, the mode bar, the design editor,
 * and the preview workspace. The component has no view encapsulation, so each rule is scoped to
 * `docx-report-designer`. Colors come from the `--doc-*` tokens of the core stylesheet.
 */
export const REPORT_DESIGNER_STYLES = `
  docx-report-designer {
    display: block;
  }
  docx-report-designer .docx-report-designer-frame {
    display: flex;
    flex-direction: column;
    height: 100%;
    width: 100%;
    background-color: var(--doc-bg);
  }
  /* The mode bar and the preview workspace carry the scope class, and the design editor carries
     its own, so the scoped styles do not nest. */
  docx-report-designer .docx-report-designer-modebar {
    flex: none;
    display: flex;
    flex-wrap: wrap;
    align-items: center;
    gap: 8px;
    padding: 4px 8px;
    font-size: 13px;
    color: var(--doc-text);
    background-color: var(--doc-surface);
    border-bottom: 1px solid var(--doc-border);
  }
  docx-report-designer .docx-report-designer-editor {
    flex: 1;
    min-height: 0;
  }
  docx-report-designer .docx-report-designer-editor[hidden] {
    display: none;
  }
  docx-report-designer .docx-report-designer-switch {
    display: inline-flex;
    border: 1px solid var(--doc-border);
    border-radius: 4px;
    overflow: hidden;
  }
  docx-report-designer .docx-report-designer-switch__button {
    padding: 3px 10px;
    font: inherit;
    color: var(--doc-text);
    background: transparent;
    border: 0;
    cursor: pointer;
    outline: none;
  }
  docx-report-designer .docx-report-designer-modebar > .docx-report-designer-switch__button {
    border: 1px solid var(--doc-border);
    border-radius: 4px;
  }
  docx-report-designer .docx-report-designer-switch__button:hover {
    background: var(--doc-bg-hover);
  }
  docx-report-designer .docx-report-designer-switch__button:focus-visible {
    box-shadow: inset 0 0 0 2px var(--doc-focus-ring);
  }
  docx-report-designer .docx-report-designer-switch__button[aria-pressed='true'] {
    color: var(--doc-on-primary);
    background: var(--doc-primary);
  }
  docx-report-designer .docx-report-designer-switch__button:disabled {
    cursor: default;
  }
  docx-report-designer .docx-report-designer-status {
    margin: 0;
    color: var(--doc-text-muted);
  }
  docx-report-designer .docx-report-designer-failure {
    margin: 0;
    color: var(--doc-error);
  }
  docx-report-designer .docx-report-designer-workspace {
    position: relative;
    background-color: var(--doc-bg);
    display: flex;
    flex: 1;
    min-height: 0;
    min-width: 0;
  }
  docx-report-designer .docx-report-designer-viewport {
    flex: 1;
    min-height: 0;
    min-width: 0;
    overflow-anchor: none;
  }
  docx-report-designer .docx-report-designer-panes {
    flex: none;
    display: flex;
    flex-direction: column;
    width: 300px;
    min-height: 0;
    overflow-x: hidden;
    overflow-y: auto;
    background-color: var(--doc-surface);
  }
  docx-report-designer .docx-report-designer-panes--start {
    width: 260px;
    border-inline-end: 1px solid var(--doc-border);
  }
  docx-report-designer .docx-report-designer-panes--end {
    border-inline-start: 1px solid var(--doc-border);
  }
  /* Each pane keeps its natural height, so two panes never overlap. A pane with a long list
     scrolls that list inside its own share of the column. */
  docx-report-designer .docx-report-designer-panes > * {
    flex: none;
  }
  docx-report-designer .docx-report-designer-panes > * + * {
    border-top: 1px solid var(--doc-border);
  }
  docx-report-designer .docx-report-designer-panes--start > docx-report-fields-pane {
    flex: 1 1 auto;
    min-height: 0;
  }
  docx-report-designer .docx-report-designer-panes--end > docx-report-structure-pane {
    flex: 1 1 auto;
    min-height: 140px;
  }
  docx-report-designer .docx-report-designer-panes--end > docx-report-problems-pane {
    flex: 0 1 auto;
    min-height: 96px;
    max-height: 40%;
  }
  docx-report-designer .docx-report-designer-panes--end > docx-report-problems-pane:only-child {
    flex: 1 1 auto;
    max-height: none;
  }
  @media (max-width: 1100px) {
    docx-report-designer .docx-report-designer-panes--start {
      width: 220px;
    }
    docx-report-designer .docx-report-designer-panes--end {
      width: 260px;
    }
  }
`;
