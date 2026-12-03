/**
 * The layout of the `<docx-report-designer>` shell: the frame, the toolbar band, and the
 * workspace. The component has no view encapsulation, so each rule is scoped to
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
  docx-report-designer .docx-report-designer-chrome {
    flex: none;
    position: relative;
    z-index: var(--doc-z-overlay);
    background-color: var(--doc-surface);
    border-bottom: 1px solid var(--doc-border);
    box-shadow: 0 1px 3px var(--doc-shadow-subtle);
  }
  docx-report-designer .docx-report-designer-modebar {
    display: flex;
    flex-wrap: wrap;
    align-items: center;
    gap: 8px;
    padding: 4px 8px;
    font-size: 13px;
    color: var(--doc-text);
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
    width: 280px;
    min-height: 0;
    overflow: auto;
    background-color: var(--doc-surface);
    border-inline-start: 1px solid var(--doc-border);
  }
`;
