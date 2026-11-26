/**
 * The layout of the `<docx-editor>` shell: the frame, the chrome band, the title bar, the ruler
 * row, and the workspace. The component has no view encapsulation, so each rule is scoped to
 * `docx-editor`.
 */
export const DOCX_EDITOR_STYLES = `
  docx-editor {
    display: block;
  }
  docx-editor .docx-ng-frame {
    display: flex;
    flex-direction: column;
    height: 100%;
    width: 100%;
    background-color: var(--doc-bg);
  }
  docx-editor .docx-ng-chrome-band {
    flex: none;
    display: flex;
    flex-direction: column;
    position: relative;
    z-index: var(--doc-z-overlay);
    background-color: var(--doc-surface);
    border-bottom: 1px solid var(--doc-border);
    box-shadow: 0 1px 3px var(--doc-shadow-subtle);
  }
  docx-editor .docx-ng-title-bar {
    display: flex;
    align-items: center;
    gap: 8px;
    padding: 4px 12px 0;
    color: var(--doc-text);
  }
  docx-editor .docx-ng-title-row {
    display: flex;
    flex-direction: row;
    flex: 1;
    min-width: 0;
    gap: 2px;
  }
  docx-editor .docx-ng-title-input {
    min-width: 10rem;
    font: inherit;
    color: inherit;
    background-color: transparent;
    border: 1px solid transparent;
    border-radius: 4px;
    padding: 2px 6px;
  }
  docx-editor .docx-ng-menu-bar {
    min-width: 0;
  }
  docx-editor .docx-ng-ruler-row {
    flex: none;
    min-height: 34px;
    padding: 6px 0 2px;
    overflow: hidden;
    scrollbar-gutter: stable both-edges;
    background-color: var(--doc-bg);
  }
  docx-editor .docx-ng-workspace {
    position: relative;
    display: flex;
    flex: 1;
    min-height: 0;
    min-width: 0;
  }
  docx-editor .docx-ng-viewport {
    flex: 1;
    min-height: 0;
    min-width: 0;
    overflow-anchor: none;
  }
  docx-editor .docx-ng-vertical-ruler {
    position: absolute;
    top: 40px;
    inset-inline-start: 0;
    z-index: 10;
    pointer-events: none;
  }
`;
