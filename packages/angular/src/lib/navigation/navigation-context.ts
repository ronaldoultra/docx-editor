import { Injectable, inject, signal, type Signal } from '@angular/core';
import type { DocxEditorTranslate } from '../root.directive';
import type { DocumentOutlineResult } from './document-outline';
import type { DocumentSearchResult } from './document-search';
import type { NavigationIntents } from './navigation-focus';
import type { NavigationPaneState } from './navigation-pane';

/** What the navigation pane gives its parts. @internal */
export interface NavigationContextValue {
  readonly pane: NavigationPaneState;
  readonly outline: DocumentOutlineResult;
  readonly search: DocumentSearchResult;
  /** The label function: the pane's `t`, else the root's `translate`, else the catalog. */
  readonly t: Signal<DocxEditorTranslate>;
  /**
   * Intents that move focus as well as state: opening moves focus into the pane, and closing
   * gives it back to the element that opened the pane.
   */
  readonly intents: NavigationIntents;
  /** True when Ctrl/Cmd+F opens this pane, so that the disc names the shortcut only then. */
  readonly findShortcut: Signal<boolean>;
  /** True when the Go To chord opens this pane, so that the tab names it only then. */
  readonly goToShortcut: Signal<boolean>;
}

/**
 * The state of the enclosing navigation pane. `docx-editor-navigation` provides it, and its
 * parts read it.
 *
 * @internal
 */
@Injectable()
export class DocxNavigationContext {
  private readonly valueSignal = signal<NavigationContextValue | null>(null);

  /** Connect the pane's state. Only the pane calls it. */
  connect(value: NavigationContextValue): void {
    this.valueSignal.set(value);
  }

  /** The pane's state. */
  get value(): NavigationContextValue {
    const value = this.valueSignal();
    if (!value) throw new Error('the navigation pane is not ready');
    return value;
  }
}

/** The enclosing pane's state. Fails outside `docx-editor-navigation`. @internal */
export function injectNavigationContext(part: string): DocxNavigationContext {
  const context = inject(DocxNavigationContext, { optional: true });
  if (!context) {
    throw new Error(`${part} must be inside <docx-editor-navigation>`);
  }
  return context;
}
