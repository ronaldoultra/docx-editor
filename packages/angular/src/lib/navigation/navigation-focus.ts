// Focus in and out of the navigation pane, Escape, and the Ctrl/Cmd+F and Go To shortcuts. The
// Angular twin of the Vue `useNavigationFocus`.
//
// A focus request is answered after the next render. The pane can be controlled, so a request
// is made before the host opens (or closes) the pane, and the render after it is the host's
// answer: a request that the pane now satisfies is done, and a request that the host declined
// is dropped, so that it cannot fire at an unrelated later open.

import {
  DestroyRef,
  Injector,
  NgZone,
  afterNextRender,
  afterRenderEffect,
  inject,
  untracked,
  type Signal,
} from '@angular/core';
import { isHTMLElementNode } from '@docx-editor.dev/core/editor';
import { injectDocxEditor } from '../context';
import {
  coverPage,
  focusPaneEntry,
  isFindShortcut,
  isGoToShortcut,
  ownsShortcutTarget,
  paneEntryTarget,
  publishViewportSize,
  returnFocus,
} from './navigation-keys';
import { injectNavigationLayout } from './navigation-layout';
import type { NavigationTab, NavigationPaneState } from './navigation-pane';

/** What the packaged parts ask of the pane, in addition to its plain state. @internal */
export interface NavigationIntents {
  /** The disc: open the pane and focus its entry, or close the pane if it is open. */
  readonly toggle: () => void;
  /** Open the pane on `tab` and focus its entry. Focus goes back to the opener on close. */
  readonly openTab: (tab: NavigationTab) => void;
  /** The close arrow and Escape: close the pane and give focus back to its opener. */
  readonly close: () => void;
  /** A heading or a result was picked. An overlaying pane closes. A docked pane stays open. */
  readonly picked: () => void;
}

/** What {@link createNavigationFocus} returns. @internal */
export interface NavigationFocus {
  readonly intents: NavigationIntents;
  /** The pane's own keydown handler: Escape closes it. */
  readonly onKeyDown: (event: KeyboardEvent) => void;
}

/** Create the focus rules of the pane `root`, in an injection context. @internal */
export function createNavigationFocus(
  pane: NavigationPaneState,
  root: HTMLElement,
  findShortcut: Signal<boolean>,
  goToShortcut: Signal<boolean>
): NavigationFocus {
  const editor = injectDocxEditor();
  const layout = injectNavigationLayout();
  const injector = inject(Injector);
  const zone = inject(NgZone);
  // Who opened the pane: an element to give focus back to, or null for the disc.
  let opener: HTMLElement | null = null;
  let focusRequest = false;
  let restoreRequest = false;
  // A pick in an overlaying pane asked to close it. The document takes focus when it closed.
  let pickRequest = false;
  let answerPending = false;
  let destroyed = false;

  const isOpen = () => untracked(pane.open);
  const viewport = () => untracked(() => layout?.viewport() ?? null);

  const focusEntry = () => {
    focusRequest = false;
    const target = paneEntryTarget(root, untracked(pane.tab));
    if (target) focusPaneEntry(target);
  };

  const restoreFocus = () => {
    restoreRequest = false;
    const back = opener;
    opener = null;
    const disc = root.querySelector<HTMLElement>('.docx-nav__toggle');
    const instance = untracked(editor);
    returnFocus(back, disc?.isConnected ? disc : null, instance ? () => instance.focus() : null);
  };

  // The render after a request is the host's answer (see the header).
  const answerRequests = () => {
    if (answerPending || destroyed) return;
    answerPending = true;
    afterNextRender(
      () => {
        answerPending = false;
        if (focusRequest) {
          if (isOpen()) focusEntry();
          else focusRequest = false;
        }
        if (restoreRequest) {
          if (!isOpen()) restoreFocus();
          else restoreRequest = false;
        }
        if (pickRequest) {
          pickRequest = false;
          if (!isOpen()) untracked(editor)?.focus();
        }
      },
      { injector }
    );
  };

  const close = () => {
    focusRequest = false;
    restoreRequest = true;
    pane.setOpen(false);
    answerRequests();
  };

  // Open the pane on `tab` and focus its entry. `from` gets focus back when the pane closes.
  const openTab = (tab: NavigationTab, from: HTMLElement | null) => {
    if (from && !root.contains(from)) opener = from;
    restoreRequest = false;
    // Already open on the tab: nothing renders again, so focus the entry now.
    if (isOpen() && untracked(pane.tab) === tab) {
      focusEntry();
      return;
    }
    focusRequest = true;
    if (untracked(pane.tab) !== tab) pane.setTab(tab);
    if (!isOpen()) pane.setOpen(true);
    answerRequests();
  };

  const activeElement = (): HTMLElement | null => {
    const active = root.ownerDocument.activeElement;
    return isHTMLElementNode(active) ? active : null;
  };

  const intents: NavigationIntents = {
    openTab: (tab) => openTab(tab, activeElement()),
    toggle: () => {
      if (isOpen()) {
        close();
        return;
      }
      opener = null;
      restoreRequest = false;
      focusRequest = true;
      pane.setOpen(true);
      answerRequests();
    },
    close,
    picked: () => {
      if (!untracked(pane.overlay)) return;
      // The picked row turns inert when the pane closes. The document it points to takes focus
      // then. A host that keeps the pane open keeps the page inert and focus in the pane.
      const active = root.ownerDocument.activeElement;
      pickRequest = !!active && root.contains(active);
      pane.setOpen(false);
      answerRequests();
    },
  };

  // Ctrl/Cmd+F and the Go To chord, on the document, so that they reach the toolbar and the
  // pane as well as the pages. Bubble phase: the engine keymap and the viewport's zoom capture
  // see them first, and an event that one of them claimed (default prevented) stays theirs.
  const onDocumentKeyDown = (event: KeyboardEvent) => {
    if (event.defaultPrevented) return;
    const tab: NavigationTab | null =
      untracked(findShortcut) && isFindShortcut(event)
        ? 'find'
        : untracked(goToShortcut) && isGoToShortcut(event)
          ? 'goto'
          : null;
    if (!tab || !ownsShortcutTarget(event.target, root, viewport())) return;
    // Go To goes through the editor, as the shortcut does: a host's own Go To UI on top answers
    // it, and one that turned its shortcut off leaves the chord to the browser.
    const current = untracked(editor);
    if (tab === 'goto' && current?.can({ type: 'openGoTo' }).ok) {
      if (current.exec({ type: 'openGoTo', fromShortcut: true }).ok) event.preventDefault();
      return;
    }
    event.preventDefault();
    const from = activeElement();
    zone.run(() => openTab(tab, from));
  };
  const listening = root.ownerDocument;
  zone.runOutsideAngular(() => listening.addEventListener('keydown', onDocumentKeyDown));
  inject(DestroyRef).onDestroy(() => {
    destroyed = true;
    listening.removeEventListener('keydown', onDocumentKeyDown);
    // A host can answer a close by removing the pane in `openChange`. The removal then answers
    // the pending return of focus.
    if (restoreRequest) restoreFocus();
  });

  // An overlaying pane hides the page, so the page leaves the tab order while it does. After
  // the render, because the pane and the pages must be in the viewport.
  afterRenderEffect((onCleanup) => {
    const element = layout?.viewport() ?? null;
    const covering = pane.open() && pane.overlay();
    if (!covering || !element) return;
    // A press on the page that stays visible closes the pane, as a press outside a popup does.
    onCleanup(untracked(() => coverPage(root, element, () => zone.run(() => intents.close()))));
  });

  // A pane inside the scroll container is sticky and gets its size from these properties.
  afterRenderEffect((onCleanup) => {
    const element = layout?.viewport() ?? null;
    if (!element || !element.contains(root)) return;
    onCleanup(untracked(() => publishViewportSize(root, element)));
  });

  const onKeyDown = (event: KeyboardEvent) => {
    if (event.key !== 'Escape' || event.defaultPrevented || event.isComposing) return;
    if (!isOpen()) return;
    event.preventDefault();
    close();
  };

  return { intents, onKeyDown };
}
