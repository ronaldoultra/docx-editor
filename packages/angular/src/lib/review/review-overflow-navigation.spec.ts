// Ports the claims of `packages/vue/test/review-overflow-navigation.test.ts`. The review pane's
// `overflow` setting is scoped to the review pane. With the navigation pane and the review pane
// both open, every overflow mode keeps the navigation pane docked at its side: it is a sibling of
// the scroll container, so a sideways scroll of the document never moves it, and it still takes
// its room beside the page. Under `overflow: 'scroll'` the page keeps one size as the review pane
// opens and closes, and that size leaves the navigation pane its room.

import { ChangeDetectionStrategy, Component, DestroyRef, inject, viewChild } from '@angular/core';
import { TestBed, type ComponentFixture } from '@angular/core/testing';
import type {
  DocxEditorInstance,
  EditorModule,
  ReviewPaneOverflow,
} from '@docx-editor.dev/core/editor';
import { afterAll, afterEach, beforeAll, beforeEach, describe, expect, test } from 'vitest';
import { docx, paragraph } from '../../testing/docx';
import { configureZoneless, engineOf, settle } from '../../testing/harness';
import { DocxEditorContentComponent } from '../content.component';
import { DocxEditorNavigationComponent } from '../navigation/navigation.component';
import { DocxEditorRootDirective, type DocxEditorTranslate } from '../root.directive';
import { DocxEditorViewportComponent } from '../viewport.component';
import { ReviewRailContext } from './review-rail';

const REVIEW_MODULE: EditorModule = {
  id: 'review',
  review: {
    displayModes: ['all-markup', 'proposed', 'original'],
    collectReviewItems: () => [],
    revisionItemsOfParagraph: () => [],
  },
};

/** Letter at 100%, in CSS px. */
const PAGE = 816;
/** The closed review pane's marker strip on both edges. */
const STRIP = 88;
const VIEWPORT = 900;
/** The width that the scroll container reports; a test may narrow it. */
let scrollerWidth = VIEWPORT;

/** A review column: it registers on creation and unregisters on destroy. */
@Component({ selector: 'spec-overflow-rail', template: '' })
class RailRegistrar {
  constructor() {
    const release = inject(ReviewRailContext)().register();
    inject(DestroyRef).onDestroy(release);
  }
}

@Component({
  selector: 'spec-overflow-host',
  imports: [
    DocxEditorRootDirective,
    DocxEditorViewportComponent,
    DocxEditorContentComponent,
    DocxEditorNavigationComponent,
    RailRegistrar,
  ],
  changeDetection: ChangeDetectionStrategy.OnPush,
  template: `<ng-container docxEditorRoot [document]="bytes" [modules]="modules">
    <docx-editor-navigation [t]="t" [defaultOpen]="true" />
    <spec-overflow-rail />
    <docx-editor-viewport><docx-editor-content /></docx-editor-viewport>
  </ng-container>`,
})
class OverflowHost {
  readonly bytes = docx(paragraph('Overflow'));
  readonly modules = [REVIEW_MODULE];
  readonly t: DocxEditorTranslate = (key) => key;
  readonly root = viewChild.required(DocxEditorRootDirective);
  editor(): DocxEditorInstance {
    return engineOf(this.root().context.editor());
  }
}

// jsdom lays nothing out, so the scroll container reports a chosen width instead.
let originalClientWidth: PropertyDescriptor | undefined;
let clientWidthOwner: object | null = null;

beforeAll(() => {
  for (const proto of [Element.prototype, HTMLElement.prototype] as object[]) {
    const descriptor = Object.getOwnPropertyDescriptor(proto, 'clientWidth');
    if (descriptor) {
      originalClientWidth = descriptor;
      clientWidthOwner = proto;
      break;
    }
  }
  const target = clientWidthOwner ?? Element.prototype;
  Object.defineProperty(target, 'clientWidth', {
    configurable: true,
    get(this: Element) {
      if (this.classList?.contains('docx-editor__scroll-container')) return scrollerWidth;
      return originalClientWidth?.get ? (originalClientWidth.get.call(this) as number) : 0;
    },
  });
  if (!clientWidthOwner) clientWidthOwner = target;
});

afterAll(() => {
  if (clientWidthOwner && originalClientWidth) {
    Object.defineProperty(clientWidthOwner, 'clientWidth', originalClientWidth);
  }
});

let fixture: ComponentFixture<OverflowHost> | undefined;

beforeEach(() => configureZoneless());
afterEach(() => {
  fixture?.destroy();
  fixture = undefined;
  document.body.replaceChildren();
  TestBed.resetTestingModule();
});

/** Leave the fit and come back, so it measures the settled reservations. */
async function refit(editor: DocxEditorInstance) {
  for (let pass = 0; pass < 3; pass += 1) {
    editor.setZoomMode({ type: 'fixed' });
    editor.setZoomMode('auto');
    await settle(fixture!, 2);
  }
}

async function mountBothPanes(overflow: ReviewPaneOverflow) {
  fixture = TestBed.createComponent(OverflowHost);
  document.body.appendChild(fixture.nativeElement);
  await settle(fixture, 4);
  const editor = fixture.componentInstance.editor();
  editor.setReviewPaneOptions({ overflow });
  if (!editor.snapshot().reviewPaneOpen) editor.exec({ type: 'toggleReviewPane' });
  await settle(fixture, 4);
  await refit(editor);
  const container: HTMLElement = fixture.nativeElement;
  const scroller = container.querySelector<HTMLElement>('.docx-editor__scroll-container')!;
  const nav = container.querySelector<HTMLElement>('.docx-nav')!;
  expect(scroller).not.toBeNull();
  expect(nav).not.toBeNull();
  return { editor, scroller, nav };
}

/** The stylesheet's padding rule, which the pane measures; these specs load no CSS. */
function withGutterPadding(): () => void {
  const style = document.createElement('style');
  style.textContent =
    '.docx-editor__scroll-container { padding-inline-end: var(--docx-review-gutter); ' +
    'padding-inline-start: var(--docx-review-gutter-start); }';
  document.head.append(style);
  return () => style.remove();
}

const px = (element: HTMLElement, name: string) =>
  Number.parseFloat(element.style.getPropertyValue(name)) || 0;

describe('overflow is scoped to the review pane', () => {
  for (const overflow of ['float', 'shrinkPage', 'scroll'] as const) {
    test(`'${overflow}': the navigation pane stays docked beside the scrolling document`, async () => {
      const { editor, scroller, nav } = await mountBothPanes(overflow);
      expect(editor.snapshot().reviewPaneOpen).toBe(true);
      expect(nav.getAttribute('data-open')).toBe('true');
      // Not inside the scroll container: a sideways scroll moves the pages, never the pane.
      expect(scroller.contains(nav)).toBe(false);
      const before = nav.parentElement;
      scroller.scrollLeft = 200;
      scroller.dispatchEvent(new Event('scroll'));
      await settle(fixture!, 2);
      expect(nav.parentElement).toBe(before);
      expect(scroller.contains(nav)).toBe(false);
      // The pane still takes its room beside the page in every mode.
      expect(px(scroller, '--docx-nav-shift')).toBeGreaterThan(0);
    });
  }

  test("'scroll': the page leaves the navigation pane its room and keeps one size", async () => {
    const { editor, scroller } = await mountBothPanes('scroll');
    // The full review column stands; the viewport scrolls sideways to it.
    expect(scroller.style.getPropertyValue('--docx-review-gutter')).toBe('316px');
    const navigationRoom =
      px(scroller, '--docx-nav-shift') + px(scroller, '--docx-review-gutter-start') - STRIP / 2;
    expect(navigationRoom).toBeGreaterThan(0);
    const open = editor.getZoom();
    expect(open * PAGE).toBeLessThanOrEqual(VIEWPORT - STRIP - navigationRoom);

    editor.exec({ type: 'toggleReviewPane' });
    await settle(fixture!, 4);
    await refit(editor);
    expect(editor.snapshot().reviewPaneOpen).toBe(false);
    expect(editor.getZoom()).toBe(open);
  });
});

describe('the navigation pane beside a scrolling review column', () => {
  test("'scroll' at 900px: only the visible marker strip counts, so the pane docks", async () => {
    const removeStyle = withGutterPadding();
    try {
      const { scroller, nav } = await mountBothPanes('scroll');
      expect(scroller.style.getPropertyValue('--docx-review-gutter')).toBe('316px');
      expect(nav.getAttribute('data-open')).toBe('true');
      expect(nav.classList.contains('docx-nav--overlay')).toBe(false);
    } finally {
      removeStyle();
    }
  });

  test("'scroll' on a truly narrow viewport still overlays the page", async () => {
    const removeStyle = withGutterPadding();
    scrollerWidth = 500;
    try {
      const { nav } = await mountBothPanes('scroll');
      expect(nav.classList.contains('docx-nav--overlay')).toBe(true);
    } finally {
      scrollerWidth = VIEWPORT;
      removeStyle();
    }
  });
});
