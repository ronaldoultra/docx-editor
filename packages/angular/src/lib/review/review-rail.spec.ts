// Ports the review rail claims of `packages/vue/test/viewport-rail.test.ts`. The ruler claim of
// that file is in `ruler/rulers.spec.ts`.

import {
  ChangeDetectionStrategy,
  Component,
  DestroyRef,
  inject,
  signal,
  viewChild,
} from '@angular/core';
import { TestBed, type ComponentFixture } from '@angular/core/testing';
import type { DocxEditorInstance, EditorModule } from '@docx-editor.dev/core/editor';
import { afterEach, beforeEach, describe, expect, test } from 'vitest';
import { docx, paragraph } from '../../testing/docx';
import { configureZoneless, engineOf, settle } from '../../testing/harness';
import { DocxEditorContentComponent } from '../content.component';
import { DocxEditorLoadingComponent } from '../loading/loading.component';
import { DocxNavigationLayout } from '../navigation/navigation-layout';
import { DocxEditorNavigationComponent } from '../navigation/navigation.component';
import { DocxEditorRootDirective } from '../root.directive';
import { DocxEditorHorizontalRulerComponent } from '../ruler/rulers.component';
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

/** A review column: it registers on creation and unregisters on destroy. */
@Component({ selector: 'spec-rail-registrar', template: '' })
class RailRegistrar {
  constructor() {
    const release = inject(ReviewRailContext)().register();
    inject(DestroyRef).onDestroy(release);
  }
}

let railUnregister: (() => void) | undefined;

/** A review column that the test unregisters while the viewport stays. */
@Component({ selector: 'spec-dynamic-rail', template: '' })
class DynamicRail {
  constructor() {
    railUnregister = inject(ReviewRailContext)().register();
  }
}

@Component({ selector: 'spec-shift-writer', template: '' })
class ShiftWriter {
  constructor() {
    inject(DocxNavigationLayout).setShift(128);
  }
}

@Component({
  selector: 'spec-review-rail-host',
  imports: [
    DocxEditorRootDirective,
    DocxEditorViewportComponent,
    DocxEditorContentComponent,
    DocxEditorLoadingComponent,
    DocxEditorNavigationComponent,
    DocxEditorHorizontalRulerComponent,
    RailRegistrar,
    DynamicRail,
    ShiftWriter,
  ],
  changeDetection: ChangeDetectionStrategy.OnPush,
  template: `<ng-container docxEditorRoot [document]="bytes" [modules]="modules">
    @if (rail()) {
      <spec-rail-registrar />
    }
    @if (dynamic) {
      <spec-dynamic-rail />
    }
    @if (shiftWriter) {
      <spec-shift-writer />
    }
    @if (navigation) {
      <docx-editor-navigation />
    }
    <docx-editor-horizontal-ruler />
    <div style="position: relative">
      <docx-editor-loading when overlay />
      <docx-editor-viewport><docx-editor-content /></docx-editor-viewport>
    </div>
  </ng-container>`,
})
class ReviewRailHost {
  readonly bytes = docx(paragraph('Review'));
  readonly modules = [REVIEW_MODULE];
  readonly rail = signal(false);
  dynamic = false;
  shiftWriter = false;
  navigation = false;
  readonly root = viewChild.required(DocxEditorRootDirective);
  editor(): DocxEditorInstance {
    return engineOf(this.root().context.editor());
  }
}

describe('docx-editor-viewport review rail', () => {
  let fixture: ComponentFixture<ReviewRailHost> | undefined;

  beforeEach(() => configureZoneless());
  afterEach(() => {
    fixture?.destroy();
    fixture = undefined;
    railUnregister = undefined;
    document.body.replaceChildren();
    TestBed.resetTestingModule();
  });

  async function mount(setup: (host: ReviewRailHost) => void = () => {}) {
    fixture = TestBed.createComponent(ReviewRailHost);
    setup(fixture.componentInstance);
    document.body.appendChild(fixture.nativeElement);
    await settle(fixture, 4);
    const container: HTMLElement = fixture.nativeElement;
    const scroller = container.querySelector<HTMLElement>('[data-testid="docx-editor-scroll"]');
    expect(scroller).not.toBeNull();
    return { host: fixture.componentInstance, container, scroller: scroller! };
  }

  test('omits data-review-pane when no rail is mounted', async () => {
    const { scroller } = await mount();
    expect(scroller.hasAttribute('data-review-pane')).toBe(false);
    expect(scroller.style.getPropertyValue('--docx-review-gutter')).toBe('');
    expect(scroller.style.getPropertyValue('--docx-review-gutter-start')).toBe('');
    expect(scroller.style.getPropertyValue('--docx-review-strip')).toBe('');
  });

  test('sets data-review-pane and nav shift when a rail mounts', async () => {
    const { host, container, scroller } = await mount((h) => {
      h.rail.set(true);
      h.navigation = true;
    });
    host.editor().exec({ type: 'toggleReviewPane' });
    await settle(fixture!, 4);
    expect(scroller.getAttribute('data-review-pane')).toBe('open');
    const shift = scroller.style.getPropertyValue('--docx-nav-shift');
    expect(shift).not.toBe('');
    expect(Number.parseFloat(shift)).toBeGreaterThanOrEqual(0);
    // jsdom measures no width, so the column keeps its stylesheet fallback: the full column.
    expect(scroller.style.getPropertyValue('--docx-review-gutter')).toBe('316px');
    expect(scroller.style.getPropertyValue('--docx-review-gutter-start')).toBe('0px');
    expect(scroller.style.getPropertyValue('--docx-review-strip')).toBe('88px');
    const loading = container.querySelector<HTMLElement>('.docx-editor__loading');
    expect(
      loading?.querySelector('.docx-paginated-surface > .docx-pages > .docx-page')
    ).not.toBeNull();
  });

  test('a closed pane reserves the mirrored strip, and the ruler frame narrows with it', async () => {
    const { host, container, scroller } = await mount((h) => h.rail.set(true));
    const frame = () => container.querySelector<HTMLElement>('.docx-ruler-frame');
    const open = host.editor().snapshot().reviewPaneOpen ?? true;
    if (open) {
      host.editor().exec({ type: 'toggleReviewPane' });
      await settle(fixture!, 4);
    }
    expect(scroller.getAttribute('data-review-pane')).toBe('closed');
    expect(scroller.style.getPropertyValue('--docx-review-gutter')).toBe('44px');
    expect(scroller.style.getPropertyValue('--docx-review-gutter-start')).toBe('44px');
    expect(frame()?.style.paddingLeft).toBe('44px');
    expect(frame()?.style.paddingRight).toBe('44px');

    host.editor().exec({ type: 'toggleReviewPane' });
    await settle(fixture!, 4);
    expect(frame()?.style.paddingLeft).toBe('0px');
    expect(frame()?.style.paddingRight).toBe('316px');

    host.rail.set(false);
    await settle(fixture!, 4);
    expect(scroller.hasAttribute('data-review-pane')).toBe(false);
    expect(frame()?.style.paddingRight).toBe('0px');
  });

  test('clears data-review-pane when a rail unregisters while the viewport stays', async () => {
    const { scroller } = await mount((h) => (h.dynamic = true));
    expect(scroller.hasAttribute('data-review-pane')).toBe(true);
    railUnregister?.();
    await settle(fixture!, 4);
    expect(scroller.hasAttribute('data-review-pane')).toBe(false);
    // A second release does not take another column's claim.
    railUnregister?.();
  });

  test('applies nav shift to the viewport but keeps the loading page centred', async () => {
    const { container, scroller } = await mount((h) => (h.shiftWriter = true));
    expect(scroller.style.getPropertyValue('--docx-nav-shift')).toBe('128px');
    const loading = container.querySelector<HTMLElement>('.docx-editor__loading');
    expect(
      loading?.querySelector('.docx-paginated-surface > .docx-pages > .docx-page')
    ).not.toBeNull();
  });

  test('a host dir="rtl" puts the review column at the left', async () => {
    const { container, scroller } = await mount((h) => h.rail.set(true));
    (container as HTMLElement).setAttribute('dir', 'rtl');
    await settle(fixture!, 4);
    expect(scroller.getAttribute('data-chrome-dir')).toBe('rtl');
    expect(scroller.getAttribute('data-review-side')).toBe('left');
  });
});

describe('ReviewRailContext outside a root', () => {
  beforeEach(() => configureZoneless());
  afterEach(() => TestBed.resetTestingModule());

  test('gives a detached registry that serves no request', () => {
    const rail = TestBed.runInInjectionContext(() => inject(ReviewRailContext));
    expect(rail().mounted).toBe(0);
    expect(rail().requestCommentDraft()).toBe(false);
    rail().register()();
  });
});
