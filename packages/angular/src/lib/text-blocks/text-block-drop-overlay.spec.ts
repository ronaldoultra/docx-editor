// Task 2.2: the invalid drop overlay. It outlines `invalidRect`, shows the translated reason in
// a status badge, and clears when the target becomes valid or absent.
import { ChangeDetectionStrategy, Component, signal } from '@angular/core';
import { TestBed } from '@angular/core/testing';
import { afterEach, beforeEach, describe, expect, test } from 'vitest';
import { configureZoneless, settle } from '../../testing/harness';
import type { DocxTextBlockDropTarget } from './text-block-insert';
import { DocxEditorTextBlockDropOverlayComponent } from './text-block-drop-overlay.component';

@Component({
  selector: 'docx-test-text-block-drop-overlay-host',
  changeDetection: ChangeDetectionStrategy.OnPush,
  imports: [DocxEditorTextBlockDropOverlayComponent],
  template: `<docx-editor-text-block-drop-overlay [target]="target()" [point]="point()" />`,
})
class OverlayHost {
  readonly target = signal<DocxTextBlockDropTarget | null>(null);
  readonly point = signal<{ x: number; y: number } | null>(null);
}

async function mount() {
  const fixture = TestBed.createComponent(OverlayHost);
  document.body.append(fixture.nativeElement as HTMLElement);
  await settle(fixture, 2);
  const root = fixture.nativeElement as HTMLElement;
  return {
    fixture,
    host: fixture.componentInstance,
    rect: () => root.querySelector<HTMLElement>('[data-docx-text-block-invalid-rect]'),
    status: () => root.querySelector<HTMLElement>('[data-docx-text-block-drop-status]')!,
  };
}

describe('docx-editor-text-block-drop-overlay', () => {
  beforeEach(() => configureZoneless());
  afterEach(() => document.body.replaceChildren());

  test('keeps an empty status region while no target is invalid', async () => {
    const view = await mount();
    expect(view.rect()).toBeNull();
    expect(view.status().getAttribute('role')).toBe('status');
    expect(view.status().getAttribute('aria-live')).toBe('polite');
    expect(view.status().textContent).toBe('');
    expect(view.status().style.display).toBe('none');
  });

  test('outlines invalidRect and shows the translated reason near the pointer', async () => {
    const view = await mount();
    view.host.target.set({
      valid: false,
      reason: 'insideTable',
      invalidRect: { left: 10, top: 20, width: 300, height: 120 },
    });
    view.host.point.set({ x: 50, y: 60 });
    await settle(view.fixture, 2);

    const rect = view.rect()!;
    expect(rect.style.position).toBe('fixed');
    expect(rect.style.pointerEvents).toBe('none');
    expect([rect.style.left, rect.style.top, rect.style.width, rect.style.height]).toEqual([
      '10px',
      '20px',
      '300px',
      '120px',
    ]);
    expect(view.status().textContent).toBe('You cannot insert blocks inside a table');
    expect(view.status().style.display).toBe('block');
    expect([view.status().style.left, view.status().style.top]).toEqual(['64px', '74px']);
    const overlay = (view.fixture.nativeElement as HTMLElement).querySelector(
      'docx-editor-text-block-drop-overlay'
    )!;
    expect(overlay.getAttribute('contenteditable')).toBe('false');
  });

  test('shows the reason without a box when invalidRect is absent', async () => {
    const view = await mount();
    view.host.target.set({ valid: false, reason: 'outsidePage' });
    await settle(view.fixture, 2);
    expect(view.rect()).toBeNull();
    expect(view.status().textContent).toBe('Drop the block on a page');
  });

  test('clears when the target becomes valid or absent', async () => {
    const view = await mount();
    view.host.target.set({
      valid: false,
      reason: 'readOnly',
      invalidRect: { left: 0, top: 0, width: 10, height: 10 },
    });
    await settle(view.fixture, 2);
    expect(view.rect()).not.toBeNull();

    view.host.target.set({ valid: true, position: { part: 'p', paragraphId: 'x', offset: 0 } });
    await settle(view.fixture, 2);
    expect(view.rect()).toBeNull();
    expect(view.status().textContent).toBe('');

    view.host.target.set(null);
    await settle(view.fixture, 2);
    expect(view.status().style.display).toBe('none');
  });
});
