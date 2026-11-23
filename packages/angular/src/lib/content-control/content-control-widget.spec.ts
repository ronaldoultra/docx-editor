// Task 9.3: the claims of packages/vue/test/content-control-widget-parts.test.ts. The packaged
// calendar, the checkbox pass-through, the parts (class, data-*, hidden, asChild), and the draft
// state.
import { ChangeDetectionStrategy, Component, signal, type Type } from '@angular/core';
import { TestBed, type ComponentFixture } from '@angular/core/testing';
import type { ContentControlWidgetSession } from '@docx-editor.dev/core/editor';
import { afterEach, beforeEach, describe, expect, test } from 'vitest';
import { configureZoneless, settle } from '../../testing/harness';
import {
  DocxContentControlWidgetCancelDirective,
  DocxContentControlWidgetPartComponent,
  DocxContentControlWidgetPartDirective,
} from './content-control-widget-parts';
import {
  injectContentControlWidget,
  type ContentControlWidgetState,
} from './content-control-widget-state';
import { DocxEditorContentControlWidgetComponent } from './content-control-widget.component';

function session(
  kind: ContentControlWidgetSession['kind'],
  value: string,
  items: ContentControlWidgetSession['items'] = []
) {
  const abort = new AbortController();
  const writes: string[] = [];
  const instance: ContentControlWidgetSession = {
    controlId: 'sdt:1',
    kind,
    items,
    value,
    locale: 'en-US',
    anchor: null,
    signal: abort.signal,
    canApply: () => !abort.signal.aborted,
    apply: (next) => {
      writes.push(next);
      abort.abort();
      return true;
    },
    cancel: () => abort.abort(),
  };
  return { session: instance, abort, writes };
}

/** The session that the next host renders. */
let current: ContentControlWidgetSession;

@Component({
  selector: 'spec-cc-widget-host',
  imports: [DocxEditorContentControlWidgetComponent],
  changeDetection: ChangeDetectionStrategy.OnPush,
  template: `<docx-editor-content-control-widget [session]="session()" />`,
})
class PlainHost {
  readonly session = signal(current);
}

/** A host part that confirms a checkbox toggle. */
@Component({
  selector: 'spec-cc-confirm',
  template: `<button type="button" (click)="toggle()">confirm {{ widget.kind() }}</button>`,
})
class ConfirmComponent {
  readonly widget: ContentControlWidgetState = injectContentControlWidget();
  toggle(): void {
    this.widget.apply(this.widget.value() === 'true' ? 'false' : 'true');
  }
}

@Component({
  selector: 'spec-cc-confirm-host',
  imports: [DocxEditorContentControlWidgetComponent, ConfirmComponent],
  changeDetection: ChangeDetectionStrategy.OnPush,
  template: `<docx-editor-content-control-widget [session]="session()" [preset]="false">
    <spec-cc-confirm />
  </docx-editor-content-control-widget>`,
})
class ConfirmHost {
  readonly session = signal(current);
}

@Component({
  selector: 'spec-cc-parts-host',
  imports: [
    DocxEditorContentControlWidgetComponent,
    DocxContentControlWidgetPartComponent,
    DocxContentControlWidgetPartDirective,
    DocxContentControlWidgetCancelDirective,
  ],
  changeDetection: ChangeDetectionStrategy.OnPush,
  template: `<docx-editor-content-control-widget
    [session]="session()"
    className="brand"
    [preset]="false"
  >
    <ng-template
      docxContentControlWidgetPart="list"
      className="brand-list"
      [attributes]="{ 'data-testid': 'list' }"
      keepContent
    />
    <ng-template docxContentControlWidgetPart="error" hidden />
    <ng-template docxContentControlWidgetPart="cancel" asChild>
      <a href="#close" docxContentControlWidgetCancel>Close it</a>
    </ng-template>
    <docx-editor-content-control-widget-part name="list" />
    <docx-editor-content-control-widget-part name="error" />
    <docx-editor-content-control-widget-part name="cancel" />
  </docx-editor-content-control-widget>`,
})
class PartsHost {
  readonly session = signal(current);
}

/** Records the widget state, and renders the error part. */
@Component({
  selector: 'spec-cc-probe',
  imports: [DocxContentControlWidgetPartComponent],
  template: `<docx-editor-content-control-widget-part name="error" />`,
})
class ProbeComponent {
  static widget: ContentControlWidgetState | undefined;
  constructor() {
    ProbeComponent.widget = injectContentControlWidget();
  }
}

@Component({
  selector: 'spec-cc-probe-host',
  imports: [DocxEditorContentControlWidgetComponent, ProbeComponent],
  changeDetection: ChangeDetectionStrategy.OnPush,
  template: `<docx-editor-content-control-widget [session]="session()" [preset]="false">
    <spec-cc-probe />
  </docx-editor-content-control-widget>`,
})
class ProbeHost {
  readonly session = signal(current);
}

async function mount<T>(
  host: Type<T>,
  instance: ContentControlWidgetSession
): Promise<{ fixture: ComponentFixture<T>; container: HTMLElement }> {
  current = instance;
  const fixture = TestBed.createComponent(host);
  const container = fixture.nativeElement as HTMLElement;
  document.body.append(container);
  await settle(fixture, 2);
  return { fixture, container };
}

function key(target: Element, name: string): void {
  target.dispatchEvent(
    new KeyboardEvent('keydown', { bubbles: true, cancelable: true, key: name })
  );
}

describe('<docx-editor-content-control-widget>', () => {
  beforeEach(() => configureZoneless());
  afterEach(() => document.body.replaceChildren());

  test('month navigation keeps focus and closing restores the opener', async () => {
    const opener = document.createElement('button');
    document.body.append(opener);
    opener.focus();
    const { fixture, container } = await mount(PlainHost, session('date', '2026-09-08').session);
    const next = container.querySelector<HTMLButtonElement>('[data-docx-part="nextMonth"]')!;
    next.focus();
    next.click();
    await settle(fixture, 2);
    expect(document.activeElement).toBe(next);
    key(next, 'Escape');
    await settle(fixture, 2);
    expect(document.activeElement).toBe(opener);
  });

  test('a date session renders the packaged calendar on the authored month', async () => {
    const date = session('date', '2026-09-08T00:00:00Z');
    const { fixture, container } = await mount(PlainHost, date.session);
    const popup = container.querySelector<HTMLElement>('[data-docx-popup]')!;
    expect(popup.dataset['kind']).toBe('date');
    expect(popup.querySelector('input[type=date]')).toBeNull();
    expect(popup.querySelector('[data-docx-part=month]')).not.toBeNull();
    expect(popup.querySelector('[data-docx-part=input]')).not.toBeNull();
    expect(popup.querySelector('[data-docx-part="title"]')?.textContent).toBe('September 2026');
    expect(popup.querySelectorAll('[data-docx-part="day"]')).toHaveLength(42);
    expect(popup.querySelectorAll('[role="row"]')).toHaveLength(6);
    expect(popup.querySelectorAll('[role="gridcell"][tabindex="0"]')).toHaveLength(1);
    expect(popup.querySelectorAll('[data-docx-part="weekdays"] > span')).toHaveLength(7);
    expect(popup.querySelector<HTMLElement>('[data-docx-part="day"]')?.dataset['iso']).toBe(
      '2026-08-30'
    );
    const selected = popup.querySelector<HTMLElement>('[data-selected]')!;
    expect(selected.dataset['iso']).toBe('2026-09-08');
    expect(document.activeElement).toBe(selected);

    popup.querySelector<HTMLElement>('[data-docx-part="nextMonth"]')!.click();
    await settle(fixture, 2);
    expect(popup.querySelector('[data-docx-part="title"]')?.textContent).toBe('October 2026');

    popup.querySelector<HTMLElement>('[data-iso="2026-10-15"]')!.click();
    await settle(fixture, 2);
    expect(date.writes).toEqual(['2026-10-15']);
    expect(container.querySelector('[data-docx-popup]')).toBeNull();
  });

  test('Today commits the current date and arrow keys roam across a month edge', async () => {
    const date = session('date', '2026-09-01');
    const { fixture, container } = await mount(PlainHost, date.session);
    const popup = container.querySelector<HTMLElement>('[data-docx-popup]')!;
    key(popup.querySelector('[data-iso="2026-09-01"]')!, 'ArrowLeft');
    await settle(fixture, 2);
    expect(popup.querySelector('[data-docx-part="title"]')?.textContent).toBe('August 2026');
    expect(document.activeElement).toBe(popup.querySelector('[data-iso="2026-08-31"]'));

    popup.querySelector<HTMLElement>('[data-docx-part="today"]')!.click();
    const today = new Date();
    const iso = `${today.getFullYear()}-${String(today.getMonth() + 1).padStart(2, '0')}-${String(
      today.getDate()
    ).padStart(2, '0')}`;
    expect(date.writes).toEqual([iso]);
  });

  test('a checkbox session applies its toggle at once and renders nothing', async () => {
    const box = session('checkbox', 'false');
    const { container } = await mount(PlainHost, box.session);
    expect(container.querySelector('[data-docx-popup]')).toBeNull();
    expect(box.writes).toEqual(['true']);
  });

  test('a host intercepts a checkbox by rendering its own content', async () => {
    const box = session('checkbox', 'true');
    const { container } = await mount(ConfirmHost, box.session);
    expect(box.writes).toEqual([]);
    const button = [...container.querySelectorAll('button')].find(
      (node) => node.textContent === 'confirm checkbox'
    )!;
    button.click();
    expect(box.writes).toEqual(['false']);
  });

  test('parts take class, data-*, hidden and asChild without losing their wiring', async () => {
    const list = session('dropdown', 'b', [
      { displayText: 'Alpha', value: 'a' },
      { displayText: 'Bravo', value: 'b' },
    ]);
    const { container } = await mount(PartsHost, list.session);
    const popup = container.querySelector<HTMLElement>('[data-docx-popup]')!;
    expect(popup.className).toBe('docx-content-control-widget-popup brand');
    const listElement = container.querySelector<HTMLElement>('[data-testid="list"]')!;
    expect(listElement.className).toBe('docx-content-control-menu-list brand-list');
    expect(listElement.getAttribute('role')).toBe('listbox');
    const options = [...listElement.querySelectorAll<HTMLButtonElement>('[role="option"]')];
    expect(options.map((option) => option.getAttribute('aria-selected'))).toEqual([
      'false',
      'true',
    ]);
    const close = [...container.querySelectorAll('a')].find(
      (node) => node.textContent?.trim() === 'Close it'
    )!;
    expect(close.className).toBe('');
    expect(close.getAttribute('data-docx-part')).toBe('cancel');
    options[0]!.click();
    expect(list.writes).toEqual(['a']);
  });

  test('a combo box takes free text through its input and Enter', async () => {
    const combo = session('comboBox', 'M', [{ displayText: 'Small', value: 'S' }]);
    const { fixture, container } = await mount(PlainHost, combo.session);
    const input = container.querySelector<HTMLInputElement>('[data-docx-part="input"]')!;
    expect(input.value).toBe('M');
    input.value = 'Extra large';
    input.dispatchEvent(new Event('input', { bubbles: true }));
    await settle(fixture, 2);
    key(input, 'Enter');
    expect(combo.writes).toEqual(['Extra large']);
  });

  test('an empty gallery announces its state and takes keyboard focus', async () => {
    const { container } = await mount(PlainHost, session('buildingBlockGallery', '').session);
    const note = container.querySelector<HTMLElement>('[data-docx-part=empty]')!;
    expect(note.textContent).toContain('no building blocks');
    expect(document.activeElement).toBe(note);
  });

  test('picture reads are bounded and failures resolve false with retry feedback', async () => {
    const picture = session('picture', 'drawing');
    let reads = 0;
    let writes = 0;
    const { fixture, container } = await mount(ProbeHost, {
      ...picture.session,
      replaceImage: async () => {
        writes++;
        return false;
      },
    });
    const widget = ProbeComponent.widget!;
    const oversized = {
      size: 32 * 1024 * 1024 + 1,
      arrayBuffer: async () => {
        reads++;
        return new ArrayBuffer(0);
      },
    } as unknown as Blob;
    expect(await widget.replaceImage(oversized)).toBe(false);
    expect(reads).toBe(0);
    expect(writes).toBe(0);
    const unreadable = {
      size: 2,
      arrayBuffer: async () => {
        throw new Error('read failed');
      },
    } as unknown as Blob;
    expect(await widget.replaceImage(unreadable)).toBe(false);
    await settle(fixture, 2);
    expect(widget.refused()).toBe(true);
    expect(container.querySelector('[data-docx-part="error"]')?.getAttribute('role')).toBe('alert');
  });
});
