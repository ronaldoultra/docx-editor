// Task 9.5c: the unsupported-element registry and parts. Ports the claims of the Vue
// `unsupported-elements.test.ts`: custom content keeps its injection context and cleans up on
// repaint, on empty content, and on destroy; `<docx-editor>` customizes the sample chart;
// declarations update in place and give the fallback back; the first matching declaration wins
// and keeps its priority; a layout change updates the rule; one alternative-content drawing is
// one occurrence; rendered drawing previews opt in with `includePartial`.
import {
  ChangeDetectionStrategy,
  Component,
  DestroyRef,
  InjectionToken,
  input,
  inject,
  signal,
  viewChild,
  type Type,
} from '@angular/core';
import { TestBed, type ComponentFixture } from '@angular/core/testing';
import type { UnsupportedElement, UnsupportedElementLayout } from '@docx-editor.dev/core/editor';
import { afterEach, beforeEach, describe, expect, test } from 'vitest';
import { configureZoneless, engineOf, settle } from '../../testing/harness';
import {
  alternateChartDocx,
  previewShapeDocx,
  unsupportedChartDocx,
} from '../../testing/unsupported';
import { DocxEditorContentComponent } from '../content.component';
import { DocxEditorComponent } from '../docx-editor.component';
import { DocxEditorRootDirective } from '../root.directive';
import { DocxEditorViewportComponent } from '../viewport.component';
import { DocxEditorUnsupportedElementDirective } from './unsupported-element.directive';
import { UnsupportedElementRegistry } from './unsupported-element-registry';

const CHART = unsupportedChartDocx();
const LABEL = '.docx-drawing-placeholder-label';
const HOST_CONTEXT = new InjectionToken<string>('spec-host-context');

const ROOT_PARTS = [
  DocxEditorRootDirective,
  DocxEditorViewportComponent,
  DocxEditorContentComponent,
] as const;

async function mount<T>(type: Type<T>): Promise<{
  fixture: ComponentFixture<T>;
  container: HTMLElement;
}> {
  const fixture = TestBed.createComponent(type);
  const container = fixture.nativeElement as HTMLElement;
  document.body.append(container);
  await settle(fixture);
  return { fixture, container };
}

/** Settle until `done` holds, or fail after the deadline. */
async function settleUntil(
  fixture: ComponentFixture<unknown>,
  done: () => boolean,
  what: string
): Promise<void> {
  const deadline = Date.now() + 4_000;
  while (!done()) {
    if (Date.now() > deadline) throw new Error(`the condition did not hold in time: ${what}`);
    await settle(fixture, 1);
    await new Promise((resolve) => setTimeout(resolve, 10));
  }
}

const query = (container: Element, selector: string) =>
  container.querySelector<HTMLElement>(selector);

/** A custom control that reads the host's injection context and counts its life. */
@Component({
  selector: 'spec-unsupported-custom',
  changeDetection: ChangeDetectionStrategy.OnPush,
  template: `<button type="button" data-testid="custom" (click)="onClick()">
    {{ context }}
  </button>`,
})
class CustomComponent {
  static created = 0;
  static destroyed = 0;
  readonly context = inject(HOST_CONTEXT);
  static clicks = 0;
  onClick(): void {
    CustomComponent.clicks++;
  }
  constructor() {
    CustomComponent.created++;
    inject(DestroyRef).onDestroy(() => CustomComponent.destroyed++);
  }
}

@Component({
  selector: 'spec-unsupported-elements',
  imports: [...ROOT_PARTS, DocxEditorUnsupportedElementDirective, CustomComponent],
  changeDetection: ChangeDetectionStrategy.OnPush,
  providers: [{ provide: HOST_CONTEXT, useValue: 'from host' }],
  template: `<ng-container docxEditorRoot [document]="bytes">
    <docx-editor-viewport><docx-editor-content /></docx-editor-viewport>
    <ng-template docxEditorUnsupportedElement>
      @if (custom()) {
        <spec-unsupported-custom />
      }
    </ng-template>
  </ng-container>`,
})
class ElementsHost {
  readonly bytes = CHART;
  readonly custom = signal(true);
  readonly root = viewChild.required(DocxEditorRootDirective);
}

@Component({
  selector: 'spec-unsupported-label',
  changeDetection: ChangeDetectionStrategy.OnPush,
  template: `<button type="button" data-testid="label">{{ context }}:{{ label() }}</button>`,
})
class CustomLabelComponent {
  readonly label = input<string | null | undefined>(undefined);
  readonly context = inject(HOST_CONTEXT);
}

@Component({
  selector: 'spec-unsupported-packaged',
  imports: [DocxEditorComponent, DocxEditorUnsupportedElementDirective, CustomLabelComponent],
  changeDetection: ChangeDetectionStrategy.OnPush,
  providers: [{ provide: HOST_CONTEXT, useValue: 'host' }],
  template: `<docx-editor [document]="bytes" [chrome]="false">
    @if (declared()) {
      <ng-template docxEditorUnsupportedElement let-element>
        @if (visible()) {
          <spec-unsupported-label [label]="text() ?? element.drawing?.placeholderGraphicKind" />
        }
      </ng-template>
    }
  </docx-editor>`,
})
class PackagedHost {
  readonly bytes = CHART;
  readonly declared = signal(true);
  readonly visible = signal(true);
  readonly text = signal<string | undefined>(undefined);
}

describe('custom content over unsupported content', () => {
  beforeEach(() => {
    configureZoneless();
    CustomComponent.created = 0;
    CustomComponent.destroyed = 0;
    CustomComponent.clicks = 0;
  });
  afterEach(() => document.body.replaceChildren());

  test('keeps its injection context, and cleans up on repaint, empty content, and destroy', async () => {
    const { fixture, container } = await mount(ElementsHost);
    const host = fixture.componentInstance;
    await settleUntil(fixture, () => !!query(container, '[data-testid="custom"]'), 'custom');
    expect(query(container, '[data-testid="custom"]')!.textContent?.trim()).toBe('from host');
    expect(query(container, LABEL)!.hidden).toBe(true);
    query(container, '[data-testid="custom"]')!.click();
    expect(CustomComponent.clicks).toBe(1);

    engineOf(host.root().context.editor()).load(unsupportedChartDocx());
    await settleUntil(fixture, () => CustomComponent.destroyed >= 1, 'repaint');
    await settleUntil(fixture, () => !!query(container, '[data-testid="custom"]'), 'remount');
    expect(query(container, LABEL)!.hidden).toBe(true);

    host.custom.set(false);
    await settle(fixture);
    expect(query(container, '[data-testid="custom"]')).toBeNull();
    expect(query(container, LABEL)!.hidden).toBe(false);

    host.custom.set(true);
    await settle(fixture);
    const label = query(container, LABEL)!;
    expect(label.hidden).toBe(true);
    fixture.destroy();
    // The engine can repaint more than once, so count controls, not repaints.
    expect(CustomComponent.destroyed).toBe(CustomComponent.created);
    expect(label.hidden).toBe(false);
  });

  test('<docx-editor> customizes the sample chart', async () => {
    const { fixture, container } = await mount(PackagedHost);
    await settleUntil(fixture, () => !!query(container, '[data-testid="label"]'), 'label');
    expect(query(container, '[data-testid="label"]')!.textContent).toBe('host:chart');
    expect(query(container, LABEL)!.hidden).toBe(true);
    fixture.destroy();
  });

  test('a declaration updates in place, and gives the fallback back for empty content', async () => {
    const { fixture, container } = await mount(PackagedHost);
    const host = fixture.componentInstance;
    await settleUntil(fixture, () => !!query(container, '[data-testid="label"]'), 'label');
    const fallback = query(container, LABEL)!;
    const button = query(container, '[data-testid="label"]')!;

    host.text.set('second');
    await settle(fixture);
    expect(query(container, '[data-testid="label"]')).toBe(button);
    expect(button.textContent).toBe('host:second');
    expect(fallback.hidden).toBe(true);

    host.visible.set(false);
    await settle(fixture);
    expect(query(container, '[data-testid="label"]')).toBeNull();
    expect(fallback.hidden).toBe(false);

    host.visible.set(true);
    await settle(fixture);
    expect(fallback.hidden).toBe(true);

    host.declared.set(false);
    await settle(fixture);
    expect(query(container, '[data-testid="label"]')).toBeNull();
    expect(fallback.hidden).toBe(false);

    host.declared.set(true);
    await settleUntil(fixture, () => !!query(container, '[data-testid="label"]'), 'again');
    expect(fallback.hidden).toBe(true);
    fixture.destroy();
  });

  test('a root declaration gives the fallback back for comment-only content', async () => {
    @Component({
      selector: 'spec-unsupported-root',
      imports: [...ROOT_PARTS, DocxEditorUnsupportedElementDirective],
      changeDetection: ChangeDetectionStrategy.OnPush,
      template: `<ng-container docxEditorRoot [document]="bytes">
        <docx-editor-viewport><docx-editor-content /></docx-editor-viewport>
        <ng-template docxEditorUnsupportedElement let-element>
          @if (visible()) {
            <button type="button" data-testid="content-custom">{{ element.label }}</button>
          }
        </ng-template>
      </ng-container>`,
    })
    class Host {
      readonly bytes = CHART;
      readonly visible = signal(true);
    }
    const { fixture, container } = await mount(Host);
    await settleUntil(fixture, () => !!query(container, '[data-testid="content-custom"]'), 'x');
    const fallback = query(container, LABEL)!;
    expect(query(container, '[data-testid="content-custom"]')!.textContent).toBe(
      fallback.textContent
    );
    expect(fallback.hidden).toBe(true);
    fixture.componentInstance.visible.set(false);
    await settle(fixture);
    expect(fallback.hidden).toBe(false);
    expect(query(container, '[data-testid="content-custom"]')).toBeNull();
    fixture.destroy();
  });
});

describe('docxEditorUnsupportedElement declarations', () => {
  beforeEach(() => configureZoneless());
  afterEach(() => document.body.replaceChildren());

  test('the first match wins, and keeps its priority on updates', async () => {
    @Component({
      selector: 'spec-unsupported-priority',
      imports: [...ROOT_PARTS, DocxEditorUnsupportedElementDirective],
      changeDetection: ChangeDetectionStrategy.OnPush,
      template: `<ng-container docxEditorRoot [document]="bytes">
        <docx-editor-viewport><docx-editor-content /></docx-editor-viewport>
        @if (mounted()) {
          <ng-template docxEditorUnsupportedElement [match]="matches() ? all : none">
            <button type="button">local</button>
          </ng-template>
        }
        <!-- In an @if too, so that it registers after the declaration above. -->
        @if (true) {
          <ng-template docxEditorUnsupportedElement><b>catch-all</b></ng-template>
        }
      </ng-container>`,
    })
    class Host {
      readonly bytes = CHART;
      readonly mounted = signal(true);
      readonly matches = signal(false);
      readonly all = () => true;
      readonly none = () => false;
    }
    const { fixture, container } = await mount(Host);
    const host = fixture.componentInstance;
    await settleUntil(fixture, () => !!query(container, 'b'), 'catch-all');
    const fallback = query(container, LABEL)!;
    expect(query(container, 'b')!.textContent).toBe('catch-all');

    host.matches.set(true);
    await settleUntil(fixture, () => !!query(container, 'button'), 'local');
    expect(query(container, 'button')!.textContent).toBe('local');
    expect(query(container, 'b')).toBeNull();
    expect(fallback.hidden).toBe(true);

    host.mounted.set(false);
    await settleUntil(fixture, () => !!query(container, 'b'), 'catch-all again');
    expect(query(container, 'button')).toBeNull();
    expect(query(container, LABEL)!.hidden).toBe(true);
    const label = query(container, LABEL)!;
    fixture.destroy();
    expect(label.hidden).toBe(false);
  });

  test('a new layout updates the rule, and a destroyed declaration removes it', async () => {
    @Component({
      selector: 'spec-unsupported-registry-probe',
      changeDetection: ChangeDetectionStrategy.OnPush,
      template: '',
    })
    class Probe {
      readonly registry = inject(UnsupportedElementRegistry);
    }
    @Component({
      selector: 'spec-unsupported-layout',
      imports: [DocxEditorRootDirective, DocxEditorUnsupportedElementDirective, Probe],
      changeDetection: ChangeDetectionStrategy.OnPush,
      template: `<ng-container docxEditorRoot>
        @if (declared()) {
          <ng-template docxEditorUnsupportedElement [layout]="layout()"></ng-template>
        }
        <spec-unsupported-registry-probe />
      </ng-container>`,
    })
    class Host {
      readonly declared = signal(true);
      readonly layout = signal<UnsupportedElementLayout>({ width: 50, height: 20 });
      readonly probe = viewChild.required(Probe);
    }
    const { fixture } = await mount(Host);
    const host = fixture.componentInstance;
    const registry = host.probe().registry;
    expect(registry.current()[0]?.layout).toEqual({ width: 50, height: 20 });
    host.layout.set({ width: 80, height: 40 });
    await settle(fixture);
    expect(registry.current()[0]?.layout).toEqual({ width: 80, height: 40 });
    host.declared.set(false);
    await settle(fixture);
    expect(registry.current()).toEqual([]);
    fixture.destroy();
  });

  test('outside a root, it throws', () => {
    @Component({
      selector: 'spec-unsupported-orphan',
      imports: [DocxEditorUnsupportedElementDirective],
      template: '<ng-template docxEditorUnsupportedElement></ng-template>',
    })
    class Host {}
    expect(() => TestBed.createComponent(Host)).toThrow(/docxEditorRoot/);
  });
});

describe('drawings', () => {
  beforeEach(() => configureZoneless());
  afterEach(() => document.body.replaceChildren());

  test('one alternative-content drawing is one occurrence, and its fallback comes back', async () => {
    @Component({
      selector: 'spec-unsupported-alternate',
      imports: [DocxEditorComponent, DocxEditorUnsupportedElementDirective],
      changeDetection: ChangeDetectionStrategy.OnPush,
      template: `<docx-editor [document]="bytes" [chrome]="false">
        <ng-template docxEditorUnsupportedElement let-element>
          {{ capture(element) }}
          @if (custom()) {
            <img alt="Server drawing preview" src="/preview.png" />
          }
        </ng-template>
      </docx-editor>`,
    })
    class Host {
      readonly bytes = alternateChartDocx();
      readonly custom = signal(true);
      captured: UnsupportedElement | undefined;
      capture(element: UnsupportedElement): string {
        this.captured = element;
        return '';
      }
    }
    const { fixture, container } = await mount(Host);
    const host = fixture.componentInstance;
    await settleUntil(
      fixture,
      () => !!query(container, 'img[alt="Server drawing preview"]'),
      'img'
    );
    expect(container.querySelectorAll('[data-docx-unsupported]')).toHaveLength(1);
    const captured = host.captured;
    expect(captured?.source?.localName).toBe('AlternateContent');
    expect(captured?.ownerPartName).toBe('/word/document.xml');
    expect(captured?.drawing?.placeholderGraphicKind).toBe('chart');
    expect(
      captured?.source?.children.map((child) => (child.kind === 'textValue' ? '' : child.localName))
    ).toEqual(['Choice', 'Fallback']);
    const label = query(container, LABEL)!;
    expect(label.hidden).toBe(true);
    host.custom.set(false);
    await settle(fixture);
    expect(label.hidden).toBe(false);
    expect(query(container, 'img[alt="Server drawing preview"]')).toBeNull();
    fixture.destroy();
  });

  test('rendered drawing previews opt in, and give the native graphic back', async () => {
    @Component({
      selector: 'spec-unsupported-partial',
      imports: [DocxEditorComponent, DocxEditorUnsupportedElementDirective],
      changeDetection: ChangeDetectionStrategy.OnPush,
      template: `<docx-editor [document]="bytes" [chrome]="false">
        <ng-template docxEditorUnsupportedElement><b>Placeholder only</b></ng-template>
        <ng-template docxEditorUnsupportedElement [includePartial]="include()" [match]="hasIssues">
          @if (show()) {
            <img alt="External preview" src="/preview.png" />
          }
        </ng-template>
      </docx-editor>`,
    })
    class Host {
      readonly bytes = previewShapeDocx('<a:effectLst><a:blur rad="127000"/></a:effectLst>');
      readonly include = signal(false);
      readonly show = signal(true);
      readonly hasIssues = (element: UnsupportedElement) => !!element.drawingIssues?.length;
    }
    const { fixture, container } = await mount(Host);
    const host = fixture.componentInstance;
    await settleUntil(fixture, () => !!query(container, 'svg'), 'svg');
    expect(query(container, 'img[alt="External preview"]')).toBeNull();
    host.include.set(true);
    await settleUntil(fixture, () => !!query(container, 'img[alt="External preview"]'), 'img');
    expect(container.textContent).not.toContain('Placeholder only');
    expect(query(container, '.docx-drawing-native')!.hidden).toBe(true);
    host.show.set(false);
    await settle(fixture);
    expect(query(container, '.docx-drawing-native')!.hidden).toBe(false);
    host.include.set(false);
    await settleUntil(
      fixture,
      () => !query(container, '[data-docx-unsupported]'),
      'no unsupported occurrence'
    );
    expect(query(container, 'svg')).not.toBeNull();
    fixture.destroy();
  });
});
