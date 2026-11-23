// Task 9.5b: the open-failure dialog. Ports the claims of the Vue `open-failure-part.test.ts`:
// the generic message and the stable code, Close and the `dismiss` output, a later refusal of
// the same bytes, the actions template with `docxOpenFailureAction`, the content template, the
// packaged dialog, a stale dismiss, a crashed open, and `injectOpenFailure`.
import {
  ChangeDetectionStrategy,
  Component,
  input,
  signal,
  viewChild,
  type Type,
} from '@angular/core';
import { TestBed, type ComponentFixture } from '@angular/core/testing';
import type { DocumentOpenFailure } from '@docx-editor.dev/core/contracts/editor';
import type { TFunction } from '@docx-editor.dev/core/i18n';
import { blankDocumentBytes, type EditorModule } from '@docx-editor.dev/core/editor';
import { afterEach, beforeEach, describe, expect, test, vi } from 'vitest';
import { configureZoneless, engineOf, settle } from '../../testing/harness';
import { DocxEditorContentComponent } from '../content.component';
import { DocxEditorComponent } from '../docx-editor.component';
import { DocxEditorRootDirective } from '../root.directive';
import { DocxEditorViewportComponent } from '../viewport.component';
import { injectOpenFailure, type OpenFailureState } from './open-failure';
import {
  DocxEditorOpenFailureComponent,
  DocxOpenFailureActionDirective,
  DocxOpenFailureActionsDirective,
  DocxOpenFailureContentDirective,
} from './open-failure.component';

// Built in this realm: the engine refuses a `Uint8Array` of another realm as an unknown source.
const BROKEN = Uint8Array.from('not a zip', (char) => char.charCodeAt(0));
const DIALOG = '[data-docx-dialog="openFailure"]';

const ROOT_PARTS = [
  DocxEditorRootDirective,
  DocxEditorViewportComponent,
  DocxEditorContentComponent,
] as const;

function dialog(): HTMLElement | null {
  return document.querySelector<HTMLElement>(DIALOG);
}

function buttons(): HTMLButtonElement[] {
  return [...dialog()!.querySelectorAll('button')];
}

async function mount<T>(
  type: Type<T>,
  setup?: (host: T) => void
): Promise<{ fixture: ComponentFixture<T>; container: HTMLElement }> {
  const fixture = TestBed.createComponent(type);
  setup?.(fixture.componentInstance);
  const container = fixture.nativeElement as HTMLElement;
  document.body.append(container);
  await settle(fixture);
  return { fixture, container };
}

/** The engine of the host's root. */
function engine(host: { root: () => DocxEditorRootDirective }) {
  return engineOf(host.root().context.editor());
}

@Component({
  selector: 'spec-open-failure-plain',
  imports: [...ROOT_PARTS, DocxEditorOpenFailureComponent],
  changeDetection: ChangeDetectionStrategy.OnPush,
  template: `<ng-container docxEditorRoot [document]="bytes" [modules]="modules">
    <docx-editor-viewport><docx-editor-content /></docx-editor-viewport>
    <docx-editor-open-failure (dismiss)="dismissed.push($event.code)" />
  </ng-container>`,
})
class PlainHost {
  bytes: Uint8Array = BROKEN;
  modules: readonly EditorModule[] | undefined = undefined;
  readonly dismissed: string[] = [];
  readonly root = viewChild.required(DocxEditorRootDirective);
}

@Component({
  selector: 'spec-open-failure-actions',
  imports: [
    ...ROOT_PARTS,
    DocxEditorOpenFailureComponent,
    DocxOpenFailureActionsDirective,
    DocxOpenFailureActionDirective,
  ],
  changeDetection: ChangeDetectionStrategy.OnPush,
  template: `<ng-container docxEditorRoot [document]="bytes">
    <docx-editor-viewport><docx-editor-content /></docx-editor-viewport>
    <docx-editor-open-failure
      closeLabel="Not now"
      [showCode]="false"
      title="We could not open that"
    >
      <ng-template docxOpenFailureActions let-failure="failure">
        <a docxOpenFailureAction [href]="'/help?code=' + failure.code">Get help</a>
        <button docxOpenFailureAction variant="primary" dismiss (click)="clicks.push(failure.code)">
          Report
        </button>
      </ng-template>
    </docx-editor-open-failure>
  </ng-container>`,
})
class ActionsHost {
  readonly bytes = BROKEN;
  readonly clicks: string[] = [];
}

@Component({
  selector: 'spec-open-failure-empty-actions',
  imports: [...ROOT_PARTS, DocxEditorOpenFailureComponent, DocxOpenFailureActionsDirective],
  changeDetection: ChangeDetectionStrategy.OnPush,
  template: `<ng-container docxEditorRoot [document]="bytes">
    <docx-editor-viewport><docx-editor-content /></docx-editor-viewport>
    <docx-editor-open-failure>
      <ng-template docxOpenFailureActions>
        @if (show) {
          <button type="button">Never</button>
        }
      </ng-template>
    </docx-editor-open-failure>
  </ng-container>`,
})
class EmptyActionsHost {
  readonly bytes = BROKEN;
  readonly show = false;
}

@Component({
  selector: 'spec-open-failure-content',
  imports: [...ROOT_PARTS, DocxEditorOpenFailureComponent, DocxOpenFailureContentDirective],
  changeDetection: ChangeDetectionStrategy.OnPush,
  template: `<ng-container docxEditorRoot [document]="bytes">
    <docx-editor-viewport><docx-editor-content /></docx-editor-viewport>
    <docx-editor-open-failure>
      <ng-template docxOpenFailureContent let-message="message" let-dismiss="dismiss">
        <button type="button" (click)="dismiss()">{{ message }}</button>
      </ng-template>
    </docx-editor-open-failure>
  </ng-container>`,
})
class ContentHost {
  readonly bytes = BROKEN;
}

@Component({
  selector: 'spec-open-failure-probe',
  changeDetection: ChangeDetectionStrategy.OnPush,
  template: '',
})
class ProbeComponent {
  readonly state: OpenFailureState = injectOpenFailure();
}

@Component({
  selector: 'spec-open-failure-stale',
  imports: [...ROOT_PARTS, ProbeComponent],
  changeDetection: ChangeDetectionStrategy.OnPush,
  template: `<ng-container docxEditorRoot [document]="bytes">
    <docx-editor-viewport><docx-editor-content /></docx-editor-viewport>
    <spec-open-failure-probe />
  </ng-container>`,
})
class StaleHost {
  readonly bytes = BROKEN;
  readonly root = viewChild.required(DocxEditorRootDirective);
  readonly probe = viewChild.required(ProbeComponent);
}

@Component({
  selector: 'spec-open-failure-toast',
  changeDetection: ChangeDetectionStrategy.OnPush,
  template: `@if (state.failure(); as failure) {
    <div role="alert">
      {{ state.message() }} ({{ failure.code }})
      <button type="button" (click)="state.dismiss($event)">x</button>
    </div>
  }`,
})
class ToastComponent {
  readonly state: OpenFailureState = injectOpenFailure();
}

@Component({
  selector: 'spec-open-failure-toast-host',
  imports: [...ROOT_PARTS, ToastComponent],
  changeDetection: ChangeDetectionStrategy.OnPush,
  template: `<ng-container docxEditorRoot [document]="bytes">
    <docx-editor-viewport><docx-editor-content /></docx-editor-viewport>
    <spec-open-failure-toast />
  </ng-container>`,
})
class ToastHost {
  readonly bytes = BROKEN;
}

@Component({
  selector: 'spec-open-failure-packaged',
  imports: [DocxEditorComponent],
  changeDetection: ChangeDetectionStrategy.OnPush,
  template: `<docx-editor [document]="bytes" [chrome]="chrome()" />`,
})
class PackagedHost {
  readonly bytes = BROKEN;
  readonly chrome = input(true);
}

@Component({
  selector: 'spec-open-failure-packaged-options',
  imports: [DocxEditorComponent, DocxOpenFailureActionsDirective],
  changeDetection: ChangeDetectionStrategy.OnPush,
  template: `<docx-editor [document]="bytes" [openFailure]="options()">
    <ng-template docxOpenFailureActions><button type="button">Mine</button></ng-template>
  </docx-editor>`,
})
class PackagedOptionsHost {
  readonly bytes = BROKEN;
  readonly options = input<{ title?: string; onDismiss?: (failure: DocumentOpenFailure) => void }>(
    {}
  );
}

@Component({
  selector: 'spec-open-failure-packaged-off',
  imports: [DocxEditorComponent],
  changeDetection: ChangeDetectionStrategy.OnPush,
  template: `<docx-editor
    [document]="bytes"
    [openFailure]="false"
    (openFailure)="codes.push($event.code)"
  />`,
})
class PackagedOffHost {
  readonly bytes = BROKEN;
  readonly codes: string[] = [];
}

describe('docx-editor-open-failure', () => {
  beforeEach(() => configureZoneless());
  afterEach(() => document.body.replaceChildren());

  test('shows nothing for a document that opens', async () => {
    const { fixture } = await mount(PlainHost, (host) => (host.bytes = blankDocumentBytes()));
    expect(dialog()).toBeNull();
    fixture.destroy();
  });

  test('a refused open shows the generic message and the stable code', async () => {
    const { fixture } = await mount(PlainHost);
    const el = dialog()!;
    expect(el.getAttribute('role')).toBe('alertdialog');
    expect(el.textContent).toContain('This file did not open');
    expect(el.textContent).toContain('The file could not be read.');
    expect(el.textContent).toContain('Error code: open.zip-corrupt');
    expect(el.textContent).not.toContain('@');
    fixture.destroy();
  });

  test('Close hides it and emits dismiss; a later refusal of the same bytes shows it again', async () => {
    const { fixture } = await mount(PlainHost);
    const host = fixture.componentInstance;
    buttons()
      .find((b) => b.textContent?.trim() === 'Close')!
      .click();
    await settle(fixture);
    expect(dialog()).toBeNull();
    expect(host.dismissed).toEqual(['open.zip-corrupt']);

    engine(host).load(BROKEN);
    await settle(fixture);
    expect(dialog()).not.toBeNull();

    engine(host).load(blankDocumentBytes());
    await settle(fixture);
    expect(dialog()).toBeNull();
    fixture.destroy();
  });

  test('the actions template adds host buttons with the action directive, before an outlined Close', async () => {
    const { fixture } = await mount(ActionsHost);
    const el = dialog()!;
    expect(el.textContent).toContain('We could not open that');
    expect(el.textContent).not.toContain('Error code');
    expect(el.querySelector('a')!.getAttribute('href')).toBe('/help?code=open.zip-corrupt');
    expect(el.querySelector('a')!.className).toContain('docx-dialog__button');
    expect(buttons().map((b) => b.textContent?.trim())).toEqual(['Report', 'Not now']);
    expect(buttons()[0]!.getAttribute('type')).toBe('button');
    expect(buttons()[0]!.className).toContain('docx-dialog__button--primary');
    expect(buttons()[1]!.className).not.toContain('--primary');
    buttons()[0]!.click();
    await settle(fixture);
    expect(fixture.componentInstance.clicks).toEqual(['open.zip-corrupt']);
    expect(dialog()).toBeNull();
    fixture.destroy();
  });

  test('the content template replaces the packaged content', async () => {
    const { fixture } = await mount(ContentHost);
    expect(dialog()!.querySelector('.docx-dialog__header')).toBeNull();
    expect(buttons()[0]!.textContent).toContain('The file could not be read.');
    buttons()[0]!.click();
    await settle(fixture);
    expect(dialog()).toBeNull();
    fixture.destroy();
  });

  test('the message describes the alert, and a backdrop click does not close it', async () => {
    const { fixture } = await mount(PlainHost);
    const el = dialog()!;
    const id = el.getAttribute('aria-describedby');
    expect(id).toBeTruthy();
    expect(document.getElementById(id!)!.textContent).toContain('The file could not be read.');
    el.click();
    await settle(fixture);
    expect(dialog()).not.toBeNull();
    fixture.destroy();
  });

  test('an actions template that renders nothing leaves Close as the primary button', async () => {
    const { fixture } = await mount(EmptyActionsHost);
    expect(buttons().map((b) => b.textContent?.trim())).toEqual(['Close']);
    expect(buttons()[0]!.className).toContain('--primary');
    fixture.destroy();
  });
});

describe('<docx-editor> and the open-failure dialog', () => {
  beforeEach(() => configureZoneless());
  afterEach(() => document.body.replaceChildren());

  test('mounts the dialog by default, with and without chrome', async () => {
    const withChrome = await mount(PackagedHost);
    expect(dialog()).not.toBeNull();
    withChrome.fixture.destroy();
    document.body.replaceChildren();

    const fixture = TestBed.createComponent(PackagedHost);
    fixture.componentRef.setInput('chrome', false);
    document.body.append(fixture.nativeElement as HTMLElement);
    await settle(fixture);
    expect(dialog()).not.toBeNull();
    fixture.destroy();
  });

  test('passes an object through, and the actions template adds buttons', async () => {
    const dismissed: string[] = [];
    const fixture = TestBed.createComponent(PackagedOptionsHost);
    fixture.componentRef.setInput('options', {
      title: 'Custom title',
      onDismiss: (failure: DocumentOpenFailure) => dismissed.push(failure.code),
    });
    document.body.append(fixture.nativeElement as HTMLElement);
    await settle(fixture);
    expect(dialog()!.textContent).toContain('Custom title');
    expect(buttons().map((b) => b.textContent?.trim())).toEqual(['Mine', 'Close']);

    buttons()[1]!.click();
    await settle(fixture);
    expect(dialog()).toBeNull();
    expect(dismissed).toHaveLength(1);
    fixture.destroy();
  });

  test('openFailure false removes it, and the openFailure output still emits', async () => {
    const warn = vi.spyOn(console, 'warn').mockImplementation(() => {});
    try {
      const { fixture } = await mount(PackagedOffHost);
      expect(dialog()).toBeNull();
      expect(fixture.componentInstance.codes).toHaveLength(1);
      fixture.destroy();
    } finally {
      warn.mockRestore();
    }
  });
});

describe('a stale dismiss', () => {
  beforeEach(() => configureZoneless());
  afterEach(() => document.body.replaceChildren());

  test('does not hide a newer refusal', async () => {
    const { fixture } = await mount(StaleHost);
    const host = fixture.componentInstance;
    const api = host.probe().state;
    const first = api.failure()!;
    engine(host).load(BROKEN);
    await settle(fixture);
    const second = api.failure()!;
    expect(second).not.toBe(first);
    api.dismiss(first);
    expect(api.failure()).toBe(second);
    api.dismiss(second);
    expect(api.failure()).toBeNull();
    fixture.destroy();
  });
});

describe('a crashed open', () => {
  beforeEach(() => configureZoneless());
  afterEach(() => document.body.replaceChildren());

  test('shows the dialog instead of breaking the editor tree', async () => {
    const throwingReview = {
      id: 'review',
      review: {
        displayModes: ['all-markup', 'proposed', 'original'],
        collectReviewItems: () => {
          throw new Error('review failed');
        },
        revisionItemsOfParagraph: () => [],
      },
    } as unknown as EditorModule;
    const logged = vi.spyOn(console, 'error').mockImplementation(() => {});
    try {
      const { fixture } = await mount(PlainHost, (host) => {
        host.bytes = blankDocumentBytes();
        host.modules = [throwingReview];
      });
      expect(logged).toHaveBeenCalled();
      expect(dialog()!.textContent).toContain('open.failed');
      fixture.destroy();
    } finally {
      logged.mockRestore();
    }
  });
});

describe('injectOpenFailure', () => {
  beforeEach(() => configureZoneless());
  afterEach(() => document.body.replaceChildren());

  test('gives a host the failure and the packaged message for its own UI', async () => {
    const { fixture } = await mount(ToastHost);
    const alert = document.querySelector('[role="alert"]')!;
    expect(alert.textContent).toContain('The file could not be read.');
    expect(alert.textContent).toContain('(open.zip-corrupt)');
    alert.querySelector('button')!.click();
    await settle(fixture);
    expect(document.querySelector('[role="alert"]')).toBeNull();
    fixture.destroy();
  });

  test('a signal translator replaces the packaged message', async () => {
    @Component({
      selector: 'spec-open-failure-translated',
      changeDetection: ChangeDetectionStrategy.OnPush,
      template: '',
    })
    class Translated {
      readonly state = injectOpenFailure({
        t: signal<TFunction | undefined>(((key: string) => `T:${key}`) as TFunction),
      });
    }
    @Component({
      selector: 'spec-open-failure-translated-host',
      imports: [...ROOT_PARTS, Translated],
      changeDetection: ChangeDetectionStrategy.OnPush,
      template: `<ng-container docxEditorRoot [document]="bytes">
        <docx-editor-viewport><docx-editor-content /></docx-editor-viewport>
        <spec-open-failure-translated />
      </ng-container>`,
    })
    class Host {
      readonly bytes = BROKEN;
      readonly probe = viewChild.required(Translated);
    }
    const { fixture } = await mount(Host);
    expect(fixture.componentInstance.probe().state.message()).toBe('T:openFailure.reasons.damaged');
    fixture.destroy();
  });
});
