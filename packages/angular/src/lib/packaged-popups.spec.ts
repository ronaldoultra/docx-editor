// Task 6.7: the `popups` and `hyperlinkPopup` inputs of <docx-editor>, with the legacy flag,
// packaged hyperlink, and context menu claims of packages/vue/test/popup-config.test.ts, the
// packaged claims of link-row-chrome.test.ts, and the hyperlinkPopup claim of
// chrome-composition.test.ts.
import { ChangeDetectionStrategy, Component, signal, viewChild } from '@angular/core';
import { afterEach, beforeEach, describe, expect, test } from 'vitest';
import { contextMenuPanel, rightClick, scrollerOf, surfaceOf } from '../testing/context-menu';
import { docx } from '../testing/docx';
import { configureZoneless, engineOf, render, settle } from '../testing/harness';
import { DocxEditorComponent } from './docx-editor.component';
import { injectHyperlinkPopup } from './hyperlink/hyperlink-state';
import { injectTranslation } from './i18n';
import { provideDocxEditorPopups, type DocxEditorPopups } from './popups/popup-config';

const SOURCE = docx('<w:p><w:r><w:t>Visit example today</w:t></w:r></w:p>');
const PID = '/word/document.xml#0.0.0';

/** A host hyperlink popup that shows the shared popup mode. */
@Component({
  selector: 'custom-hyperlink-popup',
  template: `<span data-custom-hyperlink>{{ popup.state().mode }}</span>`,
})
class CustomHyperlinkComponent {
  readonly popup = injectHyperlinkPopup();
}

/** A host context menu that reads the editor's catalog. */
@Component({
  selector: 'custom-context-menu',
  template: `<span data-custom-context-menu [attr.data-class]="className() ?? null">{{
    t()('contextMenu.copy')
  }}</span>`,
})
class CustomContextMenuComponent {
  readonly t = injectTranslation().t;
  readonly className = signal<string | undefined>(undefined);
}

@Component({
  selector: 'packaged-popups-host',
  imports: [DocxEditorComponent],
  changeDetection: ChangeDetectionStrategy.OnPush,
  template: `<docx-editor
    [document]="bytes"
    [hyperlinkPopup]="hyperlinkPopup()"
    [popups]="popups()"
    [contextMenu]="{ className: 'legacy-menu' }"
  />`,
})
class HostComponent {
  readonly bytes = SOURCE;
  readonly hyperlinkPopup = signal(true);
  readonly popups = signal<DocxEditorPopups | undefined>(undefined);
  readonly editor = viewChild.required(DocxEditorComponent);
}

@Component({
  selector: 'packaged-popups-attribute-host',
  imports: [DocxEditorComponent],
  changeDetection: ChangeDetectionStrategy.OnPush,
  template: `<docx-editor [document]="bytes" hyperlinkPopup="false" />`,
})
class AttributeHostComponent {
  readonly bytes = SOURCE;
  readonly editor = viewChild.required(DocxEditorComponent);
}

@Component({
  selector: 'packaged-popups-provided-host',
  imports: [DocxEditorComponent],
  changeDetection: ChangeDetectionStrategy.OnPush,
  providers: [provideDocxEditorPopups({ hyperlink: CustomHyperlinkComponent })],
  template: `<docx-editor [document]="bytes" [hyperlinkPopup]="false" />`,
})
class ProvidedHostComponent {
  readonly bytes = SOURCE;
  readonly editor = viewChild.required(DocxEditorComponent);
}

async function mount<T extends { editor(): DocxEditorComponent }>(
  component: new () => T,
  setup: (host: T) => void = () => {}
) {
  const fixture = await render(component);
  const root: HTMLElement = fixture.nativeElement;
  document.body.append(root);
  setup(fixture.componentInstance);
  await settle(fixture);
  engineOf(fixture.componentInstance.editor().getEditor()).surface!.setSelection({
    anchor: { paragraphId: PID, offset: 6 },
    head: { paragraphId: PID, offset: 13 },
  });
  await settle(fixture);
  return { fixture, root, host: fixture.componentInstance };
}

const toolbarLink = (root: Element) =>
  root.querySelector<HTMLButtonElement>('[data-testid="docx-toolbar"] [data-slot="text.link"]');
const popup = (root: Element) => root.querySelector<HTMLElement>('[data-testid="hyperlink-popup"]');

async function contextMenuLinkRow(root: HTMLElement): Promise<HTMLElement> {
  await rightClick(surfaceOf(root));
  return contextMenuPanel(root)!.querySelector<HTMLElement>('[data-slot="text.link"]')!;
}

beforeEach(() => configureZoneless());
afterEach(() => document.body.replaceChildren());

describe('<docx-editor> hyperlinkPopup input', () => {
  test('by default, the packaged popup enables the link controls and opens', async () => {
    const { root } = await mount(HostComponent);
    const button = toolbarLink(root)!;
    expect(button.disabled).toBe(false);
    expect((await contextMenuLinkRow(root)).getAttribute('aria-disabled')).toBeNull();
    button.click();
    await settle(undefined, 2);
    expect(popup(root)).not.toBeNull();
    expect(popup(root)!.closest('.docx-content-mount')).not.toBeNull();
    expect(popup(root)!.closest('.docx-paginated-surface')).toBeNull();
  });

  test('false removes the popup and disables the link controls with a reason', async () => {
    const { root } = await mount(HostComponent, (host) => host.hyperlinkPopup.set(false));
    const button = toolbarLink(root)!;
    expect(button.disabled).toBe(true);
    expect(button.title).toBe("Links can't be added here");
    const row = await contextMenuLinkRow(root);
    expect(row.getAttribute('aria-disabled')).toBe('true');
    row.click();
    await settle(undefined, 2);
    expect(popup(root)).toBeNull();
  });

  test('a live change adds and removes the popup', async () => {
    const { fixture, root } = await mount(HostComponent, (host) => host.hyperlinkPopup.set(false));
    fixture.componentInstance.hyperlinkPopup.set(true);
    await settle(fixture);
    expect(toolbarLink(root)!.disabled).toBe(false);
    fixture.componentInstance.hyperlinkPopup.set(false);
    await settle(fixture);
    expect(toolbarLink(root)!.disabled).toBe(true);
  });

  test('a string attribute "false" removes the popup', async () => {
    const { root } = await mount(AttributeHostComponent);
    expect(toolbarLink(root)!.disabled).toBe(true);
  });
});

describe('<docx-editor> popups input', () => {
  test('an explicit hyperlink entry wins over hyperlinkPopup false and mounts once', async () => {
    const { root } = await mount(HostComponent, (host) => {
      host.hyperlinkPopup.set(false);
      host.popups.set({ hyperlink: CustomHyperlinkComponent });
    });
    const matches = root.querySelectorAll('[data-custom-hyperlink]');
    expect(matches.length).toBe(1);
    expect(matches[0]!.closest('.docx-content-mount')).not.toBeNull();
    expect(matches[0]!.closest('.docx-paginated-surface')).toBeNull();
    expect(popup(root)).toBeNull();
    expect(toolbarLink(root)!.disabled).toBe(false);
  });

  test('an explicit false entry turns off the packaged popups', async () => {
    const { root } = await mount(HostComponent, (host) =>
      host.popups.set({ hyperlink: false, equation: false })
    );
    expect(toolbarLink(root)!.disabled).toBe(true);
    expect(root.querySelector('docx-editor-equation')).toBeNull();
  });

  test('by default, the editor hosts the equation popup', async () => {
    const { root } = await mount(HostComponent);
    expect(root.querySelector('docx-editor-equation')).not.toBeNull();
  });

  test('a provided hyperlink entry wins over hyperlinkPopup false', async () => {
    const { root } = await mount(ProvidedHostComponent);
    expect(root.querySelectorAll('[data-custom-hyperlink]').length).toBe(1);
    expect(toolbarLink(root)!.disabled).toBe(false);
  });

  test('a contextMenu entry replaces the packaged menu, without the legacy options', async () => {
    const { root } = await mount(HostComponent, (host) =>
      host.popups.set({ contextMenu: CustomContextMenuComponent })
    );
    const custom = root.querySelectorAll<HTMLElement>('[data-custom-context-menu]');
    expect(custom.length).toBe(1);
    expect(custom[0]!.textContent).toBe('Copy');
    expect(custom[0]!.dataset['class']).toBeUndefined();
    expect(root.querySelector('[docxEditorContextMenu]')).toBeNull();
    const event = await rightClick(scrollerOf(root));
    expect(event.defaultPrevented).toBe(false);
    expect(contextMenuPanel(root)).toBeNull();
  });

  test('a contextMenu false entry removes the packaged menu', async () => {
    const { root } = await mount(HostComponent, (host) => host.popups.set({ contextMenu: false }));
    const event = await rightClick(scrollerOf(root));
    expect(event.defaultPrevented).toBe(false);
    expect(contextMenuPanel(root)).toBeNull();
  });
});
