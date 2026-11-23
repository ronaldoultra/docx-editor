// Task 7.2: the document outline component and the navigation pane state with no UI.
import { ChangeDetectionStrategy, Component, signal } from '@angular/core';
import { beforeEach, describe, expect, test } from 'vitest';
import { configureZoneless, render, settle } from '../../testing/harness';
import { DocxEditorRootDirective } from '../root.directive';
import { DocxEditorViewportComponent } from '../viewport.component';
import { DocxEditorContentComponent } from '../content.component';
import { docx } from '../../testing/docx';
import { DocxDocumentOutlineComponent, OUTLINE_LEFT_OFFSET } from './document-outline.component';
import type { OutlineHeading } from './document-outline';
import {
  injectNavigationPane,
  type NavigationPaneState,
  type NavigationTab,
} from './navigation-pane';

const HEADINGS: readonly OutlineHeading[] = [
  { blockId: 'a', level: 2, text: 'Scope' },
  { blockId: 'b', level: 3, text: 'Terms' },
] as unknown as readonly OutlineHeading[];

@Component({
  selector: 'docx-spec-outline-host',
  imports: [DocxDocumentOutlineComponent],
  changeDetection: ChangeDetectionStrategy.OnPush,
  template: `<nav
    docxDocumentOutline
    [headings]="headings()"
    (headingClick)="clicked.push($event)"
    (closed)="closes = closes + 1"
  ></nav>`,
})
class OutlineHostComponent {
  readonly headings = signal<readonly OutlineHeading[]>(HEADINGS);
  readonly clicked: string[] = [];
  closes = 0;
}

let pane: NavigationPaneState | null = null;
const options = signal<{ open?: boolean; tab?: NavigationTab }>({});
const heard: string[] = [];

@Component({ selector: 'docx-spec-pane-probe', template: '' })
class PaneProbeComponent {
  constructor() {
    pane = injectNavigationPane(() => ({
      ...options(),
      onOpenChange: (open) => heard.push(`open:${open}`),
      onTabChange: (tab) => heard.push(`tab:${tab}`),
    }));
  }
}

@Component({
  selector: 'docx-spec-pane-host',
  imports: [
    DocxEditorRootDirective,
    DocxEditorViewportComponent,
    DocxEditorContentComponent,
    PaneProbeComponent,
  ],
  changeDetection: ChangeDetectionStrategy.OnPush,
  template: `<ng-container docxEditorRoot [document]="bytes">
    <docx-editor-viewport>
      <docx-editor-content />
      <docx-spec-pane-probe />
    </docx-editor-viewport>
  </ng-container>`,
})
class PaneHostComponent {
  readonly bytes = docx('<w:p><w:r><w:t>Body</w:t></w:r></w:p>');
}

beforeEach(() => {
  configureZoneless();
});

describe('DocxDocumentOutlineComponent', () => {
  test('lists the headings indented below the highest level, and emits clicks', async () => {
    const fixture = await render(OutlineHostComponent);
    const root: HTMLElement = fixture.nativeElement;
    const nav = root.querySelector<HTMLElement>('nav.docx-outline-nav')!;
    expect(nav.getAttribute('role')).toBe('navigation');
    expect(nav.getAttribute('aria-label')).toBe('Document outline');
    expect(nav.style.left).toBe(`${OUTLINE_LEFT_OFFSET}px`);
    // The panel slides in after its first frame.
    expect(nav.style.transform).toBe('translateX(0)');

    const buttons = [...root.querySelectorAll<HTMLElement>('button.docx-outline-heading-btn')];
    expect(buttons.map((button) => button.textContent)).toEqual(['Scope', 'Terms']);
    expect(buttons.map((button) => button.parentElement!.style.marginLeft)).toEqual([
      '0px',
      '16px',
    ]);
    buttons[1]!.click();
    expect(fixture.componentInstance.clicked).toEqual(['b']);

    root.querySelector<HTMLElement>('button[aria-label="Close outline"]')!.click();
    expect(fixture.componentInstance.closes).toBe(1);
  });

  test('says so when the document has no headings', async () => {
    const fixture = await render(OutlineHostComponent);
    fixture.componentInstance.headings.set([]);
    await settle(fixture);
    const root: HTMLElement = fixture.nativeElement;
    expect(root.querySelector('button.docx-outline-heading-btn')).toBeNull();
    expect(root.textContent).toContain('No headings found.');
  });
});

describe('injectNavigationPane', () => {
  test('keeps its own state until the host controls it', async () => {
    pane = null;
    heard.length = 0;
    options.set({});
    const fixture = await render(PaneHostComponent);
    expect(pane!.open()).toBe(false);
    expect(pane!.tab()).toBe('headings');

    pane!.toggle();
    pane!.setTab('find');
    await settle(fixture);
    expect(pane!.open()).toBe(true);
    expect(pane!.tab()).toBe('find');
    expect(heard).toEqual(['open:true', 'tab:find']);

    // A controlled pane only reports the request.
    options.set({ open: false, tab: 'goto' });
    await settle(fixture);
    pane!.setOpen(true);
    pane!.setTab('headings');
    await settle(fixture);
    expect(pane!.open()).toBe(false);
    expect(pane!.tab()).toBe('goto');
    expect(heard).toEqual(['open:true', 'tab:find', 'open:true', 'tab:headings']);
  });
});
