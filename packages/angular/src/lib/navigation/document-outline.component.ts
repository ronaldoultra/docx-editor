// The document outline: a slim list of the headings at the left of the pages. The Angular twin
// of the Vue `DocumentOutline` and `DocxEditorDocumentOutline`.

import {
  ChangeDetectionStrategy,
  Component,
  ElementRef,
  afterNextRender,
  computed,
  inject,
  input,
  output,
  signal,
  type Signal,
} from '@angular/core';
import { hostWindowOf } from '@docx-editor.dev/core/editor';
import type { TFunction } from '@docx-editor.dev/core/i18n';
import { injectEditorState } from '../editor-state';
import { injectTranslation } from '../i18n';
import {
  injectDocumentOutline,
  type DocumentOutlineResult,
  type OutlineHeading,
  type OutlineHeadingItem,
} from './document-outline';
import { ARROW_BACK_PATH } from './navigation-icons';
import { DocxNavigationIconComponent, selectDocumentAbsent } from './navigation-parts.component';

/** The left offset of the outline, in px. @public */
export const OUTLINE_LEFT_OFFSET = 12;
const OUTLINE_WIDTH = 240;
const OUTLINE_PAGE_GAP = 16;
const OUTLINE_TOP_PADDING = 24;
/** The space, in px, that the open outline takes at the left of the pages. @public */
export const OUTLINE_RESERVED_SPACE = OUTLINE_LEFT_OFFSET + OUTLINE_WIDTH + OUTLINE_PAGE_GAP;

/** The left offset of a button that opens the outline, in px. @public */
export const OUTLINE_BUTTON_LEFT_OFFSET = 12;
const OUTLINE_BUTTON_BOX = 36;
/** The space, in px, that a button that opens the outline takes at the left of the pages. @public */
export const OUTLINE_BUTTON_RESERVED_SPACE =
  OUTLINE_BUTTON_LEFT_OFFSET + OUTLINE_BUTTON_BOX + OUTLINE_PAGE_GAP;

/**
 * The outline of the given headings, with no engine. A heading click emits `headingClick` with
 * the block id. The panel slides in after its first render.
 *
 * @public
 */
@Component({
  selector: 'nav[docxDocumentOutline]',
  changeDetection: ChangeDetectionStrategy.OnPush,
  imports: [DocxNavigationIconComponent],
  host: {
    class: 'docx-outline-nav',
    role: 'navigation',
    '[attr.aria-label]': "t()('documentOutline.ariaLabel')",
    '[style.position]': "'absolute'",
    '[style.top.px]': 'topOffset()',
    '[style.left.px]': 'leftOffset() - scrollLeft()',
    '[style.bottom]': "'0'",
    '[style.width.px]': 'width',
    '[style.padding-top.px]': 'topPadding',
    '[style.display]': "'flex'",
    '[style.flex-direction]': "'column'",
    '[style.overflow]': "'hidden'",
    '[style.font-family]': 'fontFamily',
    '[style.z-index]': '40',
    '[style.transform]': 'transform()',
    '[style.transition]': "'transform 0.15s ease-out'",
    '(mousedown)': '$event.stopPropagation()',
  },
  template: `<div style="display: flex; align-items: center; gap: 8px; padding: 16px 16px 12px 0">
      <button
        type="button"
        [attr.aria-label]="t()('documentOutline.closeAriaLabel')"
        [attr.title]="t()('documentOutline.closeTitle')"
        style="background: none; border: none; cursor: pointer; padding: 4px; border-radius: 50%; display: flex; align-items: center; color: var(--doc-text-muted)"
        (click)="closed.emit()"
      >
        <svg [docxNavigationIcon]="closeIcon" [size]="20"></svg>
      </button>
      <span
        style="font-weight: 400; font-size: 14px; color: var(--doc-text); letter-spacing: 0.01em"
        >{{ t()('documentOutline.title') }}</span
      >
    </div>
    <div style="overflow-y: auto; flex: 1; padding-left: 4px">
      @if (rows().length === 0) {
        <div
          style="padding: 8px 16px; color: var(--doc-text-subtle); font-size: 13px; line-height: 20px"
        >
          {{ t()('documentOutline.noHeadings') }}
        </div>
      } @else {
        @for (row of rows(); track row.heading.blockId + '-' + $index) {
          <div [style.margin-left.px]="row.depth * 16">
            <button
              type="button"
              class="docx-outline-heading-btn"
              [attr.title]="row.heading.text"
              style="display: block; width: 100%; text-align: left; background: none; border: none; cursor: pointer; padding: 5px 8px; font-size: 13px; font-weight: 400; color: var(--doc-text); line-height: 18px; white-space: nowrap; overflow: hidden; text-overflow: ellipsis; border-radius: 0; letter-spacing: 0.01em"
              [textContent]="row.heading.text"
              (click)="headingClick.emit(row.heading.blockId)"
            ></button>
          </div>
        }
      }
    </div>`,
})
export class DocxDocumentOutlineComponent {
  /** The headings, in document order. */
  readonly headings = input.required<readonly OutlineHeading[]>();
  /** The top offset, in px. */
  readonly topOffset = input(0);
  /** The horizontal scroll of the pages, in px. The outline moves left by it. */
  readonly scrollLeft = input(0);
  /** The left offset, in px. */
  readonly leftOffset = input(OUTLINE_LEFT_OFFSET);
  /** Emits the block id of the heading that the user clicked. */
  readonly headingClick = output<string>();
  /** Emits when the user clicks the close arrow. */
  readonly closed = output<void>();

  /** @internal */
  protected readonly t: Signal<TFunction> = injectTranslation().t;
  /** @internal */
  protected readonly closeIcon: string = ARROW_BACK_PATH;
  /** @internal */
  protected readonly width: number = OUTLINE_WIDTH;
  /** @internal */
  protected readonly topPadding: number = OUTLINE_TOP_PADDING;
  /** @internal */
  protected readonly fontFamily: string = "'Google Sans', Roboto, Arial, sans-serif";
  /** @internal */
  protected readonly open = signal(false);
  /** @internal */
  protected readonly transform: Signal<string> = computed(() =>
    this.open() ? 'translateX(0)' : `translateX(-${this.leftOffset() + OUTLINE_WIDTH}px)`
  );
  /** @internal */
  protected readonly rows: Signal<readonly OutlineHeadingItem[]> = computed(() => {
    const headings = this.headings();
    if (headings.length === 0) return [];
    let min = headings[0]!.level;
    for (const heading of headings) if (heading.level < min) min = heading.level;
    return headings.map((heading) => ({ heading, depth: heading.level - min }));
  });

  constructor() {
    const element: HTMLElement = inject(ElementRef).nativeElement;
    afterNextRender(() => {
      // The outline's own window: a pop-out window runs its frames while the opener is hidden.
      hostWindowOf(element).requestAnimationFrame(() => this.open.set(true));
    });
  }
}

/**
 * The document outline of the enclosing editor root. A heading click puts the caret at the
 * heading text, after a leading page break. It renders nothing while no document is open.
 *
 * @public
 */
@Component({
  selector: 'docx-editor-document-outline',
  changeDetection: ChangeDetectionStrategy.OnPush,
  imports: [DocxDocumentOutlineComponent],
  host: { style: 'display: contents' },
  template: `@if (!absent()) {
    <nav
      docxDocumentOutline
      [headings]="outline.headings()"
      [topOffset]="topOffset()"
      [leftOffset]="leftOffset()"
      (headingClick)="outline.goTo($event)"
      (closed)="closed.emit()"
    ></nav>
  }`,
})
export class DocxEditorDocumentOutlineComponent {
  /** The top offset, in px. */
  readonly topOffset = input(0);
  /** The left offset, in px. */
  readonly leftOffset = input(OUTLINE_LEFT_OFFSET);
  /** Emits when the user clicks the close arrow. */
  readonly closed = output<void>();

  /** @internal */
  protected readonly outline: DocumentOutlineResult = injectDocumentOutline();
  /** @internal */
  protected readonly absent: Signal<boolean> = injectEditorState(selectDocumentAbsent);
}
