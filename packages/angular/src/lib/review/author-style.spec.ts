// Ports the declarative revision style claims of `packages/vue/test/editor-composition.test.ts`.

import { ChangeDetectionStrategy, Component, signal, viewChild, type Type } from '@angular/core';
import { TestBed, type ComponentFixture } from '@angular/core/testing';
import { afterEach, beforeEach, describe, expect, test } from 'vitest';
import { docx } from '../../testing/docx';
import { configureZoneless, render, settle } from '../../testing/harness';
import { DocxEditorContentComponent } from '../content.component';
import { DocxEditorComponent } from '../docx-editor.component';
import { DocxEditorRootDirective } from '../root.directive';
import { DocxEditorViewportComponent } from '../viewport.component';
import {
  DocxEditorAuthorStyleDirective,
  DocxEditorColorByChangeTypeDirective,
} from './author-style.directive';
import { injectReviewAuthors } from './review-authors';

const TRACKED_SOURCE = docx(
  '<w:p><w:r><w:t xml:space="preserve">base </w:t></w:r>' +
    '<w:ins w:id="1" w:author="Ada Lovelace" w:date="2026-01-01T00:00:00Z">' +
    '<w:r><w:t>added</w:t></w:r></w:ins></w:p>'
);

const PARTS = [
  DocxEditorRootDirective,
  DocxEditorViewportComponent,
  DocxEditorContentComponent,
  DocxEditorAuthorStyleDirective,
  DocxEditorColorByChangeTypeDirective,
];

@Component({
  selector: 'docx-spec-review-authors-probe',
  changeDetection: ChangeDetectionStrategy.OnPush,
  template: `<div data-testid="review-authors">{{ text() }}</div>`,
})
class AuthorsProbeComponent {
  private readonly authors = injectReviewAuthors();
  text(): string {
    return this.authors()
      .map((entry) => `${entry.author}:${entry.color}`)
      .join('|');
  }
}

@Component({
  selector: 'docx-spec-author-style-host',
  imports: [...PARTS, AuthorsProbeComponent],
  changeDetection: ChangeDetectionStrategy.OnPush,
  template: `<ng-container docxEditorRoot [document]="bytes">
    @if (declared()) {
      <docx-editor-author-style author="Ada Lovelace" [color]="color()" />
    }
    <docx-editor-viewport>
      <docx-spec-review-authors-probe />
      <docx-editor-content />
    </docx-editor-viewport>
  </ng-container>`,
})
class AuthorStyleHostComponent {
  readonly bytes = TRACKED_SOURCE;
  readonly declared = signal(true);
  readonly color = signal('var(--brand-ada)');
  readonly root = viewChild.required(DocxEditorRootDirective);
}

@Component({
  selector: 'docx-spec-change-type-host',
  imports: PARTS,
  changeDetection: ChangeDetectionStrategy.OnPush,
  template: `<ng-container docxEditorRoot [document]="bytes">
    <docx-editor-color-by-change-type />
    <docx-editor-viewport><docx-editor-content /></docx-editor-viewport>
  </ng-container>`,
})
class ChangeTypeHostComponent {
  readonly bytes = TRACKED_SOURCE;
}

@Component({
  selector: 'docx-spec-plain-roster-host',
  imports: [...PARTS, AuthorsProbeComponent],
  changeDetection: ChangeDetectionStrategy.OnPush,
  template: `<ng-container docxEditorRoot [document]="bytes">
    <docx-editor-viewport>
      <docx-spec-review-authors-probe />
      <docx-editor-content />
    </docx-editor-viewport>
  </ng-container>`,
})
class PlainRosterHostComponent {
  readonly bytes = TRACKED_SOURCE;
}

@Component({
  selector: 'docx-spec-packaged-author-style-host',
  imports: [DocxEditorComponent, DocxEditorAuthorStyleDirective],
  changeDetection: ChangeDetectionStrategy.OnPush,
  template: `<docx-editor [document]="bytes" [chrome]="false">
    <docx-editor-author-style author="Ada Lovelace" color="var(--brand-ada)" />
  </docx-editor>`,
})
class PackagedHostComponent {
  readonly bytes = TRACKED_SOURCE;
}

@Component({
  selector: 'docx-spec-orphan-author-style-host',
  imports: [DocxEditorAuthorStyleDirective],
  template: `<docx-editor-author-style author="Ada Lovelace" />`,
})
class OrphanHostComponent {}

async function mount<T>(component: Type<T>): Promise<ComponentFixture<T>> {
  const fixture = await render(component);
  document.body.append(fixture.nativeElement);
  await settle(fixture);
  return fixture;
}

/** The ink color of the painted tracked insertion, after the next paint that shows it. */
async function revisionColor(fixture: ComponentFixture<unknown>): Promise<string | undefined> {
  await settle(fixture, 3);
  const element: HTMLElement = fixture.nativeElement;
  return element.querySelector<HTMLElement>('.docx-revision')?.style.color;
}

function roster(fixture: ComponentFixture<unknown>): string | null | undefined {
  const element: HTMLElement = fixture.nativeElement;
  return element.querySelector('[data-testid="review-authors"]')?.textContent;
}

beforeEach(() => configureZoneless());

afterEach(() => {
  document.body.replaceChildren();
});

describe('declarative revision styles', () => {
  test('docx-editor-author-style colors the changes of its author', async () => {
    const fixture = await mount(AuthorStyleHostComponent);
    expect(await revisionColor(fixture)).toBe('var(--brand-ada)');
  });

  test('docx-editor-color-by-change-type colors the changes by their kind', async () => {
    const fixture = await mount(ChangeTypeHostComponent);
    expect(await revisionColor(fixture)).toBe('var(--doc-revision-insertion)');
  });

  test('an input change applies to the same engine, and removal gives the author ramp back', async () => {
    const plain = await mount(PlainRosterHostComponent);
    const ramp = await revisionColor(plain);
    expect(ramp).toBeTruthy();
    document.body.replaceChildren();

    const fixture = await mount(AuthorStyleHostComponent);
    const engine = fixture.componentInstance.root().context.editor();
    expect(engine).not.toBeNull();
    expect(await revisionColor(fixture)).toBe('var(--brand-ada)');
    fixture.componentInstance.color.set('var(--brand-ada-2)');
    expect(await revisionColor(fixture)).toBe('var(--brand-ada-2)');
    fixture.componentInstance.declared.set(false);
    expect(await revisionColor(fixture)).toBe(ramp);
    expect(fixture.componentInstance.root().context.editor()).toBe(engine);
  });

  test('a declaration in the content of <docx-editor> applies', async () => {
    const fixture = await mount(PackagedHostComponent);
    expect(await revisionColor(fixture)).toBe('var(--brand-ada)');
  });

  test('a declaration outside a root throws', () => {
    expect(() => TestBed.createComponent(OrphanHostComponent)).toThrow(
      /docx-editor-author-style must be inside/
    );
  });
});

describe('injectReviewAuthors', () => {
  test('returns the live author roster', async () => {
    const fixture = await mount(PlainRosterHostComponent);
    await settle(fixture, 3);
    expect(roster(fixture)).toBe('Ada Lovelace:var(--doc-review-author-0)');
  });

  test('follows a declared author color', async () => {
    const fixture = await mount(AuthorStyleHostComponent);
    await settle(fixture, 3);
    expect(roster(fixture)).toBe('Ada Lovelace:var(--brand-ada)');
  });
});
