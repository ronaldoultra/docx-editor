import {
  ChangeDetectionStrategy,
  Component,
  NgZone,
  computed,
  effect,
  inject,
  signal,
  untracked,
} from '@angular/core';
import type { EditorSnapshot, SelectedImageState } from '@docx-editor.dev/core/contracts/editor';
import {
  DRAWING_REL_FROM_H,
  DRAWING_REL_FROM_V,
  IMAGE_WRAP_TARGETS,
  type ImageWrapTarget,
} from '@docx-editor.dev/core/editor';
import { injectDocxEditor } from '../context';
import { DocxNativeDialogComponent } from '../dialog/native-dialog.component';
import { DocxEditorDialogBase } from '../dialog/packaged-dialog';
import { injectEditorState } from '../editor-state';
import {
  imagePropertiesApply,
  imagePropertiesDraft,
  lockedSize,
  parsePoints,
  type ImagePropertiesBasis,
  type ImagePropertiesDialogFields,
} from './image-properties-model';

const selectImage = (snapshot: EditorSnapshot) => snapshot.image;

let nextId = 0;

/**
 * The properties dialog of the selected picture: size, position, alt text, link, wrap, and
 * crop. Apply sends one `setImageProperties` command with the fields that changed, so one undo
 * reverts it. The engine refuses the command when the document or the selection changed after
 * the dialog opened.
 *
 * The `image.properties` toolbar button opens it in the root. Show it yourself with an `@if`
 * block or the `open` input, and hide it on `closed`.
 *
 * @example
 * ```html
 * @if (editing()) {
 *   <docx-editor-image-properties-dialog (closed)="editing.set(false)" />
 * }
 * ```
 *
 * @public
 */
@Component({
  selector: 'docx-editor-image-properties-dialog',
  imports: [DocxNativeDialogComponent],
  changeDetection: ChangeDetectionStrategy.OnPush,
  host: { style: 'display: contents' },
  template: `
    @if (open() && draft(); as d) {
      <docx-native-dialog
        kind="imageProperties"
        [label]="label('dialogs.imageProperties.title')"
        [className]="'docx-image-properties-dialog' + (className() ? ' ' + className() : '')"
        [styles]="styles()"
        (dismiss)="close()"
      >
        <div class="docx-dialog__header">{{ label('dialogs.imageProperties.title') }}</div>
        @if (preset()) {
          <div class="docx-dialog__body">
            @if (errorKey(); as key) {
              <p class="docx-dialog__error" data-docx-part="error">{{ label(key) }}</p>
            }
            <section class="docx-dialog__section">
              <div class="docx-dialog__section-label">
                {{ label('dialogs.imageProperties.dimensions') }}
              </div>
              <div class="docx-dialog__row">
                <label class="docx-dialog__field-label" [for]="id + '-width'">
                  {{ label('dialogs.imageProperties.widthLabel') }}
                </label>
                <input
                  class="docx-dialog__input"
                  data-docx-part="width"
                  [id]="id + '-width'"
                  [value]="d.widthPoints"
                  [disabled]="target()?.canResize === false"
                  (change)="setWidth(value($event))"
                />
                <span class="docx-dialog__unit">{{ label('imageProperties.units.points') }}</span>
              </div>
              <div class="docx-dialog__row">
                <label class="docx-dialog__field-label" [for]="id + '-height'">
                  {{ label('dialogs.imageProperties.heightLabel') }}
                </label>
                <input
                  class="docx-dialog__input"
                  data-docx-part="height"
                  [id]="id + '-height'"
                  [value]="d.heightPoints"
                  [disabled]="target()?.canResize === false"
                  (change)="setHeight(value($event))"
                />
                <span class="docx-dialog__unit">{{ label('imageProperties.units.points') }}</span>
              </div>
              <label class="docx-dialog__checkbox-row">
                <input
                  type="checkbox"
                  [checked]="d.lockAspect"
                  [disabled]="target()?.locks?.changeAspect === true"
                  (change)="update({ lockAspect: $any($event.target).checked })"
                />
                {{ label('dialogs.imageProperties.lockAspectRatio') }}
              </label>
              <button
                type="button"
                class="docx-dialog__link-button"
                [disabled]="target()?.canCrop === false || !target()?.intrinsic"
                (click)="resetNatural()"
              >
                {{ label('imageProperties.resetNaturalSize') }}
              </button>
            </section>
            <section class="docx-dialog__section">
              <div class="docx-dialog__section-label">{{ label('imageProperties.position') }}</div>
              @if (target()?.kind === 'inline') {
                <p class="docx-dialog__hint">{{ label('imageProperties.positionUnavailable') }}</p>
              }
              @if (target()?.kind === 'anchored' && target()?.canMove === false) {
                <p class="docx-dialog__hint">{{ label('imageProperties.positionLocked') }}</p>
              }
              @if (target()?.kind === 'anchored' && target()?.canMove === true) {
                @if (d.positionMode === 'frame') {
                  <div class="docx-dialog__row">
                    <label class="docx-dialog__field-label" [for]="id + '-rel-h'">
                      {{ label('imageProperties.relativeToHorizontal') }}
                    </label>
                    <select
                      class="docx-dialog__select"
                      [id]="id + '-rel-h'"
                      (change)="update({ relativeToH: $any(value($event)) })"
                    >
                      @for (frame of framesH; track frame) {
                        <option [value]="frame" [selected]="(d.relativeToH ?? 'page') === frame">
                          {{ label('dialogs.imagePosition.relativeOptions.' + frame) }}
                        </option>
                      }
                    </select>
                  </div>
                  <div class="docx-dialog__row">
                    <label class="docx-dialog__field-label" [for]="id + '-rel-v'">
                      {{ label('imageProperties.relativeToVertical') }}
                    </label>
                    <select
                      class="docx-dialog__select"
                      [id]="id + '-rel-v'"
                      (change)="update({ relativeToV: $any(value($event)) })"
                    >
                      @for (frame of framesV; track frame) {
                        <option [value]="frame" [selected]="(d.relativeToV ?? 'line') === frame">
                          {{ label('dialogs.imagePosition.relativeOptions.' + frame) }}
                        </option>
                      }
                    </select>
                  </div>
                }
                <div class="docx-dialog__row">
                  <label class="docx-dialog__field-label" [for]="id + '-pos-h'">
                    {{ label('imageProperties.horizontalOffset') }}
                  </label>
                  <input
                    class="docx-dialog__input"
                    [id]="id + '-pos-h'"
                    [value]="d.horizontalPoints"
                    (change)="update({ horizontalPoints: value($event) })"
                  />
                  <span class="docx-dialog__unit">{{ label('imageProperties.units.points') }}</span>
                </div>
                <div class="docx-dialog__row">
                  <label class="docx-dialog__field-label" [for]="id + '-pos-v'">
                    {{ label('imageProperties.verticalOffset') }}
                  </label>
                  <input
                    class="docx-dialog__input"
                    [id]="id + '-pos-v'"
                    [value]="d.verticalPoints"
                    (change)="update({ verticalPoints: value($event) })"
                  />
                  <span class="docx-dialog__unit">{{ label('imageProperties.units.points') }}</span>
                </div>
              }
            </section>
            <section class="docx-dialog__section">
              <div class="docx-dialog__section-label">
                {{ label('dialogs.imageProperties.altText') }}
              </div>
              <div class="docx-dialog__row">
                <label class="docx-dialog__field-label" [for]="id + '-title'">
                  {{ label('imageAltText.title') }}
                </label>
                <input
                  class="docx-dialog__input"
                  data-docx-part="title"
                  [id]="id + '-title'"
                  [value]="d.title"
                  (change)="update({ title: value($event) })"
                />
              </div>
              <div class="docx-dialog__row">
                <label class="docx-dialog__field-label" [for]="id + '-description'">
                  {{ label('imageAltText.description') }}
                </label>
                <textarea
                  class="docx-dialog__textarea"
                  data-docx-part="description"
                  [id]="id + '-description'"
                  [value]="d.description"
                  [placeholder]="label('dialogs.imageProperties.altTextPlaceholder')"
                  (change)="update({ description: value($event) })"
                ></textarea>
              </div>
            </section>
            <section class="docx-dialog__section">
              <div class="docx-dialog__section-label">{{ label('imageProperties.hyperlink') }}</div>
              <label class="docx-dialog__field-label" [for]="id + '-hyperlink'">
                {{ label('hyperlinkPopup.urlLabel') }}
              </label>
              <input
                class="docx-dialog__input docx-dialog__input--full"
                dir="ltr"
                [id]="id + '-hyperlink'"
                [value]="d.hyperlink"
                [placeholder]="label('hyperlinkPopup.urlPlaceholder')"
                (change)="update({ hyperlink: value($event) })"
              />
            </section>
            <section class="docx-dialog__section">
              <div class="docx-dialog__section-label">
                {{ label('dialogs.imageProperties.textWrapping') }}
              </div>
              <label class="docx-dialog__field-label" [for]="id + '-wrap'">
                {{ label('formattingBar.imageWrap') }}
              </label>
              <select
                class="docx-dialog__select docx-dialog__input--full"
                data-docx-part="wrap"
                [id]="id + '-wrap'"
                [disabled]="target()?.canChangeWrap === false"
                (change)="update({ wrap: $any(value($event)) })"
              >
                @for (wrap of wraps; track wrap) {
                  <option [value]="wrap" [selected]="d.wrap === wrap">
                    {{ label('imageWrap.targets.' + wrap) }}
                  </option>
                }
              </select>
            </section>
            <section class="docx-dialog__section">
              <div class="docx-dialog__section-label">{{ label('imageProperties.crop') }}</div>
              @for (edge of cropEdges; track edge.field) {
                <div class="docx-dialog__row">
                  <label class="docx-dialog__field-label" [for]="id + '-' + edge.field">
                    {{ label(edge.labelKey) }}
                  </label>
                  <input
                    class="docx-dialog__input"
                    [id]="id + '-' + edge.field"
                    [disabled]="target()?.canCrop === false"
                    [value]="d[edge.field]"
                    (change)="setCrop(edge.field, value($event))"
                  />
                </div>
              }
              @if (target()?.canCrop === false) {
                <p class="docx-dialog__hint">{{ label('imageProperties.nonPictureHint') }}</p>
              }
            </section>
          </div>
          <div class="docx-dialog__footer">
            <button
              type="button"
              class="docx-dialog__button"
              data-docx-part="cancel"
              (click)="close()"
            >
              {{ label('common.cancel') }}
            </button>
            <button
              type="button"
              class="docx-dialog__button docx-dialog__button--primary"
              data-docx-part="apply"
              (click)="apply()"
            >
              {{ label('common.apply') }}
            </button>
          </div>
        }
        <ng-content />
      </docx-native-dialog>
    }
  `,
})
export class DocxEditorImagePropertiesDialogComponent extends DocxEditorDialogBase {
  private readonly editor = injectDocxEditor();
  private readonly zone = inject(NgZone);
  private readonly image = injectEditorState(selectImage);
  private readonly basis = signal<ImagePropertiesBasis | null>(null);

  /** @internal */
  protected readonly id = `docx-image-prop-${++nextId}`;
  /** @internal */
  protected readonly draft = signal<ImagePropertiesDialogFields | null>(null);
  /** @internal */
  protected readonly errorKey = signal<string | null>(null);
  /** The picture that the dialog edits. @internal */
  protected readonly target = computed<SelectedImageState | null>(
    () => this.basis()?.image ?? null
  );
  /** @internal */
  protected readonly framesH = DRAWING_REL_FROM_H;
  /** @internal */
  protected readonly framesV = DRAWING_REL_FROM_V;
  /** @internal */
  protected readonly wraps: readonly ImageWrapTarget[] = IMAGE_WRAP_TARGETS;
  /** @internal */
  protected readonly cropEdges: readonly {
    readonly field: 'cropLeft' | 'cropTop' | 'cropRight' | 'cropBottom';
    readonly labelKey: string;
  }[] = [
    { field: 'cropLeft', labelKey: 'imageProperties.cropLeft' },
    { field: 'cropTop', labelKey: 'imageProperties.cropTop' },
    { field: 'cropRight', labelKey: 'imageProperties.cropRight' },
    { field: 'cropBottom', labelKey: 'imageProperties.cropBottom' },
  ];

  constructor() {
    super();
    // The dialog starts from the selected picture, and again when another picture or a new
    // size is selected while it is open.
    effect(() => {
      const open = this.open();
      const image = this.image();
      const editor = this.editor();
      untracked(() => {
        if (!open) {
          this.basis.set(null);
          this.draft.set(null);
          return;
        }
        const current = this.basis()?.image;
        if (!image || !editor?.surface) return;
        if (
          current &&
          current.id === image.id &&
          current.widthEmu === image.widthEmu &&
          current.heightEmu === image.heightEmu
        ) {
          return;
        }
        const { anchor } = editor.surface.state().selection;
        this.basis.set({
          image,
          paragraphId: anchor.paragraphId,
          offset: anchor.offset,
          packageRevision: editor.surface.session.packageRevision(),
        });
        this.errorKey.set(null);
        this.draft.set(imagePropertiesDraft(image));
      });
    });
  }

  /** @internal */
  protected value(event: Event): string {
    return (event.target as HTMLInputElement).value;
  }

  /** @internal */
  protected update(patch: Partial<ImagePropertiesDialogFields>): void {
    this.draft.update((draft) => (draft ? { ...draft, ...patch } : draft));
  }

  /** @internal */
  protected setCrop(
    field: 'cropLeft' | 'cropTop' | 'cropRight' | 'cropBottom',
    next: string
  ): void {
    this.update({ [field]: next });
  }

  /** A typed width sets the height too while the aspect is locked. @internal */
  protected setWidth(next: string): void {
    const draft = untracked(this.draft);
    const width = parsePoints(next);
    if (!draft?.lockAspect || width === null) return this.update({ widthPoints: next });
    this.update({ widthPoints: next, heightPoints: lockedSize(width, this.ratio(), 'width') });
  }

  /** A typed height sets the width too while the aspect is locked. @internal */
  protected setHeight(next: string): void {
    const draft = untracked(this.draft);
    const height = parsePoints(next);
    if (!draft?.lockAspect || height === null) return this.update({ heightPoints: next });
    this.update({ widthPoints: lockedSize(height, this.ratio(), 'height'), heightPoints: next });
  }

  /** @internal */
  protected resetNatural(): void {
    const intrinsic = untracked(this.target)?.intrinsic;
    if (!intrinsic) return;
    const points = (pixels: number, dpi: number) => String(Math.round((pixels * 7200) / dpi) / 100);
    this.update({
      widthPoints: points(intrinsic.pixelWidth, intrinsic.dpiX),
      heightPoints: points(intrinsic.pixelHeight, intrinsic.dpiY),
    });
  }

  /** @internal */
  protected apply(): void {
    const editor = untracked(this.editor);
    const basis = untracked(this.basis);
    const draft = untracked(this.draft);
    if (!editor || !basis || !draft) return;
    const result = imagePropertiesApply(draft, basis);
    if (result.kind === 'error') {
      this.errorKey.set(result.key);
      return;
    }
    if (result.kind === 'command') {
      const applied = this.zone.runOutsideAngular(() =>
        editor.can(result.command).ok ? editor.exec(result.command).ok : false
      );
      if (!applied) {
        this.errorKey.set('imageProperties.errors.refused');
        return;
      }
    }
    this.close();
  }

  private ratio(): number {
    const image = untracked(this.target) ?? untracked(this.image);
    if (!image || image.widthEmu <= 0) return 1;
    return image.widthEmu / image.heightEmu;
  }
}
