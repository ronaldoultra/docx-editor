// The inputs and the variant of every shape and chart part. A part element renders no box of its
// own (`display: contents`), so its control is the part's visual root.

import {
  Directive,
  booleanAttribute,
  computed,
  inject,
  input,
  type Signal,
  type Type,
} from '@angular/core';
import type { TranslationKey } from '@docx-editor.dev/core/i18n';
import { injectTranslation } from '../i18n';
import {
  DOCX_OBJECT_CONTROL_VARIANT,
  type ObjectControlVariant,
  type ObjectSlotId,
} from './object-control';

/**
 * A part component: it renders one slot, and its static `docxSlot` names the slot.
 *
 * @public
 */
export type ObjectPartComponent<C, S extends ObjectSlotId> = Type<C> & { readonly docxSlot: S };

/** A translator with a plain string key, as the core helpers take it. @internal */
export type ObjectTranslate = (key: string, params?: Record<string, string | number>) => string;

/** The inputs of every part. @internal */
@Directive({ host: { style: 'display: contents' } })
export abstract class DocxObjectPart {
  /** A class name added to the control's root. */
  readonly className = input<string | undefined>(undefined);
  /** Replaces the label, which defaults to the slot's translated name. */
  readonly label = input<string | undefined>(undefined);
  /** Default `field`, or `compact` inside the toolbar. */
  readonly variant = input<ObjectControlVariant | undefined>(undefined);
  /** Renders nothing, so a toolbar override can remove the slot. */
  readonly hidden = input(false, { transform: booleanAttribute });

  private readonly inherited = inject(DOCX_OBJECT_CONTROL_VARIANT);
  private readonly i18n = injectTranslation();

  /** The variant: the part's own input, else the one its container provides. @internal */
  protected readonly resolvedVariant: Signal<ObjectControlVariant> = computed(
    () => this.variant() ?? this.inherited
  );
  /** @internal */
  protected readonly compact = computed(() => this.resolvedVariant() === 'compact');
  /** @internal */
  protected readonly translate: Signal<ObjectTranslate> = computed(() => {
    const t = this.i18n.t();
    return (key, params) => t(key as TranslationKey, params);
  });
}

/** The inputs of a part whose control is a button. @internal */
@Directive()
export abstract class DocxObjectButtonPart extends DocxObjectPart {
  /** Replaces the slot's icon in the compact variant: SVG path data in the `0 -960 960 960` box. */
  readonly icon = input<readonly string[] | undefined>(undefined);
}
