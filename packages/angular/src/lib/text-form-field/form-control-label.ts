import { computed, type Signal } from '@angular/core';
import type { TranslationKey } from '@docx-editor.dev/core/i18n';
import { injectDocxEditorContext } from '../context';
import { injectTranslation } from '../i18n';
import type { DocxEditorTranslate } from '../root.directive';

/**
 * The label function of the form field dialogs: the engine's labels (the root's `translate`
 * input), with the active catalog for a key that the engine does not answer. Call it in an
 * injection context.
 *
 * @internal
 */
export function injectFormControlLabel(): Signal<DocxEditorTranslate> {
  const context = injectDocxEditorContext();
  const translation = injectTranslation();
  return computed(() => {
    const own = context?.engineTranslate() ?? null;
    const t = translation.t();
    return (key, params) => {
      const translated = own?.(key, params);
      return translated === undefined || translated === key
        ? t(key as TranslationKey, params)
        : translated;
    };
  });
}
