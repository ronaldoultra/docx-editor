// Providers for every Angular unit test (`providersFile` in `angular.json`). The adapter
// defaults to Portuguese (Brazil), and the specs check the English labels, so each test
// provides the English catalog. A spec that checks the default resets the test module.
import type { EnvironmentProviders, Provider } from '@angular/core';
import { en } from '@docx-editor.dev/core/i18n';
import { provideDocxEditorI18n } from './lib/i18n';

const providers: (Provider | EnvironmentProviders)[] = [provideDocxEditorI18n(en)];

export default providers;
