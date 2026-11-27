import type { DocxEditorKeywordsOptions, DocxKeywordKey } from '@docx-editor.dev/angular';

/** The keys that the host knows. A real host reads them from its back end. */
export const SAMPLE_KEYWORD_KEYS: readonly DocxKeywordKey[] = [
  { key: 'person', label: 'Cliente' },
  { key: 'company', label: 'Empresa' },
  { key: 'date', label: 'Data do atendimento' },
];

/** The values of one service record, which fill the value fields of the keywords pane. */
export const SAMPLE_SERVICE_RECORD: Readonly<Record<string, string>> = {
  person: 'João',
  company: 'Oficina Exemplo Ltda.',
  date: '27/11/2026',
};

/** The keywords pane options of the packaged variant. */
export const SAMPLE_KEYWORDS: DocxEditorKeywordsOptions = {
  keys: SAMPLE_KEYWORD_KEYS,
  values: SAMPLE_SERVICE_RECORD,
};
