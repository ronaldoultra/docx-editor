import { GENERATED_ICON_PATHS } from './generated-icon-paths.ts';

/**
 * The report template designer controls (`report-template-designer` §5.1). Contextual, because
 * the controls mean nothing until a designer registers through `setReportChrome`; the designer
 * places them in its own toolbar. Each press asks the designer to act (see `report-chrome.ts`).
 */
export const REPORT_CHROME_GROUP = {
  id: 'report',
  labelKey: 'report.toolbar.group',
  contextual: true,
  controls: [
    {
      id: 'insertField',
      labelKey: 'report.toolbar.insertField',
      paths: GENERATED_ICON_PATHS['data_object'],
      state: { kind: 'command' },
    },
    {
      id: 'insertListTable',
      labelKey: 'report.toolbar.insertListTable',
      paths: GENERATED_ICON_PATHS['table'],
      state: { kind: 'command' },
    },
    {
      id: 'wrapList',
      labelKey: 'report.toolbar.wrapList',
      paths: GENERATED_ICON_PATHS['table_rows'],
      state: { kind: 'command' },
    },
    {
      id: 'wrapCondition',
      labelKey: 'report.toolbar.wrapCondition',
      paths: GENERATED_ICON_PATHS['call_split'],
      state: { kind: 'command' },
    },
    {
      id: 'wrapImage',
      labelKey: 'report.toolbar.wrapImage',
      paths: GENERATED_ICON_PATHS['image'],
      state: { kind: 'command' },
    },
    {
      id: 'preview',
      labelKey: 'report.toolbar.preview',
      paths: GENERATED_ICON_PATHS['visibility'],
      state: { kind: 'command' },
    },
  ],
} as const;
