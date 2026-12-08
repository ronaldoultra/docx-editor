// The public exports of the report template designer, re-exported by the `editor` entry. They
// live in their own file to keep `index.ts` below its line cap.

export {
  createTemplateDesigner,
  TEMPLATE_SYSTEM_FIELDS,
  TEMPLATE_VALIDATION_DELAY_MS,
} from './template-designer.ts';
export type {
  TemplateDesignLabel,
  TemplateDesignLabelKind,
  TemplateDesigner,
  TemplateDesignerHost,
  TemplateDesignerOptions,
  TemplateDesignerProblem,
  TemplateDesignerRefusalCode,
  TemplateDesignerResult,
  TemplateDesignerValidation,
  TemplateDropEntry,
  TemplateDropResult,
  TemplateFieldBoxAt,
  TemplateInsertKind,
  TemplateListTableColumn,
  TemplateListTableInsert,
  TemplateMarkerChange,
  TemplateMarkerInsert,
  TemplateMarkerWrap,
  TemplateOutlineEntry,
  TemplateSystemField,
  TemplateSystemFieldRefusal,
  TemplateWrapKind,
  TemplateWrapLevel,
} from './template-designer.ts';
export type { ReportChromeHandlers, ReportChromeSlotId } from './report-chrome.ts';
export type {
  TemplateDesignView,
  TemplateMarkerChrome,
  TemplateMarkerChromeMap,
} from './surface-template-design.ts';
