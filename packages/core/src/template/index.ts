// `@docx-editor.dev/core/template`: report templates. Content controls tagged `dx:` mark the
// fields, lists, conditions, and images that a fill writes from a data object.
//
// The lane is runtime-neutral and DOM-free, so a template fills in a browser, a Web Worker,
// or Node.js. Its value edge is `store`; it may name `contracts` types.

export {
  MAX_TEMPLATE_PATH_LENGTH,
  MAX_TEMPLATE_PATH_SEGMENTS,
  TEMPLATE_AGGREGATE_KINDS,
  TEMPLATE_MARKER_KINDS,
  TEMPLATE_SYSTEM_FIELD_NAMES,
  TEMPLATE_TAG_PREFIX,
  isTemplateAggregateKind,
  parseTemplateDataPath,
  parseTemplateTag,
  type TemplateAggregateKind,
  type TemplateDataPath,
  type TemplateMarkerKind,
  type TemplatePathFailure,
  type TemplatePathParse,
  type TemplateSystemFieldName,
  type TemplateTagParse,
} from './template-tag.ts';
export {
  MAX_COMPARISON_NUMBER_LENGTH,
  MAX_COMPARISON_STRING_LENGTH,
  evaluateTemplateComparison,
  parseTemplateComparison,
  templateComparisonLabel,
  templateComparisonText,
  type TemplateComparison,
  type TemplateComparisonFailure,
  type TemplateComparisonLiteral,
  type TemplateComparisonOperator,
  type TemplateComparisonParse,
} from './template-condition.ts';
export {
  schemaCatalog,
  templateAggregateKey,
  type TemplateAggregateKey,
} from './template-aggregate.ts';
export {
  MAX_TEMPLATE_MARKERS,
  collectTemplateMarkers,
  templateStoryParts,
  type CollectTemplateMarkersOptions,
  type TemplateCollectProblem,
  type TemplateCollectProblemCode,
  type TemplateControlMarker,
  type TemplateInvalidControl,
  type TemplateKeywordMarker,
  type TemplateListPrototype,
  type TemplateMarker,
  type TemplateMarkerCollection,
  type TemplateStory,
} from './template-markers.ts';
export {
  MAX_DATE_PATTERN_LENGTH,
  parseTemplateDatePattern,
  type TemplateDatePart,
  type TemplateDatePatternParse,
  type TemplateDateToken,
} from './template-date-pattern.ts';
export {
  MAX_BOOLEAN_LABEL_LENGTH,
  MAX_DECIMALS,
  MAX_SCHEMA_FIELDS,
  TEMPLATE_NOW_SCHEMA_KEY,
  parseSchemaKey,
  readTemplateSchema,
  type TemplateDateFormat,
  type TemplateFieldFormat,
  type TemplateFieldType,
  type TemplateSchema,
  type TemplateSchemaField,
  type TemplateSchemaProblem,
  type TemplateSchemaRead,
  type TemplateSchemaSegment,
} from './template-schema.ts';
export {
  DEFAULT_ISSUED_AT_PATTERN,
  issuedAtText,
  resolveIssuedAt,
} from './template-system-fields.ts';
export {
  scanParagraphKeywords,
  type TemplateInvalidKeyword,
  type TemplateKeyword,
  type TemplateParagraphKeywords,
} from './template-keywords.ts';
export { MAX_TEMPLATE_FONTS, templateFonts } from './template-fonts.ts';
export {
  MAX_TEMPLATE_LIST_DEPTH,
  templateKindMismatch,
  validateTemplate,
  validateTemplatePackage,
  type TemplateProblem,
  type TemplateProblemCode,
  type TemplateValidation,
  type ValidateTemplateOptions,
} from './template-validate.ts';
export {
  MAX_DATA_ROWS,
  MAX_GROUP_LEVELS,
  MAX_SUM_DECIMALS,
  attachRows,
  groupRows,
  type AttachRowsOptions,
  type DataRecord,
  type DataRefusalCode,
  type DataResult,
  type DataWarning,
  type GroupLevel,
  type GroupRowsOptions,
} from './template-data.ts';
export {
  elementScope,
  hasTemplateValue,
  isTemplateTruthy,
  lookupTemplateValue,
  rootScope,
  type TemplateLookup,
  type TemplateScope,
} from './template-lookup.ts';
export {
  DEFAULT_TEMPLATE_LOCALE,
  formatTemplateDate,
  formatTemplateValue,
  parseTemplateIsoDate,
  resolveTemplateLocale,
  type TemplateDateValue,
  type TemplateFormatResult,
} from './template-format.ts';
export {
  fillTemplate,
  type FillTemplateOptions,
  type FillTemplateResult,
  type TemplateFillRejection,
  type TemplateFillRejectionCode,
  type TemplateFillWarning,
  type TemplateFillWarningCode,
} from './template-fill.ts';
export {
  DEFAULT_FILL_LIMITS,
  TemplateFillAbortError,
  type ResolvedFillLimits,
  type TemplateFillLimits,
} from './template-fill-limits.ts';
export {
  MAX_SAMPLE_DEPTH,
  MAX_SAMPLE_LIST_ELEMENTS,
  MAX_SAMPLE_PATHS,
  type SampleLimit,
  type SampleLimitProblem,
  type SampleValueType,
} from './template-sample-walk.ts';
export {
  fieldCatalog,
  fieldsInScope,
  type TemplateCatalogEntry,
  type TemplateCatalogNote,
  type TemplateCatalogProblem,
  type TemplateCatalogSource,
  type TemplateCatalogType,
  type TemplateFieldCatalog,
  type TemplateScopedField,
} from './template-catalog.ts';
export {
  INFERRED_DATE_PATTERN,
  inferSchema,
  type InferredFieldDefinition,
  type InferredTemplateSchema,
  type TemplateSchemaInference,
} from './template-infer-schema.ts';
