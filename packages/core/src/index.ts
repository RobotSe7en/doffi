export { resolveWordGridInsertion } from "./word-grid-insertion.js";
export type { WordGridHistoryCell } from "./word-grid-insertion.js";
export * from "./word-row-exceptions.js";
export * from "./contracts/word-conditional.js";
export {
  wordTableRegions,
  wordTableRowRegions,
  wordTableRowCellProperties,
  wordTableCellProperties,
  resolveWordTableStyle,
  resolveWordStyleRun,
} from "./word-style-context.js";
export type { WordTableEmptyParagraph } from "./contracts/word-table-continuation.js";
export { wordScriptRole } from "./word-script.js";
export type { WordScriptRole } from "./word-script.js";
export {
  FORMAT_VERSION,
  PROTOCOL_VERSION,
  DocumentKindSchema,
  PackagePathSchema,
  RectangleSchema,
} from "./contracts/primitives.js";
export type { DocumentKind, Rectangle } from "./contracts/primitives.js";
export * from "./contracts/document.js";
export * from "./contracts/word.js";
export * from "./contracts/word-drawing.js";
export * from "./contracts/word-reference.js";
export * from "./contracts/word-math.js";
export * from "./contracts/word-control.js";
export { parseWordMath, validateWordMath } from "./word-math.js";
export {
  DrawingGeometrySchema,
  DrawingPresetSchema,
  DrawingTextPropertiesSchema,
} from "./contracts/drawing.js";
export * from "./contracts/presentation.js";
export type { DrawingTextProperties } from "./contracts/drawing.js";
export { ChartAppearanceSchema } from "./contracts/chart.js";
export type { ChartAppearance } from "./contracts/chart.js";
export * from "./contracts/workbook.js";
export * from "./contracts/annotations.js";
export * from "./contracts/events.js";
export { DocumentError } from "./errors.js";
export { createOpaqueId } from "./identifiers.js";
export * from "./schema-registry.js";
export { DEFAULT_DOCUMENT_READ_LIMITS, captureContentModel, openDocument } from "./document-model.js";
export { createPresentation } from "./presentation.js";
export type { CreatePresentationOptions } from "./presentation.js";
export { DEFAULT_WORKBOOK_READ_LIMITS } from "./workbook/model.js";
export { resolveWorkbookCommentMention } from "./workbook/comment-mentions.js";
export type { NumberDisplayPart as WorkbookNumberDisplayPart } from "./workbook/format-numeric.js";
export { createWorkbookNumberFormatter } from "./workbook/number-formatter.js";
export { workbookBuiltinNumberFormat } from "./workbook/builtin-number-format.js";
export { resolveWorkbookDisplayLocale } from "./workbook/display-locale.js";
export { AxisDimensions as WorkbookAxisDimensions } from "./workbook/axis-dimensions.js";
export { WorkbookRegionIndex } from "./workbook/region-index.js";
export type {
  AxisOverride as WorkbookAxisOverride,
  AxisCell as WorkbookAxisCell,
} from "./workbook/axis-dimensions.js";
export {
  WorkbookTableRegions,
  workbookTableRegionBorders,
  workbookTableRegionOrder,
} from "./workbook/table-regions.js";
export type {
  WorkbookTableRegionElement,
  WorkbookTableRegionMatch,
} from "./workbook/table-regions.js";
export {
  createWorkbookTableFormatResolver,
  createWorkbookConditionalFormatResolver,
} from "./workbook/display-format.js";
export type {
  WorkbookNumberFormatter,
  WorkbookNumberFormatterOptions,
  WorkbookDisplayFormat,
  WorkbookNumberDisplay,
} from "./workbook/number-formatter.js";
export type { WorkbookNumberMeasure } from "./workbook/format-general-section.js";
export type { NumberFormatColor as WorkbookNumberFormatColor } from "./workbook/number-format.js";
export { DEFAULT_WORKBOOK_INDEXED_COLORS } from "./workbook/indexed-colors.js";
export { parseFormula as parseWorkbookFormula } from "./workbook/formula.js";
export { parseR1C1Formula as parseWorkbookR1C1Formula } from "./workbook/formula.js";
export type {
  FormulaExpression as WorkbookFormulaExpression,
  FormulaOrigin as WorkbookFormulaOrigin,
} from "./workbook/formula.js";
export { printFormula as printWorkbookFormula } from "./workbook/formula-print.js";
export { printR1C1Formula as printWorkbookR1C1Formula } from "./workbook/formula-print.js";
export { copyFormula as copyWorkbookFormula } from "./workbook/formula-rewrite.js";
export { rewriteFormula as rewriteWorkbookFormula } from "./workbook/formula-rewrite.js";
export type {
  FormulaLocation as WorkbookFormulaLocation,
  FormulaReferenceChange as WorkbookFormulaReferenceChange,
  FormulaRewriteBindings as WorkbookFormulaRewriteBindings,
} from "./workbook/formula-rewrite.js";
export { resolveWorkbookSortLayout } from "./workbook/sort-layout.js";
export type { WorkbookSortLayout } from "./workbook/sort-layout.js";
export { resolveWorkbookCellFormat } from "./workbook/cell-format.js";
export type { WorkbookCellFormat } from "./workbook/cell-format.js";
export { isTextBoundary as isDocumentTextBoundary } from "./document/text.js";
export { SourceStyleResolver, resolveSourceCssVariables } from "./document/source-css.js";
export { drawingColorTransformNames, drawingColorTransformMaximum, maxDrawingColorTransforms, parseDrawingColorTransforms } from "./document/drawing-color-transforms.js";
export { evaluatePresentationCustomGeometry } from "./presentation-custom-geometry.js";
export { PresentationCustomGeometrySchema } from "./contracts/presentation.js";
export type { PresentationCustomGeometry } from "./contracts/presentation.js";
export type {
  SourceStyleMap,
  SourceStyleNode,
  SourceStyleResolverOptions,
} from "./document/source-css.js";
export {
  length as resolveSourceCssLength,
  color as resolveSourceCssColor,
} from "./document/css-values.js";
export type { LengthContext as SourceCssLengthContext } from "./document/css-values.js";
export type {
  WorkbookReferenceLocation,
  WorkbookReferenceArea,
  WorkbookReferenceResult,
} from "./workbook/reference.js";
export { createWorkbookScalarEvaluator, copyWorkbookScalarContext } from "./workbook/scalar.js";
export { captureWorkbookModel } from "./workbook/source.js";
export { iterateWorkbookRows } from "./workbook/rows.js";
export type {
  WorkbookScalarEvaluator,
  WorkbookScalarResult,
  WorkbookScalarUnavailable,
  WorkbookScalarLimits,
  WorkbookScalarQueryOptions,
} from "./workbook/scalar.js";
export type { WorkbookScalarContext } from "./workbook/scalar.js";
export { readWorkbookChangeImpact } from "./workbook/change-impact.js";
export type { WorkbookChangeImpact } from "./workbook/change-impact.js";
export {
  createWorkbookCalculator,
  DEFAULT_WORKBOOK_CALCULATION_LIMITS,
  WORKBOOK_CALCULATION_VERSION,
} from "./workbook/calculation.js";
export { createWorkbookCachedEvaluator, createWorkbookCalculatedEvaluator } from "./workbook/calculated-evaluator.js";
export {
  collectWorkbookFilteredRows,
  readWorkbookRowVisibility,
  DEFAULT_WORKBOOK_ROW_VISIBILITY_LIMITS,
} from "./workbook/row-visibility.js";
export type {
  WorkbookRowVisibility,
  WorkbookRowVisibilityRequest,
  WorkbookRowVisibilityOptions,
  WorkbookRowVisibilityLimits,
  WorkbookRowVisibilityResult,
} from "./workbook/row-visibility.js";
export type {
  WorkbookCalculator,
  WorkbookCalculationLimits,
  WorkbookCalculationOptions,
  WorkbookCalculationResult,
  WorkbookCalculatedCell,
} from "./workbook/calculation.js";
export { readWorkbookRules, DEFAULT_WORKBOOK_RULE_LIMITS } from "./workbook/rule-reader.js";
export type {
  WorkbookRuleReadLimits,
  WorkbookRuleReadRequest,
  WorkbookRuleReadOptions,
  WorkbookRuleReadResponse,
  WorkbookRuleCell,
  WorkbookRuleValue,
  WorkbookRuleIssue,
  WorkbookConditionalEvaluation,
  WorkbookValidationEvaluation,
} from "./workbook/rule-reader.js";
export { createSharedFormulaTable as createSharedWorkbookFormulas } from "./workbook/shared-formula.js";
export type { SharedFormulaTable as SharedWorkbookFormulas } from "./workbook/shared-formula.js";
export { readPresentationGeometry, isPresentationCommentPoint, matchPresentationPlaceholder } from "./document/presentation.js";
export { evaluatePresentationPreset } from "./presentation-geometry.js";
export type {
  PresentationPathCommand,
  PresentationPresetGeometry,
} from "./presentation-geometry.js";
export { collectDocumentAssets, createAssetDescriptor } from "./assets.js";
export { WordNativeFragmentCollectionSchema } from "./contracts/word.js";
export type {
  AssetProvider, ChangeMapping, DeepReadonly, DocumentPackage, DocumentModel,
  DocumentNode, DocumentReadLimits, DocumentSnapshot, ContentDocumentModel,
  ContentDocumentSnapshot, WorkbookModel, WorkbookSnapshot, WorkbookCell,
  WorkbookWindow, WorkbookReadLimits, OpenDocumentOptions, TextOffsetMapping,
  TextRangeTransfer, DocumentNodeChange, WorkbookRangeChange, WorkbookStructureMapping,
} from "./runtime.js";

export { createWordDocument } from "./word.js";
export type { CreateWordDocumentOptions } from "./word.js";

export {
  WORD_ART_PAGE_BORDER_STYLES,
  WordPageBorderSchema,
  WordPageBordersSchema,
  WordLineNumbersSchema,
} from "./contracts/word-page.js";
export type {
  WordArtPageBorderStyle,
  WordPageBorder,
  WordPageBorders,
  WordLineNumbers,
} from "./contracts/word-page.js";
export {
  WordPageBackgroundSchema,
  WordProtectionSchema,
  WordThemeSchema,
  WordDocumentPropertiesSchema,
  WordTemplateSchema,
  WordBuildingBlockSchema,
} from "./contracts/word.js";
export type {
  WordPageBackground,
  WordProtection,
  WordTheme,
  WordDocumentProperties,
  WordTemplate,
  WordBuildingBlock,
} from "./contracts/word.js";
export {
  WordCitationSourceTypeSchema,
  WordCitationAuthorSchema,
  WordCitationSourceSchema,
  WordBibliographyStyleSchema,
  WordBibliographySchema,
  formatWordCitation,
  formatWordBibliographyEntry,
  formatWordBibliography,
} from "./word-bibliography.js";
export type {
  WordCitationSourceType,
  WordCitationAuthor,
  WordCitationSource,
  WordBibliographyStyle,
  WordBibliography,
  WordCitationFormatOptions,
} from "./word-bibliography.js";
export { wordColorLuminance } from "./word-color.js";
export { wordDrawingTransforms } from "./word-drawing.js";
export { wordDrawingDimensions } from "./word-drawing-size.js";

export * from "./contracts/word-chart.js";
export * from "./contracts/word-comment.js";
export * from "./contracts/word-revision.js";

export * from "./contracts/word-text-style.js";

export { expandWordRevisionGroups } from "./word-revision-groups.js";

export {
  WordInlineContentSemanticsSchema,
  WordContentSemanticsSchema,
} from "./contracts/word-content.js";
export type { WordInlineContentSemantics, WordContentSemantics } from "./contracts/word-content.js";

// Shared v3 chunked kernel and storage.
export { assetDigest } from "./document/assets.js";
export * from "./kernel/types.js";
export { createInitialChunkSnapshotBuilder } from "./kernel/initial-snapshot.js";
export { createDocumentKernel, DocumentKernelState } from "./kernel/document-kernel.js";
export { FugueText } from "./kernel/fugue-text.js";
export { KernelPeritext } from "./kernel/peritext.js";
export { KernelMovableTree } from "./kernel/movable-tree.js";
export { KernelLwwMap } from "./kernel/lww-map.js";
export { KernelSuggestionOverlay } from "./kernel/suggestion-overlay.js";
export { utf16RangeToItemAnchor, itemAnchorToUtf16Range } from "./kernel/anchors.js";
export type { KernelTextBlock, ItemAnchorProjection } from "./kernel/anchors.js";
export { ChunkIdSchema, SuggestionBranchIdSchema, ItemIdSchema, ItemSpanSchema, VersionVectorSchema, KernelValueSchema, KernelOpPayloadSchema, OpEnvelopeSchema, KernelChunkSnapshotSchema, KernelOutlineEntrySchema, ChunkIndexEntrySchema, ChunkManifestSchema, StyleTokensSchema, SuggestionOverlaySchema, ItemRangeAnchorSchema, ActorPresenceSchema } from "./chunk-package/schema.js";
export type { ChunkManifest, ChunkStyleTokens } from "./chunk-package/schema.js";
export {
  validateKernelValue, type ChunkCodecBudgets, encodeKernelValue, decodeKernelValue,
  encodeChunkSnapshot, decodeChunkSnapshot, encodeOpLogFrame, decodeOpLogFrame,
  encodeChunkManifest, decodeChunkManifest, encodeStyleTokens, decodeStyleTokens,
  encodeSuggestionOverlay, decodeSuggestionOverlay, encodeThemeCss, decodeThemeCss,
} from "./chunk-package/codec.js";
export * from "./chunk-package/asset-cache.js";
export * from "./chunk-package/sync-codec.js";
export * from "./chunk-package/memory-store.js";
export { filterSnapshotTail } from "./chunk-package/snapshot-history.js";
export { createKernelEngine } from "./worker/kernel-engine-ts.js";
export type { KernelEngineOptions } from "./worker/kernel-engine-ts.js";
export { createKernelClient, DEFAULT_KERNEL_WORKER_URL, resolveDefaultKernelWorkerUrl } from "./worker/kernel-worker-client.js";
export type { KernelClient, KernelClientOptions } from "./worker/kernel-worker-client.js";
export { createKernelWorkerServer } from "./worker/kernel-worker-server.js";
export type { KernelWorkerServer } from "./worker/kernel-worker-server.js";
export { DOFFI_KERNEL_PROTOCOL } from "./worker/protocol.js";
export type { KernelMessageEndpoint, KernelExecution, KernelAbortSignal, KernelTransportOptions } from "./worker/protocol.js";

// Three-format chunk packages and Kernel sessions form the public editing boundary.
export * from "./word-v3/index.js";

// Additive columnar workbook and independent-slide v3 runtimes.
export type { ChunkPackageStore } from "./chunk-package/store.js";
export { BoundedSyncHistory, vectorSeq, opEnd } from "./chunk-package/sync-history.js";
export * from "./workbook-v3/index.js";
export * from "./presentation-v3/index.js";

export { wordImageSize as readChunkImageDimensions } from "./word-v3/image-size.js";

export { createWorkbookChartSource, DEFAULT_CHART_READ_LIMITS } from "./workbook/chart-source.js";
export type { WorkbookChartReadLimits, WorkbookChartReadRequest, WorkbookChartCell, WorkbookChartReferenceData, WorkbookChartReferenceSlot, WorkbookChartData, WorkbookChartReadResponse, WorkbookChartSource } from "./workbook/chart-source.js";
export { openContentModelFromTree, openContentModelFromCas } from "./document/state.js";
export { createTreeAssetDescriptor } from "./document/tree-input.js";
export type { ContentTreeInput, ContentTreeNode } from "./document/tree-input.js";
export { walkContentDocumentTree } from "./document/model-source.js";
export type { ContentTreeVisitor } from "./document/model-source.js";

export { validateAssetFormat } from "./document/assets.js";
export { normalizeCss, type CssBudget } from "./document/css.js";
export { validateWord } from "./document/word.js";
export { validateAnnotations } from "./document/annotations.js";
export type { WordValidationIndex } from "./document/html.js";

// Internal primitives shared by the incremental Word package boundary.
export { readLimits } from "./document/validation.js";
export { validateManifest } from "./document/manifest.js";
export { resolveReference } from "./document/package.js";
export { validateHtmlAttribute, bodyTags, structuralTags } from "./document/html.js";
export { byteSize, normalizeJsonSizes } from "./document/tree-input.js";
export type { WordLocalRecords, WordStreamValidation } from "./document/word.js";
export { WordMetadataSchema, WordNativeContentSchema } from "./contracts/word.js";
