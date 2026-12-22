export { resolveWordGridInsertion } from "./word-grid-insertion.js";
export type { WordGridHistoryCell } from "./word-grid-insertion.js";
export {
  wordRowExceptionKey,
  wordRowExceptionProperties,
  wordRowExceptionCss,
  wordEffectiveTableProperties,
  wordRowExceptionCellProperties,
} from "./word-row-exceptions.js";
export { WordConditionalFormatValueSchema, WordConditionalFormatSchema } from "./contracts/word-conditional.js";
export type { WordConditionalFormatValue } from "./contracts/word-conditional.js";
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
export {
  PageSetupSchema,
  DocumentSectionSchema,
  AssetDescriptorSchema,
  ContentDocumentManifestSchema,
  WorkbookManifestSchema,
  DocumentManifestSchema,
  WordDocumentMetadataSchema,
  ContentDocumentMetadataSchema,
  DocumentMetadataSchema,
  ContextStyleSchema,
} from "./contracts/document.js";
export type {
  PageSetup,
  DocumentSection,
  AssetDescriptor,
  ContentDocumentManifest,
  WorkbookManifest,
  DocumentManifest,
  WordDocumentMetadata,
  ContentDocumentMetadata,
  DocumentMetadata,
  ContextStyle,
} from "./contracts/document.js";
export {
  WordTableRegionSchema,
  WordNativeContentSchema,
  WordNativeFragmentCollectionSchema,
  WordStorySchema,
  WordStyleSchema,
  WordNumberLevelSchema,
  WordTypographySchema,
  WordPageBackgroundSchema,
  WordProtectionSchema,
  WordThemeSchema,
  WordDocumentPropertiesSchema,
  WordTemplateSchema,
  WordBuildingBlockSchema,
  WordMetadataSchema,
} from "./contracts/word.js";
export type {
  WordNativeContent,
  WordTypography,
  WordPageBackground,
  WordProtection,
  WordTheme,
  WordDocumentProperties,
  WordTemplate,
  WordBuildingBlock,
  WordMetadata,
  WordNumberLevel,
} from "./contracts/word.js";
export {
  WordDrawingLayoutSchema,
  WordDrawingTextSchema,
  WordDrawingSchema,
  WordDrawingInputSchema,
  WordDrawingOperationSchema,
} from "./contracts/word-drawing.js";
export type { WordDrawing, WordDrawingLayout, WordDrawingOperation } from "./contracts/word-drawing.js";
export {
  WordNoteSchema,
  WordNoteReferenceSchema,
  WordNoteOptionsSchema,
  WordReferenceOperationSchema,
} from "./contracts/word-reference.js";
export type { WordReferenceOperation } from "./contracts/word-reference.js";
export {
  WordMathStyleSchema,
  WordMathNodeSchema,
  WordMathTreeSchema,
  WordEquationSchema,
  WordMathOperationSchema,
} from "./contracts/word-math.js";
export type { WordMathNode, WordMathTree, WordMathOperation } from "./contracts/word-math.js";
export {
  WordControlPropertiesSchema,
  WordControlSchema,
  WordControlOperationSchema,
} from "./contracts/word-control.js";
export type { WordControl, WordControlOperation } from "./contracts/word-control.js";
export { parseWordMath, validateWordMath } from "./word-math.js";
export { DrawingGeometrySchema, DrawingPresetSchema, DrawingTextPropertiesSchema } from "./contracts/drawing.js";
export {
  PresentationSizeSchema,
  PresentationGeometrySchema,
  PresentationPresetSchema,
  PresentationCustomGeometrySchema,
  PresentationObjectSchema,
  PresentationDataSetSchema,
  PresentationChartSchema,
  PresentationMetadataSchema,
  PresentationDocumentMetadataSchema,
} from "./contracts/presentation.js";
export type {
  PresentationSize,
  PresentationGeometry,
  PresentationCustomGeometry,
  PresentationObject,
  PresentationDataSet,
  PresentationChart,
  PresentationMetadata,
  PresentationDocumentMetadata,
} from "./contracts/presentation.js";
export type { DrawingTextProperties } from "./contracts/drawing.js";
export { ChartAppearanceSchema } from "./contracts/chart.js";
export type { ChartAppearance } from "./contracts/chart.js";
export {
  WorkbookChunkDescriptorSchema,
  WorkbookDefinedNameSchema,
  WorkbookHyperlinkSchema,
  WorkbookObjectHyperlinkSchema,
  WorkbookPrintRunSchema,
  WorkbookPrintBandSchema,
  WorkbookPrintSchema,
  WorkbookNumberFormatSchema,
  WorkbookRowDimensionSchema,
  WorkbookColumnDimensionSchema,
  WorkbookSheetSchema,
  WorkbookMetadataSchema,
  WorkbookDocumentMetadataSchema,
  WorkbookErrorValueSchema,
  WorkbookValueSchema,
  WorkbookFormulaSourceSchema,
  WorkbookStyleApplicationSchema,
  WorkbookCellStylesSchema,
  WorkbookChartCacheSchema,
  WorkbookChartReferenceSchema,
  WorkbookChartLiteralSchema,
  WorkbookChartVectorSchema,
  WorkbookChartLabelSchema,
  WorkbookChartSchema,
  WorkbookCommentAuthorSchema,
  WorkbookNoteBoxSchema,
  WorkbookNoteBoxDifferenceSchema,
  WorkbookCommentMentionSchema,
  WorkbookCommentSchema,
  WorkbookDrawingMarkerSchema,
  WorkbookDrawingAnchorSchema,
  WorkbookPresetSchema,
  WorkbookDrawingLocksSchema,
  WorkbookObjectSchema,
  WorkbookRowSchema,
  WorkbookColumnSchema,
  WorkbookCoordinateSchema,
  WorkbookRangeSchema,
  WorkbookRuleFormulaSchema,
  WorkbookComparisonSchema,
  WorkbookColorThresholdSchema,
  WorkbookConditionalRuleSchema,
  WorkbookDataValidationSchema,
  WorkbookFilterComparisonSchema,
  WorkbookFilterDateSchema,
  WorkbookDynamicFilterSchema,
  WorkbookFilterCriterionSchema,
  WorkbookSortSchema,
  WorkbookAutoFilterSchema,
  WorkbookDifferentialSchema,
  WorkbookTableStyleRegionSchema,
  WorkbookTableStyleSchema,
  WorkbookTableStyleReferenceSchema,
  WorkbookTableColumnSchema,
  WorkbookTableSchema,
} from "./contracts/workbook.js";
export type {
  WorkbookChunkDescriptor,
  WorkbookDefinedName,
  WorkbookHyperlink,
  WorkbookObjectHyperlink,
  WorkbookPrint,
  WorkbookPrintBand,
  WorkbookPrintRun,
  WorkbookNumberFormat,
  WorkbookSheet,
  WorkbookMetadata,
  WorkbookDocumentMetadata,
  WorkbookValue,
  WorkbookFormulaSource,
  WorkbookStyleApplication,
  WorkbookCellStyles,
  WorkbookChartCache,
  WorkbookChartReference,
  WorkbookChartLiteral,
  WorkbookChartVector,
  WorkbookChartLabel,
  WorkbookChart,
  WorkbookCommentAuthor,
  WorkbookNoteBox,
  WorkbookNoteBoxDifference,
  WorkbookCommentMention,
  WorkbookComment,
  WorkbookDrawingMarker,
  WorkbookDrawingAnchor,
  WorkbookObject,
  WorkbookCoordinate,
  WorkbookRange,
  WorkbookConditionalRule,
  WorkbookColorThreshold,
  WorkbookDataValidation,
  WorkbookAutoFilter,
  WorkbookFilterCriterion,
  WorkbookFilterDate,
  WorkbookSort,
  WorkbookTableStyle,
  WorkbookTableStyleReference,
  WorkbookTable,
  WorkbookTableColumn,
} from "./contracts/workbook.js";
export {
  TextRangeSchema,
  AnchorSchema,
  AnnotationStatusSchema,
  AnnotationReplySchema,
  AnnotationSchema,
  AnnotationsSchema,
} from "./contracts/annotations.js";
export type { TextRange, Anchor, AnnotationStatus, AnnotationReply, Annotation } from "./contracts/annotations.js";
export { DocumentErrorCodeSchema, ValidationIssueSchema, DocumentErrorDataSchema } from "./contracts/events.js";
export type { DocumentErrorCode, ValidationIssue, DocumentErrorData } from "./contracts/events.js";
export { DocumentError } from "./errors.js";
export { createOpaqueId } from "./identifiers.js";
export { parseContract, getContractJsonSchema, contractSchemas, CONTRACT_NAMES } from "./schema-registry.js";
export type { ContractSchemas, ContractName, ContractValue, ContractJsonSchema } from "./schema-registry.js";
export { DEFAULT_DOCUMENT_READ_LIMITS } from "./document-model.js";
export { createPresentation } from "./presentation/create-presentation.js";
export type { CreatePresentationOptions } from "./presentation/create-presentation.js";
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
export type { WorkbookTableRegionElement, WorkbookTableRegionMatch } from "./workbook/table-regions.js";
export { createWorkbookConditionalFormatResolver } from "./workbook/display-format.js";
export type {
  WorkbookNumberFormatter,
  WorkbookNumberFormatterOptions,
  WorkbookDisplayFormat,
  WorkbookNumberDisplay,
} from "./workbook/number-formatter.js";
export type { WorkbookNumberMeasure } from "./workbook/format-general-section.js";
export type { NumberFormatColor as WorkbookNumberFormatColor } from "./workbook/number-format.js";
export { DEFAULT_WORKBOOK_INDEXED_COLORS } from "./workbook/indexed-colors.js";
export {
  parseFormula as parseWorkbookFormula,
  parseR1C1Formula as parseWorkbookR1C1Formula,
} from "./workbook/formula.js";
export type {
  FormulaExpression as WorkbookFormulaExpression,
  FormulaOrigin as WorkbookFormulaOrigin,
} from "./workbook/formula.js";
export {
  printFormula as printWorkbookFormula,
  printR1C1Formula as printWorkbookR1C1Formula,
} from "./workbook/formula-print.js";
export {
  copyFormula as copyWorkbookFormula,
  rewriteFormula as rewriteWorkbookFormula,
} from "./workbook/formula-rewrite.js";
export type {
  FormulaLocation as WorkbookFormulaLocation,
  FormulaReferenceChange as WorkbookFormulaReferenceChange,
  FormulaRewriteBindings as WorkbookFormulaRewriteBindings,
} from "./workbook/formula-rewrite.js";
export { resolveWorkbookSortLayout } from "./workbook/sort-layout.js";
export type { WorkbookSortLayout } from "./workbook/sort-layout.js";
export type { WorkbookCellFormat } from "./workbook/cell-format.js";
export { isTextBoundary as isDocumentTextBoundary } from "./document/text.js";
export { SourceStyleResolver, resolveSourceCssVariables } from "./document/source-css.js";
export {
  drawingColorTransformNames,
  drawingColorTransformMaximum,
  maxDrawingColorTransforms,
  parseDrawingColorTransforms,
} from "./document/drawing-color-transforms.js";
export { evaluatePresentationCustomGeometry } from "./presentation-custom-geometry.js";
export type { SourceStyleMap, SourceStyleNode, SourceStyleResolverOptions } from "./document/source-css.js";
export { length as resolveSourceCssLength, color as resolveSourceCssColor } from "./document/css-values.js";
export type { LengthContext as SourceCssLengthContext } from "./document/css-values.js";
export type {
  WorkbookReferenceLocation,
  WorkbookReferenceArea,
  WorkbookReferenceResult,
} from "./workbook/reference.js";
export { copyWorkbookScalarContext } from "./workbook/scalar.js";
export type {
  WorkbookScalarEvaluator,
  WorkbookScalarResult,
  WorkbookScalarUnavailable,
  WorkbookScalarLimits,
  WorkbookScalarQueryOptions,
  WorkbookScalarContext,
} from "./workbook/scalar.js";
export type { WorkbookChangeImpact } from "./workbook/change-impact.js";
export { DEFAULT_WORKBOOK_CALCULATION_LIMITS, WORKBOOK_CALCULATION_VERSION } from "./workbook/calculation.js";
export { DEFAULT_WORKBOOK_ROW_VISIBILITY_LIMITS } from "./workbook/row-visibility.js";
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
export { DEFAULT_WORKBOOK_RULE_LIMITS } from "./workbook/rule-reader.js";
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
export {
  readPresentationGeometry,
  isPresentationCommentPoint,
  matchPresentationPlaceholder,
} from "./document/presentation.js";
export { evaluatePresentationPreset } from "./presentation-geometry.js";
export type { PresentationPathCommand, PresentationPresetGeometry } from "./presentation-geometry.js";
export { collectDocumentAssets, createAssetDescriptor } from "./assets.js";
export type {
  AssetProvider,
  ChangeMapping,
  DeepReadonly,
  DocumentPackage,
  DocumentNode,
  DocumentReadLimits,
  WorkbookReadLimits,
  OpenDocumentOptions,
  TextOffsetMapping,
  TextRangeTransfer,
  DocumentNodeChange,
  WorkbookRangeChange,
  WorkbookStructureMapping,
} from "./runtime.js";
export { createWordDocument } from "./word/create-document.js";
export type { CreateWordDocumentOptions } from "./word/create-document.js";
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
export {
  WordChartKindSchema,
  WordChartTextStyleSchema,
  WordChartAxisSchema,
  WordChartPropertiesSchema,
  WordChartNativeSchema,
  WordChartSchema,
} from "./contracts/word-chart.js";
export type { WordChart } from "./contracts/word-chart.js";
export { WordCommentSchema, WordPersonSchema, WordCommentOperationSchema } from "./contracts/word-comment.js";
export type { WordCommentOperation } from "./contracts/word-comment.js";
export {
  WORD_ROW_GAP_WIDTH_ATTRIBUTES,
  WordRevisionSchema,
  WordMoveRangeSchema,
  WordRevisionOperationSchema,
} from "./contracts/word-revision.js";
export type { WordRevision, WordMoveRange, WordRevisionOperation } from "./contracts/word-revision.js";
export { WordTextStyleSchema } from "./contracts/word-text-style.js";
export type { WordTextStyle } from "./contracts/word-text-style.js";
export { expandWordRevisionGroups } from "./word-revision-groups.js";
export { WordInlineContentSemanticsSchema, WordContentSemanticsSchema } from "./contracts/word-content.js";
export type { WordInlineContentSemantics, WordContentSemantics } from "./contracts/word-content.js";
export { assetDigest, validateAssetFormat } from "./document/assets.js";
export type {
  ActorKind,
  BranchId,
  ItemId,
  VersionVector,
  KernelValue,
  ItemSpan,
  ItemRangeAnchor,
  MovableContainerAnchor,
  CellCoordinateAnchor,
  KernelAnchor,
  KernelMarkKey,
  KernelOpPayload,
  OpEnvelope,
  ActorPresence,
  SyncTransport,
  ChunkStore,
  AssetStreamProvider,
  KernelOutlineEntry,
  DocumentOutline,
  CheckpointId,
  CheckpointSpan,
  CheckpointStamp,
  KernelTextCheckpointV3,
  KernelTreeCheckpointNode,
  KernelLwwRegisterTuple,
  KernelPeritextMarkTuple,
  KernelChunkStateCheckpoint,
  KernelChunkSnapshot,
  KernelTextRun,
  KernelTreeNode,
  KernelMarkProjection,
  SuggestionHunk,
  ChunkProjectionSnapshot,
  KernelApplyResult,
  KernelSyncDelta,
  OpenKernelSummary,
  SemanticDefinitionKind,
  SemanticTarget,
  SemanticSliceQuery,
  SemanticSliceResult,
  ViewportProjectionRequest,
  ViewportProjectionTransfer,
  SuggestionBranchCommand,
  CompactionStats,
  KernelActorOptions,
  KernelOpOptions,
  KernelCompactionOptions,
  DocumentKernel,
  KernelCodecKind,
  KernelEngine,
} from "./kernel/types.js";
export { KERNEL_SNAPSHOT_FORMAT_VERSION } from "./kernel/types.js";
export { createInitialChunkSnapshotBuilder } from "./kernel/initial-snapshot.js";
export { createDocumentKernel, DocumentKernelState } from "./kernel/document-kernel.js";
export { FugueText } from "./kernel/fugue-text.js";
export { KernelPeritext } from "./kernel/peritext.js";
export { KernelMovableTree } from "./kernel/movable-tree.js";
export { KernelLwwMap } from "./kernel/lww-map.js";
export { KernelSuggestionOverlay } from "./kernel/suggestion-overlay.js";
export { utf16RangeToItemAnchor, itemAnchorToUtf16Range } from "./kernel/anchors.js";
export type { KernelTextBlock, ItemAnchorProjection } from "./kernel/anchors.js";
export {
  ChunkIdSchema,
  SuggestionBranchIdSchema,
  ItemIdSchema,
  ItemSpanSchema,
  VersionVectorSchema,
  KernelValueSchema,
  KernelOpPayloadSchema,
  OpEnvelopeSchema,
  KernelChunkSnapshotSchema,
  KernelOutlineEntrySchema,
  ChunkIndexEntrySchema,
  ChunkManifestSchema,
  StyleTokensSchema,
  SuggestionOverlaySchema,
  ItemRangeAnchorSchema,
  ActorPresenceSchema,
} from "./chunk-package/schema.js";
export type { ChunkManifest, ChunkStyleTokens } from "./chunk-package/schema.js";
export {
  validateKernelValue,
  encodeKernelValue,
  decodeKernelValue,
  encodeChunkSnapshot,
  decodeChunkSnapshot,
  encodeOpLogFrame,
  decodeOpLogFrame,
  encodeChunkManifest,
  decodeChunkManifest,
  encodeStyleTokens,
  decodeStyleTokens,
  encodeSuggestionOverlay,
  decodeSuggestionOverlay,
  encodeThemeCss,
  decodeThemeCss,
} from "./chunk-package/codec.js";
export type { ChunkCodecBudgets } from "./chunk-package/codec.js";
export type { AssetObjectUrlAdapter, AssetCacheOptions, CachedAsset } from "./chunk-package/asset-cache.js";
export { AssetCacheManager } from "./chunk-package/asset-cache.js";
export { encodeSyncFrame, decodeSyncFrame, KernelSyncFrameSchema } from "./chunk-package/sync-codec.js";
export type { KernelSyncFrame } from "./chunk-package/sync-codec.js";
export {
  readChunkPackage,
  readIndexedChunk,
  InMemoryChunkStore,
  InMemorySyncRelay,
} from "./chunk-package/memory-store.js";
export { filterSnapshotTail } from "./chunk-package/snapshot-history.js";
export { createKernelEngine } from "./worker/kernel-engine-ts.js";
export type { KernelEngineOptions } from "./worker/kernel-engine-ts.js";
export {
  createKernelClient,
  DEFAULT_KERNEL_WORKER_URL,
  resolveDefaultKernelWorkerUrl,
} from "./worker/kernel-worker-client.js";
export type { KernelClient, KernelClientOptions } from "./worker/kernel-worker-client.js";
export { createKernelWorkerServer } from "./worker/kernel-worker-server.js";
export type { KernelWorkerServer } from "./worker/kernel-worker-server.js";
export { DOFFI_KERNEL_PROTOCOL } from "./worker/protocol.js";
export type {
  KernelMessageEndpoint,
  KernelExecution,
  KernelAbortSignal,
  KernelTransportOptions,
} from "./worker/protocol.js";
export {
  wordCssProperties,
  wordSequenceInstruction,
  projectWordChunk,
  wordChunkHtml,
  wordNodeHtml,
  wordSourceHtml,
  wordNativeText,
  WordTextIndex,
  readWordStyles,
  setWordStyles,
  createWordKernelSession,
  WordKernelSession,
  validateWordClipboardContent,
  wordChunkAssetReferences,
  tocOptions,
  tocInstruction,
  createWordFieldLinesResult,
  createWordTocResult,
  planWordFieldRefresh,
  planWordTocRefresh,
  wordMarkCssEntries,
  wordDecorationRun,
  wordHasDecorationOverride,
  wordCssMarks,
  wordStage3MarkKeys,
  wordNativeMarkProperties,
  wordUnderlineStyles,
  builtinWordStyle,
  countWordText,
  countWordBody,
  projectWordRevisionView,
  walkWordSource,
  walkWordNode,
  checkWordString,
  wordNativeOffset,
  joinWordViews,
  copyWordMetadata,
  applyWordRecords,
  assembleWordAnnotations,
  overlayWordDefinitions,
  wordDefinitionRecord,
  sectionShell,
  nativeReview,
  wordChunkNodeBucket,
  createWordNodeChunkIndex,
  validateWordNodeChunkIndex,
  wordNodeChunk,
  materializeWordNodeChunks,
  portableWordField,
  wordClipboardRunText,
  cleanWordClipboardText,
  wordParagraphContentEnd,
  WORD_V3_SEPARATOR,
  WORD_V3_OBJECT,
  DEFAULT_WORD_BLOCKS_PER_CHUNK,
} from "./word/index.js";
export type {
  WordKernelSessionOptions,
  WordNodeTarget,
  WordFormat,
  WordParagraphProperties,
  WordTextRangeEdit,
  WordDirectoryLine,
  WordTocEntry,
  WordTocOptions,
  WordTocPlan,
  WordTocField,
  WordTocNodeChange,
  WordTabStops,
  WordStyleInput,
  WordNumberingInput,
  WordDocumentOptions,
  WordDrawingChanges,
  WordDrawingMeasurements,
  EquationInput,
  WordEquationValue,
  EditableChart,
  WordControlInput,
  WordControlChanges,
  WordRevisionDisplay,
  WordSourceVisitor,
  WordProjectionOptions,
  WordChunkNodeBucket,
  WordNodeChunkIndex,
  WordCasReference,
  WordSourceElement,
  WordSourceNode,
  WordInlineOrigin,
  WordEmbed,
  WordParagraphItemRange,
  WordChunkDescriptor,
  WordRecord,
  WordSharedData,
  WordStyles,
  WordPackageStore,
  WordAnnotation,
  WordAnnotationView,
  WordInlineRun,
  WordNodeView,
  WordChunkView,
  WordChunkModelOptions,
  WordClipboardImage,
  WordClipboardRun,
  WordClipboardComment,
  WordClipboardParagraph,
  WordClipboardTable,
  WordClipboardContent,
  WordPasteMode,
  WordClipboardPoint,
  WordClipboardRange,
} from "./word/index.js";
export type { ChunkPackageStore } from "./chunk-package/store.js";
export { BoundedSyncHistory, vectorSeq, opEnd } from "./chunk-package/sync-history.js";
export {
  workbookRuleVersion,
  containsValidation,
  encodeWorkbookTile,
  decodeWorkbookTile,
  encodeTileSnapshot,
  decodeTileSnapshot,
  workbookV3SheetMetadata,
  prepareWorkbookTileReplay,
  workbookAxisTransition,
  workbookCommentThreads,
  defaultWorkbookPrint,
  workbookLinkAt,
  workbookObjectLinks,
  workbookLinkTarget,
  workbookV3ShiftIndex,
  checkWorkbookCoordinate,
  checkWorkbookCell,
  TILE_ROWS,
  TILE_COLS,
  TILE_CELLS,
  CellValueType,
  workbookTileId,
  isWorkbookV3ErrorValue,
  createColumnarTile,
  writeTileCell,
  readTileCell,
  tileByteLength,
  tileOffset,
  workbookV3StyleKey,
  StringInternPool,
  StyleTable,
  BitSet,
  excelColumnWidthPixels,
  FenwickTree,
  ColumnarWorkbookStore,
  workbookSemanticDefinition,
  createWorkbookKernelSession,
  readWorkbookV3Styles,
  WorkbookKernelSession,
  InMemoryWorkbookChunkStore,
  resolveDefaultWorkbookWorkerUrl,
  createWorkbookWorkerSession,
  createWorkbookSessionWorkerServer,
  DEFAULT_WORKBOOK_WORKER_URL,
  encodeFilterRows,
  decodeFilterRows,
  validateV3FilterState,
  createV3FilterState,
  createColumnarSortComparison,
  workbookV3IconCount,
  validateWorkbookV3VisualRule,
  WORKBOOK_V3_ICON_SETS,
  workbookStyleGroup,
  normalizeWorkbookProperties,
  workbookRawStyle,
  workbookStyleRecord,
  adjustWorkbookDecimalCode,
  workbookDecorationProperties,
  workbookStyleApply,
  workbookCssDeclarations,
  workbookSeriesUnit,
  workbookFillSeedCount,
  prepareWorkbookV3Fill,
} from "./workbook/columnar/index.js";
export type {
  WorkbookRuleEdit,
  WorkbookFindQuery,
  WorkbookFindOptions,
  WorkbookFindPage,
  WorkbookSortColumn,
  WorkbookStructureCommand,
  WorkbookStructureProposalOptions,
  WorkbookSuggestionAnchor,
  WorkbookV3CommentThread,
  WorkbookV3CommentEdit,
  WorkbookNameEdit,
  WorkbookClearOptions,
  WorkbookGridPaste,
  WorkbookPasteOptions,
  WorkbookPasteTarget,
  WorkbookHyperlinkEdit,
  WorkbookLink,
  WorkbookDrawingEdit,
  WorkbookDrawingChange,
  WorkbookChartEdit,
  WorkbookTableEdit,
  WorkbookCellValue,
  WorkbookCell,
  ColumnarTile,
  WorkbookCellSource,
  WorkbookSheetDescriptor,
  WorkbookAssetReference,
  WorkbookSharedData,
  WorkbookPackageStore,
  WorkbookViewport,
  WorkbookSheetAxisMetrics,
  WorkbookAxisWindow,
  WorkbookAxisPosition,
  WorkbookViewportFrame,
  WorkbookV3Filter,
  WorkbookSheetRange,
  WorkbookV3AxisSize,
  WorkbookV3RichTextCell,
  RangeFormulaUpdate,
  WorkbookKernelSessionOptions,
  WorkbookWorkerClientOptions,
  WorkbookFilterState,
  WorkbookV3FilterRecord,
  WorkbookV3IconSetName,
  WorkbookV3IconReference,
  WorkbookV3VisualThreshold,
  WorkbookV3VisualRuleBase,
  WorkbookV3DataBarParameters,
  WorkbookV3NativeVisualRule,
  WorkbookV3ResolvedVisualRule,
  WorkbookV3VisualRuleReadResponse,
  WorkbookV3VisualRuleReader,
  WorkbookV3StyleGroup,
  WorkbookNamedCellStyleDefinition,
  WorkbookNamedCellStyleName,
  WorkbookV3FormatOptions,
  WorkbookV3FillOptions,
} from "./workbook/columnar/index.js";
export {
  parseSlideTransition,
  projectSlideTransition,
  readSlideTransition,
  PresentationSharedDataSchema,
  validatePresentationSharedData,
  presentationPositionBetween,
  presentationPositionValid,
  readPresentationStyles,
  setPresentationStyles,
  presentationStore,
  projectSlideChunk,
  slideMarkStyle,
  slideMarksStyle,
  slideNodeHtml,
  slideChunkAssetReferences,
  SlideTextIndex,
  PresentationKernelSession,
  createPresentationKernelSession,
  validatePresentationMedia,
  presentationSlideSurface,
  presentationDefinitionVersion,
  presentationDefinitionScope,
  presentationClipboardRuns,
  PRESENTATION_TEXT_START,
  PRESENTATION_TEXT_END,
  presentationValue,
  presentationItem,
} from "./presentation/index.js";
export type {
  PresentationSlideTransition,
  PresentationAppearance,
  PresentationTableCellEdit,
  PresentationChartEdit,
  PresentationListOptions,
  PresentationKernelSessionOptions,
  PresentationNodeTarget,
  PresentationTextFormat,
  PresentationAtomicEdit,
  PresentationAtomicEditOptions,
  PresentationParagraphProperties,
  PresentationTextBoxProperties,
  PresentationDefinitionEdit,
  PresentationBackground,
  PresentationTextRun,
  PresentationPackageStore,
  PresentationCasReference,
  PresentationSourceNode,
  SlideChunkDescriptor,
  PresentationNativeResidual,
  PresentationSharedData,
  PresentationStyles,
  SlideNodeView,
  SlideAnnotation,
  SlideChunkView,
  PresentationV3ObjectInput,
} from "./presentation/index.js";
export { wordImageSize as readChunkImageDimensions } from "./word/image-size.js";
export { DEFAULT_CHART_READ_LIMITS } from "./workbook/chart-source.js";
export type {
  WorkbookChartReadLimits,
  WorkbookChartReadRequest,
  WorkbookChartCell,
  WorkbookChartReferenceData,
  WorkbookChartReferenceSlot,
  WorkbookChartData,
  WorkbookChartReadResponse,
} from "./workbook/chart-source.js";
export { normalizeCss } from "./document/css.js";
export type { CssBudget } from "./document/css.js";
