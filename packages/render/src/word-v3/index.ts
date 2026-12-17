export { WordLayoutIndex } from "./layout-index.js";
export type { WordBlockMetrics, WordChunkMetrics, WordChunkLayout, WordChunkSlice, WordPageBand } from "./layout-index.js";
export { OffscreenMeasurePool } from "./measure-pool.js";
export type { WordMeasurePriority, WordMeasurePoolOptions, WordPageFragment, WordMeasuredChunk } from "./measure-pool.js";
export { VirtualizedWordCanvas, mountVirtualizedWordCanvas } from "./virtualized-canvas.js";
export type { WordCanvasPin, MountedPageWindow, VirtualizedWordCanvasOptions } from "./virtualized-canvas.js";
export { renderWordV3Print } from "./print-v3.js";
export type { WordV3PrintOptions, WordV3PrintDocument } from "./print-v3.js";

export { instantiateWordNode, instantiateWordDomData } from "./chunk-dom.js";
export type { WordDomData } from "./chunk-dom.js";
export { tablePageSlice as projectWordTablePageSlice, createWordV3ChunkLayer } from "./page-dom.js";

export { wordV3NodePage, wordV3PageLabel, readWordV3PageBoundary } from "./page-projection.js";
export type { WordV3PageBoundary } from "./page-projection.js";

export { evaluateWordTableFormula, evaluateWordTableFormulaFromNode, formatWordDatePicture } from "../word-table-formulas.js";
export { formatNumericPicture, applyWordFieldSwitches, parseXeInstruction, formatIndexField, parseTaInstruction, formatToaField, evaluateBibliographyField, tokenizeWordFieldArgs } from "../word-fields-eval.js";
export type { ParsedXeEntry, ParsedTaEntry } from "../word-fields-eval.js";
export { evaluateWordV3FieldInstruction, composeWordV3ChunkFields, buildWordV3CitationOrder } from "./field-eval.js";
export type { WordV3FieldContext } from "./field-eval.js";
export { getWordExactRowHeightInset } from "../word-row-heights.js";

export { previewWordEquation } from "../word-math.js";
export { renderWordChart } from "../word-chart.js";
export { wordNumberingLabels } from "../word-numbering.js";
