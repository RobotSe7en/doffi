export { WordLayoutIndex } from "./layout-index.js";
export type { WordBlockMetrics, WordChunkMetrics, WordChunkLayout, WordChunkSlice, WordPageBand } from "./layout-index.js";
export { OffscreenMeasurePool } from "./measure-pool.js";
export type { WordMeasurePriority, WordMeasurePoolOptions, WordPageFragment, WordMeasuredChunk } from "./measure-pool.js";
export { VirtualizedWordCanvas, mountVirtualizedWordCanvas } from "./virtualized-canvas.js";
export type { WordCanvasPin, MountedPageWindow, VirtualizedWordCanvasOptions } from "./virtualized-canvas.js";
export { renderWordPrint } from "./print.js";
export type { WordPrintOptions, WordPrintDocument } from "./print.js";

export { instantiateWordNode, instantiateWordDomData } from "./chunk-dom.js";
export type { WordDomData } from "./chunk-dom.js";
export { tablePageSlice as projectWordTablePageSlice, createWordChunkLayer } from "./page-dom.js";

export { wordNodePage, wordPageLabel, readWordPageBoundary } from "./page-projection.js";
export type { WordPageBoundary } from "./page-projection.js";

export { evaluateWordTableFormula, evaluateWordTableFormulaFromNode, formatWordDatePicture } from "../word-table-formulas.js";
export { formatNumericPicture, applyWordFieldSwitches, parseXeInstruction, formatIndexField, parseTaInstruction, formatToaField, evaluateBibliographyField, tokenizeWordFieldArgs } from "../word-fields-eval.js";
export type { ParsedXeEntry, ParsedTaEntry } from "../word-fields-eval.js";
export { evaluateWordFieldInstruction, composeWordChunkFields, buildWordCitationOrder } from "./field-eval.js";
export type { WordFieldContext } from "./field-eval.js";
export { getWordExactRowHeightInset } from "../word-row-heights.js";

export { previewWordEquation } from "../word-math.js";
export { renderWordChart } from "../word-chart.js";
export { wordNumberingLabels } from "../word-numbering.js";
