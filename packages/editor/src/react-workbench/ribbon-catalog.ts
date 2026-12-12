import type { RibbonCatalogSection } from "./ribbon-structure.js";
import type { WorkbenchKind } from "./contracts.js";
export type { RibbonCatalogItem, RibbonCatalogColumn, RibbonCatalogSection } from "./ribbon-structure.js";
import { word } from "./word/ribbon-catalog.js";
import { ppt } from "./presentation/ribbon-catalog.js";
import { excel } from "./workbook/ribbon-catalog.js";

export const ribbonCatalog: Readonly<
  Record<
    WorkbenchKind,
    Readonly<Record<string, readonly RibbonCatalogSection[]>>
  >
> = {
  document: word,
  presentation: ppt,
  workbook: excel,
} as const;
