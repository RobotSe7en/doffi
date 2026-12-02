import type { ChartAppearance, WorkbookNumberDisplayPart } from "@doffi/core";
import type { DrawingPaintStyle } from "./drawing/appearance.js";

export interface BasicChartRect {
  readonly x: number;
  readonly y: number;
  readonly width: number;
  readonly height: number;
}

export interface ChartTextDecoration {
  readonly node: SVGTextElement;
  readonly line: string;
  readonly style: string;
  readonly color: string;
  readonly size: number;
}

export interface ChartLabelFrame {
  readonly node: SVGTextElement;
  readonly style: DrawingPaintStyle;
}

export interface BasicChartScene {
  readonly svg: SVGSVGElement;
  readonly serial: string;
  readonly width: number;
  readonly height: number;
  readonly plot: BasicChartRect;
  readonly legend?: BasicChartRect;
  readonly legendPosition: ChartAppearance["legend"];
  readonly labels: readonly {
    readonly node: SVGTextElement;
    readonly outsidePie: boolean;
    readonly anchorX: number;
    readonly anchorY: number;
    readonly leader?: Readonly<Record<string, string | number>>;
  }[];
  readonly automaticCategoryLabels: boolean;
  readonly textDecorations?: readonly ChartTextDecoration[];
  readonly labelFrames?: readonly ChartLabelFrame[];
  readonly legendFrame?: DrawingPaintStyle;
  readonly numberTexts: readonly {
    readonly parts: readonly WorkbookNumberDisplayPart[];
    readonly availableWidth: number;
    readonly fields: readonly SVGTSpanElement[];
  }[];
}
