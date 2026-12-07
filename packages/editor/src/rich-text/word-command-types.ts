import type { WordDrawing } from "@doffi/core";
import type { WordTableQuickAction } from "../word-tools-controls.js";
import type { WordRevisionDisplay } from "../word-review-controls.js";
import type { WordTableToolMode } from "../word-draw-table.js";

export type DocumentTextCommand =
  | { readonly type: "toggle"; readonly property: "bold" | "italic" | "underline" }
  | {
      readonly type: "format";
      readonly property:
        | "font-weight"
        | "font-style"
        | "text-decoration"
        | "color"
        | "font-size"
        | "font-family"
        | "background-color"
        | "vertical-align"
        | "letter-spacing"
        | "text-decoration-line";
      readonly value: string;
    }
  | { readonly type: "align"; readonly value: "left" | "center" | "right" | "justify" }
  | {
      readonly type: "word";
      readonly action: "paragraph";
      readonly properties: Readonly<Record<string, string>>;
      readonly outlineLevel?: number | null;
    }
  | {
      readonly type: "word";
      readonly action: "paragraphMark";
      readonly properties: Readonly<Record<string, string>>;
    }
  | { readonly type: "word"; readonly action: "style"; readonly styleId: string }
  | {
      readonly type: "word";
      readonly action: "setOutlineLevel";
      readonly level: number | null;
    }
  | {
      readonly type: "word";
      readonly action: "list";
      readonly kind: "bullet" | "numbering" | "none";
      readonly level?: number;
      readonly preset?: "disc" | "circle" | "square" | "decimal" | "lowerLetter" | "upperRoman";
    }
  | {
      readonly type: "word";
      readonly action: "insertTableGrid";
      readonly rows: number;
      readonly columns: number;
    }
  | {
      readonly type: "word";
      readonly action: "quickShape";
      readonly preset: Extract<WordDrawing, { kind: "shape" }>["preset"];
    }
  | {
      readonly type: "word";
      readonly action: "setPageMargins";
      readonly top: number;
      readonly right: number;
      readonly bottom: number;
      readonly left: number;
    }
  | {
      readonly type: "word";
      readonly action: "setPageOrientation";
      readonly orientation: "portrait" | "landscape";
    }
  | {
      readonly type: "word";
      readonly action: "setPageSize";
      readonly width: number;
      readonly height: number;
    }
  | {
      readonly type: "word";
      readonly action: "setPageColumns";
      readonly count: number;
    }
  | {
      readonly type: "word";
      readonly action: "insertSectionBreak";
      readonly breakType: "nextPage" | "continuous" | "evenPage" | "oddPage";
    }
  | {
      readonly type: "word";
      readonly action: "insertPageNumberAt";
      readonly location: "header" | "footer" | "inline";
    }
  | {
      readonly type: "word";
      readonly action: "setDrawingWrap";
      readonly mode: "inline" | "floating";
      readonly wrap?: "square" | "tight" | "through" | "topAndBottom" | "none";
      readonly behindText?: boolean;
    }
  | {
      readonly type: "word";
      readonly action: "transformDrawing";
      readonly mode: "rotateRight" | "rotateLeft" | "flipH" | "flipV";
    }
  | {
      readonly type: "word";
      readonly action: "setTableCellAlign";
      readonly horizontal: "left" | "center" | "right";
      readonly vertical: "top" | "middle" | "bottom";
    }
  | {
      readonly type: "word";
      readonly action: "setTableCellDirection";
      readonly direction: "lrTb" | "tbRl" | "btLr";
    }
  | {
      readonly type: "word";
      readonly action: "applyTableQuickStyle";
      readonly preset: "grid" | "blueHeader" | "banded" | "academic3Line";
    }
  | {
      readonly type: "word";
      readonly action: "setTableStyleFlag";
      readonly flag: "firstRow" | "lastRow" | "firstCol" | "lastCol" | "noHBand" | "noVBand";
      readonly enabled: boolean;
    }
  | { readonly type: "word"; readonly action: "clearFormat" }
  | {
      readonly type: "word";
      readonly action: "changeCase";
      readonly mode: "sentence" | "lower" | "upper" | "title" | "toggle";
    }
  | { readonly type: "word"; readonly action: "indent"; readonly direction: -1 | 1 }
  | { readonly type: "word"; readonly action: "showMarks"; readonly visible: boolean }
  | {
      readonly type: "word";
      readonly action: "formatPainter";
      readonly mode: "off" | "once" | "sticky";
      readonly properties?: Readonly<Record<string, string>>;
      readonly paragraphProperties?: Readonly<Record<string, string>>;
    }
  | {
      readonly type: "word";
      readonly action: "paintFormat";
      readonly properties: Readonly<Record<string, string>>;
      readonly paragraphProperties?: Readonly<Record<string, string>>;
    }
  | {
      readonly type: "word";
      readonly action: "defineStyle";
      readonly styleId: string;
      readonly properties: Readonly<Record<string, string>>;
    }
  | {
      readonly type: "word";
      readonly action: "tableAction";
      readonly operation: WordTableQuickAction;
    }
  | {
      readonly type: "word";
      readonly action: "tableShading";
      readonly color: string;
    }
  | {
      readonly type: "word";
      readonly action: "tableDiagonalBorder";
      readonly mode: "tl2br" | "tr2bl" | "none";
    }
  | {
      readonly type: "word";
      readonly action: "setTheme";
      readonly themeId: string;
    }
  | {
      readonly type: "word";
      readonly action: "setColorScheme";
      readonly schemeId: string;
    }
  | {
      readonly type: "word";
      readonly action: "setFontScheme";
      readonly schemeId: string;
    }
  | {
      readonly type: "word";
      readonly action: "setStyleSet";
      readonly styleSetId: string;
    }
  | {
      readonly type: "word";
      readonly action: "setPageColor";
      readonly color: string | null;
    }
  | {
      readonly type: "word";
      readonly action: "setHyphenation";
      readonly enabled: boolean;
    }
  | {
      readonly type: "word";
      readonly action: "setLineNumbers";
      readonly mode: "none" | "continuous" | "newPage" | "newSection";
    }
  | {
      readonly type: "word";
      readonly action: "setReviewDisplay";
      readonly mode: WordRevisionDisplay;
    }
  | {
      readonly type: "word";
      readonly action: "chineseLayout";
      readonly mode: "combine" | "vert" | "fit";
    }
  | {
      readonly type: "word";
      readonly action: "headerFooterOptions";
      readonly differentFirstPage?: boolean;
      readonly evenAndOddHeaders?: boolean;
    }
  | {
      readonly type: "word";
      readonly action: "setBibliographyStyle";
      readonly style: "APA" | "MLA" | "GB7714" | "Chicago" | "IEEE";
    }
  | {
      readonly type: "word";
      readonly action: "setTableTool";
      readonly mode: WordTableToolMode;
    }
  | {
      readonly type: "word";
      readonly action: "livePreview";
      readonly properties: Readonly<Record<string, string>> | null;
      readonly scope?: "run" | "paragraph" | "theme";
      readonly themeColors?: Readonly<Record<string, string | undefined>>;
    }
  | {
      readonly type: "word";
      readonly action:
        | "find"
        | "replace"
        | "goTo"
        | "outline"
        | "outlineView"
        | "wordCount"
        | "insertTable"
        | "tableSettings"
        | "tableFormula"
        | "listSettings"
        | "pageSettings"
        | "pageBorders"
        | "toc"
        | "insertTof"
        | "ruby"
        | "enclosedChar"
        | "symbols"
        | "dropCap"
        | "docProperties"
        | "protection"
        | "citations"
        | "insertCitation"
        | "bibliography"
        | "markIndexEntry"
        | "insertIndex"
        | "markToaCitation"
        | "insertToa"
        | "insertField"
        | "coverPage"
        | "removeCoverPage"
        | "quickParts"
        | "templateSettings"
        | "saveDefaultTemplate"
        | "wordArt"
        | "pasteSpecial"
        | "tabSettings"
        | "clearMultiSelection"
        | "editHeader"
        | "editFooter"
        | "mainStory"
        | "sectionBreak"
        | "pageBreak"
        | "insertBlankPage"
        | "insertDateTime"
        | "pageNumber"
        | "insertImage"
        | "insertShape"
        | "insertTextBox"
        | "insertConnector"
        | "drawingSettings"
        | "editDrawingText"
        | "selectionPane"
        | "bringForward"
        | "sendBackward"
        | "groupDrawings"
        | "sort"
        | "textToTable"
        | "tableToText"
        | "insertFootnote"
        | "insertEndnote"
        | "nextFootnote"
        | "showNotes"
        | "referenceSettings"
        | "insertLink"
        | "bookmarks"
        | "crossReference"
        | "caption"
        | "insertEquation"
        | "equationSettings"
        | "insertControl"
        | "controlSettings"
        | "insertChart"
        | "chartSettings"
        | "review"
        | "toggleTrackChanges"
        | "prevRevision"
        | "nextRevision"
        | "acceptRevision"
        | "rejectRevision"
        | "acceptAllRevisions"
        | "rejectAllRevisions"
        | "styleSettings"
        | "fontSettings"
        | "watermark";
    };
