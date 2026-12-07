import type { PresentationKernelSession, WorkbookKernelSession } from "@doffi/core";
import type { WordV3Editor, WordV3EditorOptions } from "../word-v3/index.js";
import type { WorkbookV3Editor, WorkbookV3EditorOptions } from "../workbook-v3/index.js";
import type { PresentationV3Editor, PresentationV3EditorOptions } from "../presentation-v3/index.js";

/** React owns the container; the v3 editor owns its mounted view. */
export type WordEditorProps = WordV3EditorOptions & {
  readonly className?: string;
  readonly onEditorChange?: (editor: WordV3Editor | undefined) => void;
};
export type WorkbookEditorProps = WorkbookV3EditorOptions & {
  readonly session: WorkbookKernelSession;
  readonly className?: string;
  readonly onEditorChange?: (editor: WorkbookV3Editor | undefined) => void;
};
export type PresentationEditorProps = PresentationV3EditorOptions & {
  readonly session: PresentationKernelSession;
  readonly className?: string;
  readonly onEditorChange?: (editor: PresentationV3Editor | undefined) => void;
};
