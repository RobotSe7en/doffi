export const WORD_CLIPBOARD_BYTES: number = 64 * 1024 * 1024;
export const WORD_CLIPBOARD_FORMAT_ATTRIBUTE: string = "data-doffi-word-clipboard";
export const WORD_CLIPBOARD_NODE_ATTRIBUTE: string = "data-doffi-clipboard-node";

export interface WordClipboardResource {
  path: string;
  mimeType: string;
  data: string;
}
