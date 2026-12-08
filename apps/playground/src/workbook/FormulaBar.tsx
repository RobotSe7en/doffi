import { useEffect, useRef, useState } from "react";
import type { WorkbookV3ActiveCellSnapshot, WorkbookV3Editor, WorkbookV3EditorState } from "@doffi/editor";
import type { WorkbookWorkbenchAction } from "./WorkbookRibbon.js";

interface Props { readonly editor: WorkbookV3Editor | undefined; readonly state: WorkbookV3EditorState | undefined; readonly busy: boolean; readonly revision: number; readonly run: WorkbookWorkbenchAction; readonly onStyle: (id: number) => void; readonly onError: (error: unknown) => void; readonly onDraft: (value: string | undefined) => void }
const coordinate = (letters: string, digits: string): { row: number; column: number } => { let column = 0; for (const letter of letters.toUpperCase()) column = column * 26 + letter.charCodeAt(0) - 64; return { row: Number(digits) - 1, column: column - 1 }; };
export function FormulaBar({ editor, state, busy, revision, run, onStyle, onError, onDraft }: Props) {
  const [address, setAddress] = useState("A1"), [raw, setRaw] = useState(""), [cell, setCell] = useState<WorkbookV3ActiveCellSnapshot | undefined>(undefined);
  const formulaFocused = useRef(false), addressFocused = useRef(false), composing = useRef(false), readGeneration = useRef(0);
  const row = state?.selection.to.row, column = state?.selection.to.column, sheetId = state?.activeSheetId;
  useEffect(() => { if (!addressFocused.current) setAddress(state?.address ?? "A1"); }, [state?.address]);
  useEffect(() => {
    const token = ++readGeneration.current;
    if (!editor) { setCell(undefined); setRaw(""); return; }
    void editor.readActiveCell().then(value => { if (token !== readGeneration.current) return; setCell(value); onStyle(value.styleId ?? 0); if (!formulaFocused.current && !composing.current && !editor.floatingEditor) setRaw(value.formula ?? String(value.value ?? "")); }).catch(error => { if (token === readGeneration.current) onError(error); });
    return () => { readGeneration.current++; };
  }, [editor, sheetId, row, column, revision]);
  useEffect(() => { if (state?.editing && state.formulaInput !== undefined && !composing.current) { setRaw(state.formulaInput); onDraft(undefined); } }, [state?.formulaInput, state?.editing, state?.composing]);
  const disabled = busy || !editor || state?.mode !== "edit";
  const commit = (): void => { if (!editor || composing.current || editor.floatingEditor?.isComposing) return; const text = raw; run(async () => { await editor.commitFormulaInput(text); onDraft(undefined); formulaFocused.current = false; editor.surface.element.focus(); }, { commitInput: false }); };
  const cancel = (): void => { if (composing.current) return; editor?.cancelEdit(); onDraft(undefined); setRaw(cell?.formula ?? String(cell?.value ?? "")); formulaFocused.current = false; editor?.surface.element.focus(); };
  const navigate = (): void => {
    if (!editor) return;
    run(async () => {
      const match = /^\$?([A-Z]{1,3})\$?([1-9]\d*)(?::\$?([A-Z]{1,3})\$?([1-9]\d*))?$/i.exec(address.trim());
      if (!match) throw new Error("请输入 A1 或 A1:B3 形式的地址。");
      const from = coordinate(match[1]!, match[2]!), to = match[3] ? coordinate(match[3], match[4]!) : from;
      editor.select({ from, to }); await editor.surface.scrollToCell(to.row, to.column); await editor.clipboardReady(); addressFocused.current = false; setAddress(editor.getState().address); editor.surface.element.focus();
    });
  };
  return <div className="workbook-wb-formula-bar" aria-label="工作表公式编辑">
    <input className="workbook-wb-name" aria-label="名称框" value={address} disabled={busy || !editor} onFocus={() => { addressFocused.current = true; }} onBlur={() => { addressFocused.current = false; setAddress(state?.address ?? "A1"); }} onChange={event => setAddress(event.currentTarget.value)} onKeyDown={event => { if (event.key === "Enter") { event.preventDefault(); navigate(); } else if (event.key === "Escape") { setAddress(state?.address ?? "A1"); event.currentTarget.blur(); } }} />
    <span className="workbook-wb-fx" aria-hidden="true">ƒx</span>
    <button aria-label="取消公式" title="取消公式" disabled={disabled} onMouseDown={event => event.preventDefault()} onClick={cancel}>×</button><button aria-label="确认公式" title="确认公式" disabled={disabled} onMouseDown={event => event.preventDefault()} onClick={commit}>✓</button>
    <input className="workbook-wb-formula" aria-label="公式栏" value={raw} disabled={disabled} spellCheck={false} autoComplete="off" onFocus={() => { formulaFocused.current = true; }} onBlur={event => { formulaFocused.current = false; const target = event.relatedTarget as HTMLElement | null; if (target?.closest("[data-workbook-v3-editor]") && !target.hasAttribute("data-workbook-floating-editor") && raw !== (cell?.formula ?? String(cell?.value ?? ""))) commit(); }} onCompositionStart={() => { composing.current = true; }} onCompositionEnd={event => { composing.current = false; const value = event.currentTarget.value; setRaw(value); onDraft(value); if (!editor?.floatingEditor?.isComposing) editor?.floatingEditor?.setValue(value); }} onChange={event => { const value = event.currentTarget.value; setRaw(value); onDraft(value); if (!composing.current && !editor?.floatingEditor?.isComposing) editor?.floatingEditor?.setValue(value); }} onKeyDown={event => { if (event.nativeEvent.isComposing || composing.current) return; if (event.key === "Enter") { event.preventDefault(); commit(); } else if (event.key === "Escape") { event.preventDefault(); cancel(); } }} />
  </div>;
}
