import { useEffect, useRef, useState } from "react";
import type { WorkbookV3Editor, WorkbookV3FindMatch } from "@doffi/editor";
import type { WorkbookWorkbenchAction } from "./WorkbookRibbon.js";
interface Props { readonly editor: WorkbookV3Editor; readonly run: WorkbookWorkbenchAction; readonly onClose: () => void; readonly onError: (error: unknown) => void }
export function WorkbookFindBar({ editor, run, onClose, onError }: Props) {
  const [query, setQuery] = useState(""), [caseSensitive, setCaseSensitive] = useState(false), [matches, setMatches] = useState<readonly WorkbookV3FindMatch[]>([]), [index, setIndex] = useState(-1), [searching, setSearching] = useState(false), controller = useRef<AbortController | undefined>(undefined);
  useEffect(() => () => controller.current?.abort(), [editor]);
  const go = (at: number, results = matches): void => { const match = results[at]; if (!match) return; setIndex(at); run(async () => { const point = { row: match.row, column: match.column }; editor.select({ from: point, to: point }); await editor.surface.scrollToCell(match.row, match.column); }); };
  const find = async (): Promise<void> => {
    controller.current?.abort(); const current = new AbortController(); controller.current = current; setSearching(true);
    try { const result = await editor.findInActiveSheet(query, { caseSensitive, maxMatches: 2000, signal: current.signal }); if (current.signal.aborted) return; setMatches(result); setIndex(result.length ? 0 : -1); if (result.length) go(0, result); }
    catch (error) { if (!current.signal.aborted) onError(error); }
    finally { if (controller.current === current) setSearching(false); }
  };
  return <aside className="workbook-wb-find" aria-label="工作表查找面板">
    <div className="workbook-wb-find-heading"><strong>查找工作表</strong><button aria-label="关闭查找" onClick={() => { controller.current?.abort(); onClose(); }}>×</button></div>
    <p>仅检索当前工作表已加载的分片，最多显示 2000 项。</p>
    <form onSubmit={event => { event.preventDefault(); void find(); }}><input aria-label="工作表查找" autoFocus placeholder="输入查找内容" value={query} onChange={event => { controller.current?.abort(); setSearching(false); setQuery(event.currentTarget.value); setMatches([]); setIndex(-1); }} /><button disabled={!query || searching} type="submit">{searching ? "正在查找…" : "查找工作表"}</button></form>
    <div className="workbook-wb-find-options"><label><input type="checkbox" checked={caseSensitive} onChange={event => setCaseSensitive(event.currentTarget.checked)} />区分大小写</label><span aria-live="polite">{matches.length ? `${index + 1} / ${matches.length}` : "无匹配"}</span><button aria-label="上一个匹配" disabled={!matches.length} onClick={() => go((index + matches.length - 1) % matches.length)}>↑</button><button aria-label="下一个匹配" disabled={!matches.length} onClick={() => go((index + 1) % matches.length)}>↓</button></div>
    <div className="workbook-wb-find-results">{matches.slice(0, 8).map((match, at) => <button key={match.address} aria-pressed={index === at} onClick={() => go(at)}><b>{match.address}</b><span>{match.text.slice(0, 60)}</span></button>)}</div>
  </aside>;
}
