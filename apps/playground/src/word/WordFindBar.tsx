import { useEffect, useRef, useState } from "react";
import type { WordV3Editor, WordV3FindResult } from "@doffi/editor";

export function WordFindBar({ editor, replacing, onReplacing, onClose, onError }: {
  readonly editor: WordV3Editor;
  readonly replacing: boolean;
  readonly onReplacing: (value: boolean) => void;
  readonly onClose: () => void;
  readonly onError: (error: unknown) => void;
}) {
  const queryInput = useRef<HTMLInputElement>(null), pending = useRef<AbortController | undefined>(undefined), generation = useRef(0);
  const [query, setQuery] = useState(""), [replacement, setReplacement] = useState(""), [full, setFull] = useState(false), [caseSensitive, setCaseSensitive] = useState(false);
  const [result, setResult] = useState<WordV3FindResult | undefined>(undefined), [active, setActive] = useState(0), [working, setWorking] = useState(false), [message, setMessage] = useState("");
  useEffect(() => { queryInput.current?.focus(); return () => { generation.current++; pending.current?.abort(); }; }, [editor]);
  function clear(): void { generation.current++; pending.current?.abort(); setWorking(false); setResult(undefined); setMessage(""); setActive(0); }
  async function search(): Promise<void> {
    pending.current?.abort(); const controller = new AbortController(), token = ++generation.current; pending.current = controller; setWorking(true); setMessage("");
    try {
      const next = await editor.find(query, { loadColdChunks: full, caseSensitive, maxMatches: 2000, signal: controller.signal });
      if (token !== generation.current) return;
      setResult(next); setActive(0); setMessage(next.matches.length ? "" : "未找到匹配内容");
      if (next.matches[0]) await editor.scrollToMatch(next.matches[0]);
    } catch (error) { if (!controller.signal.aborted && token === generation.current) onError(error); }
    finally { if (token === generation.current) setWorking(false); }
  }
  async function navigate(delta: number): Promise<void> {
    if (!result?.matches.length) return; const next = (active + delta + result.matches.length) % result.matches.length;
    try { await editor.scrollToMatch(result.matches[next]!); setActive(next); } catch (error) { onError(error); }
  }
  async function replace(all: boolean): Promise<void> {
    const controller = new AbortController(), token = ++generation.current; pending.current?.abort(); pending.current = controller; setWorking(true);
    try {
      const match = result?.matches[active];
      if (!all && !match) return;
      const count = all ? await editor.replaceAll(query, replacement, { loadColdChunks: full, caseSensitive, maxMatches: 2000, signal: controller.signal }) : (await editor.replaceMatch(match!, replacement), 1);
      if (token === generation.current) { setResult(undefined); setActive(0); setMessage(`已替换 ${count} 项，可撤销此操作`); }
    } catch (error) { if (!controller.signal.aborted && token === generation.current) onError(error); }
    finally { if (token === generation.current) setWorking(false); }
  }
  return <section className="word-wb-find" aria-label="Word 查找替换">
    <div className="word-wb-panel-title"><h2>查找与替换</h2><button type="button" aria-label="关闭查找" onClick={onClose}>×</button></div>
    <form onSubmit={event => { event.preventDefault(); void search(); }}>
      <div className="word-wb-find-row"><input ref={queryInput} aria-label="Word 查找内容" placeholder="查找内容" value={query} onChange={event => { clear(); setQuery(event.currentTarget.value); }} /><button type="submit" disabled={!query || working}>查找</button></div>
      <div className="word-wb-find-options"><label><input type="checkbox" checked={full} onChange={event => { clear(); setFull(event.currentTarget.checked); }} />全文检索</label><label><input type="checkbox" checked={caseSensitive} onChange={event => { clear(); setCaseSensitive(event.currentTarget.checked); }} />区分大小写</label><button type="button" aria-expanded={replacing} onClick={() => onReplacing(!replacing)}>{replacing ? "收起替换" : "展开替换"}</button></div>
      <p className="word-wb-muted">默认检索已加载分片；每次最多匹配或替换 2000 项。{result?.skippedIncompleteParagraphs ? ` 已跳过 ${result.skippedIncompleteParagraphs} 个未完整加载的续段。` : ""}</p>
      {replacing && <div className="word-wb-find-row"><input aria-label="Word 替换内容" placeholder="替换为" value={replacement} onChange={event => setReplacement(event.currentTarget.value)} /><button type="button" disabled={working || !editor.editable || !result?.matches.length} onClick={() => void replace(false)}>替换当前</button><button type="button" disabled={working || !editor.editable || !query} onClick={() => void replace(true)}>全部替换</button></div>}
      <div className="word-wb-find-footer"><span role="status">{working ? "正在查找…" : message || (result ? `${result.matches.length ? active + 1 : 0} / ${result.matches.length} 项${result.truncated ? "（达到上限）" : ""}` : "输入文字后开始查找")}</span>{working ? <button type="button" onClick={() => { clear(); setMessage("已停止查找"); }}>停止查找</button> : <><button type="button" aria-label="上一个匹配" disabled={!result?.matches.length} onClick={() => void navigate(-1)}>↑</button><button type="button" aria-label="下一个匹配" disabled={!result?.matches.length} onClick={() => void navigate(1)}>↓</button></>}</div>
    </form>
  </section>;
}
