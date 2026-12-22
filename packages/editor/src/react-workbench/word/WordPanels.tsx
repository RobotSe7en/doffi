import { WordNavigationTabs, WordPageList } from "./WordNavigation.js";
import {expandWordV3FindSpecials} from "../../editors/word/find-pattern.js";
import { OfficeRibbonCatalog } from "../OfficeRibbonCatalog.js";
import { useEffect, useRef, useState } from "react";
import type { ReactElement } from "react";
import type { WordNodeView } from "@doffi/core";
import { wordStatistics, type WordStatistics } from "../../editors/word/statistics.js";
import type { WordV3FindResult } from "../../editors/word/find.js";
import { OfficeMenu } from "../OfficeMenu.js";
import { OfficeIcon } from "../icons.js";
import { wordParityCatalogControl } from "./WordParity.js";
import type { WordWorkbenchRuntime } from "./WordWorkbench.js";
export function firstWordWorkbenchParagraph(
  node: WordNodeView,
): WordNodeView | undefined {
  if (
    node.text !== undefined &&
    !Object.prototype.hasOwnProperty.call(
      node.attributes,
      "data-word-native-object",
    )
  )
    return node;
  for (const child of node.children) {
    const found = firstWordWorkbenchParagraph(child);
    if (found) return found;
  }
  return undefined;
}
export interface WordPanelsProps {
  readonly runtime: WordWorkbenchRuntime;
  readonly surface: "insert" | "panels";
}
export function WordPanels(props: WordPanelsProps): ReactElement {
  return props.surface === "insert" ? (
    <InsertPanel runtime={props.runtime} />
  ) : (
    <SupportingPanels runtime={props.runtime} />
  );
}
function WordTableMenu({
  runtime: r,
}: {
  readonly runtime: WordWorkbenchRuntime;
}): ReactElement {
  const [open, setOpen] = useState(false),
    [dimensions, setDimensions] = useState<[number, number] | null>(null),
    anchor = useRef<HTMLButtonElement | null>(null),
    enabled =
      r.commands().find((c) => c.id === "table-dialog")?.enabled ?? false;
  return (
    <span>
      <button
        ref={anchor}
        type="button"
        className="ribbon-tool large"
        aria-label="表格"
        title="表格"
        data-command-id="table-dialog"
        disabled={!enabled}
        onMouseDown={(event) => event.preventDefault()}
        onClick={() => setOpen(!open)}
      >
        <OfficeIcon name="table" size={32} />
        <span>表格</span>
      </button>
      {open && (
        <OfficeMenu
          open
          anchorRef={anchor}
          onClose={() => setOpen(false)}
          label="插入表格菜单"
          items={[
            {
              id: "table-dialog",
              label: "插入表格…",
              enabled,
              run: () => r.executeCommand("table-dialog"),
            },
            {id:"text-to-table",label:"将文字转换成表格…",enabled,run:()=>r.executeCommand("text-to-table")},
          ]}
        >
          <div className="wb-word-grid-caption">
            {dimensions
              ? `${dimensions[0]} × ${dimensions[1]} 表格`
              : "选择表格行列"}
          </div>
          <div
            className="wb-word-table-grid"
            role="group"
            aria-label="快速插入表格"
          >
            {Array.from({ length: 64 }, (_, index) => {
              const rows = Math.floor(index / 8) + 1,
                columns = (index % 8) + 1;
              return (
                <button
                  key={index}
                  type="button"
                  role="menuitem"
                  aria-label={`${rows} 行 ${columns} 列`}
                  data-table-rows={rows}
                  data-table-columns={columns}
                  data-highlighted={
                    !!dimensions &&
                    rows <= dimensions[0] &&
                    columns <= dimensions[1]
                  }
                  onPointerEnter={() => setDimensions([rows, columns])}
                  onFocus={() => setDimensions([rows, columns])}
                  onClick={() => {
                    setOpen(false);
                    void r
                      .run(() => r.insertTable(rows, columns))
                      .catch((error) => r.report(error));
                  }}
                />
              );
            })}
          </div>
        </OfficeMenu>
      )}
    </span>
  );
}
function InsertPanel({
  runtime,
}: {
  readonly runtime: WordWorkbenchRuntime;
}): ReactElement {
  return (
    <OfficeRibbonCatalog
      kind="document"
      tab="插入"
      target={runtime}
      onError={(error) => runtime.report(error)}
      renderCommand={(id,label,icon,large) =>
        id === "wordTableMenu" ? <WordTableMenu runtime={runtime} /> : wordParityCatalogControl(runtime,id,label,icon,large)
      }
    />
  );
}
function StatisticsPanel({ runtime: r }: { readonly runtime: WordWorkbenchRuntime }): ReactElement {
  const [stats, setStats] = useState<WordStatistics>();
  useEffect(() => {
    let request: AbortController;
    const refresh = (): void => {
      request?.abort();
      request = new AbortController();
      const { signal } = request;
      void wordStatistics(r.editor.session, signal, "desktop").then(result => {
        if (!signal.aborted) setStats(result);
      }).catch(error => { if (!signal.aborted) r.report(error); });
    };
    const unsubscribe = r.editor.session.subscribe(refresh);
    refresh();
    return () => { request.abort(); unsubscribe(); };
  }, [r]);
  return (
    <section className="wb-word-find" aria-label="字数统计">
      <div className="wb-word-panel-heading">
        <h2>字数统计</h2>
        <button type="button" aria-label="关闭字数统计" onClick={() => {
          r.statisticsVisible = false; r.refresh();
          r.editor.canvas.stage.focus({ preventScroll: true });
        }}>×</button>
      </div>
      <div role="status">{stats ? <>
        <p>字数 {stats.words}</p>
        <p>字符数（计空格） {stats.characters}</p>
        <p>字符数（不计空格） {stats.charactersWithoutSpaces}</p>
        <p>段落 {stats.paragraphs}</p>
      </> : "正在统计…"}</div>
    </section>
  );
}

function SupportingPanels({
  runtime: r,
}: {
  readonly runtime: WordWorkbenchRuntime;
}): ReactElement {
  const [query, setQuery] = useState(""),
    [replacement, setReplacement] = useState(""),
    [full, setFull] = useState(true),
    [sensitive, setSensitive] = useState(false),
    [wholeWord, setWholeWord] = useState(false),
    [wildcards, setWildcards] = useState(false),
    [specialChars, setSpecialChars] = useState(false),
    [goTo, setGoTo] = useState(false),
    [targetKind,setTargetKind] = useState("page"),
    [destination,setDestination] = useState("1"),
    [working, setWorking] = useState(false),
    [result, setResult] = useState<WordV3FindResult | null>(null),
    [active, setActive] = useState(0),
    [message, setMessage] = useState("输入文字后开始查找"),
    input = useRef<HTMLInputElement | null>(null),
    controller = useRef<AbortController | null>(null),
    generation = useRef(0),
    alive = useRef(true);
  const clear = (): void => {
    generation.current++;
    controller.current?.abort();
    controller.current = null;
    setWorking(false);
    setResult(null);
    setActive(0);
    setMessage("输入文字后开始查找");
  };
  useEffect(() => {
    alive.current = true;
    return () => {
      alive.current = false;
      generation.current++;
      controller.current?.abort();
    };
  }, []);
  useEffect(() => {
    if (r.findVisible) {
      setGoTo(false);
      input.current?.focus();
      input.current?.select();
    }
  }, [r.findVisible, r.replacing]);
  const search = async (backwards = false): Promise<void> => {
    if (!query || working) return;
    const at = ++generation.current,
      c = new AbortController();
    controller.current?.abort();
    controller.current = c;
    setWorking(true);
    setMessage("正在查找…");
    try {
      await r.run(
        async () => {
          const found = await r.editor.find(query, {
            maxMatches: 2000,
            caseSensitive: sensitive, wholeWord, wildcards, specialChars,
            loadColdChunks: full,
            signal: c.signal,
          });
          if (!alive.current || at !== generation.current) return;
          setResult(found);
          const index = backwards ? Math.max(0, found.matches.length - 1) : 0;
          setActive(index);
          if (found.matches[index]) await r.editor.scrollToMatch(found.matches[index]);
          setMessage(
            found.matches.length
              ? `${index + 1} / ${found.matches.length} 项${found.truncated ? "（达到上限）" : ""}`
              : `未找到匹配内容${found.skippedIncompleteParagraphs ? `（跳过 ${found.skippedIncompleteParagraphs} 个未完整加载的续段）` : ""}`,
          );
        },
        false,
        false,
      );
    } catch (error) {
      if (!c.signal.aborted && at === generation.current) r.report(error);
    } finally {
      if (alive.current && at === generation.current) setWorking(false);
    }
  };
  const navigate = async (delta: number): Promise<void> => {
    if (!result?.matches.length || working) return;
    const next =
      (active + delta + result.matches.length) % result.matches.length;
    try {
      await r.run(
        async () => {
          await r.editor.scrollToMatch(result.matches[next]!);
          setActive(next);
          setMessage(`${next + 1} / ${result.matches.length} 项`);
        },
        false,
        false,
      );
    } catch (error) {
      r.report(error);
    }
  };
  const replace = async (all: boolean): Promise<void> => {
    if (working || !r.editor.editable || !query) return;
    const match = result?.matches[active], value = specialChars ? expandWordV3FindSpecials(replacement) : replacement;
    if (!all && !match) return;
    const at = ++generation.current,
      c = new AbortController();
    controller.current?.abort();
    controller.current = c;
    setWorking(true);
    try {
      await r.run(
        async () => {
          const count = all
            ? await r.editor.replaceAll(query, value, {
                maxMatches: 2000,
                caseSensitive: sensitive, wholeWord, wildcards, specialChars,
                loadColdChunks: full,
                signal: c.signal,
              })
            : (await r.editor.replaceMatch(match!, value), 1);
          if (!alive.current || at !== generation.current) return;
          setResult(null);
          setActive(0);
          setMessage(`已替换 ${count} 项，可撤销此操作`);
        },
        true,
        false,
      );
    } catch (error) {
      if (!c.signal.aborted && at === generation.current) r.report(error);
    } finally {
      if (alive.current && at === generation.current) setWorking(false);
    }
  };
  const disabled =
    !r.loaded ||
    !!r.config.busy ||
    r.state.composing ||
    r.registry.queue.pending > 0 ||
    working;
  return (
    <>
      {r.statisticsVisible && <StatisticsPanel runtime={r} />}
      <aside
        className="wb-word-outline"
        data-doffi-word-outline=""
        aria-label="文档大纲"
        hidden={!r.outlineVisible}
      >
        <div className="wb-word-panel-heading">
          <h2>文档大纲</h2>
          <button
            type="button"
            aria-label="收起大纲"
            onClick={() => r.toggleOutline()}
          >
            ‹
          </button>
        </div>
        {r.outlineVisible && <WordNavigationTabs runtime={r}/>}
        {r.outlineVisible && (r.navigationTab==="页面" ? <WordPageList runtime={r}/> : <nav aria-label="标题导航">
          <ol>
            {r.state.outline.length
              ? r.state.outline.map((item) => (
                  <li key={item.chunkId + item.nodeId}>
                    <button
                      type="button"
                      title={item.title}
                      style={{
                        paddingLeft:
                          (Math.max(1, Math.min(6, item.level)) - 1) * 12 + 5,
                      }}
                      onClick={() =>
                        void r
                          .run(
                            () =>
                              r.editor.canvas.jumpToNode(
                                item.nodeId,
                                item.chunkId,
                              ),
                            false,
                            false,
                          )
                          .catch((error) => r.report(error))
                      }
                    >
                      {item.title || "未命名标题"}
                      {!item.loaded && <small>按需打开</small>}
                    </button>
                  </li>
                ))
              : "应用标题样式后，这里会显示文档大纲。"}
          </ol>
        </nav>)}
      </aside>
      <section
        className="wb-word-find"
        data-doffi-word-find=""
        aria-label="Word 查找替换"
        hidden={!r.findVisible}
      >
        <div className="wb-word-panel-heading">
          <h2>查找与替换</h2>
          <button
            type="button"
            aria-label="关闭查找"
            onClick={() => {
              clear();
              r.findVisible = false;
              r.refresh();
              r.editor.canvas.stage.focus({ preventScroll: true });
              r.editor.input.restore();
            }}
          >
            ×
          </button>
        </div>
        {r.findVisible && <WordNavigationTabs runtime={r}/>}
        <div role="tablist" aria-label="查找与定位" className="wb-word-find-row">
          <button role="tab" aria-selected={!goTo&&!r.replacing} type="button" onClick={()=>{setGoTo(false);r.replacing=false;r.refresh();}}>查找</button>
          {r.editor.editable&&<button role="tab" aria-selected={!goTo&&r.replacing} type="button" onClick={()=>{setGoTo(false);r.replacing=true;r.refresh();}}>替换</button>}
          <button role="tab" aria-selected={goTo} type="button" onClick={()=>{clear();setGoTo(true);}}>定位</button>
        </div>
        {goTo?<form onSubmit={event=>{
          event.preventDefault();
          void r.run(async()=>{
            const n=Number(destination);
            if(targetKind==="bookmark"){
              const targets=r.editor.session.getStyles().word.bookmarkTargets;
              const target=targets&&Object.hasOwn(targets,destination)?targets[destination]:undefined;
              if(!target)throw new Error("未找到该书签。");
              await r.editor.canvas.jumpToNode(target.blockNodeId,target.chunkId);
            } else if(targetKind==="heading"){
              const heading=r.editor.session.readOutline()[n-1];if(!heading)throw new Error("标题序号超出范围。");
              await r.editor.canvas.jumpToNode(heading.nodeId,heading.chunkId);
            } else {
              if(!Number.isInteger(n)||n<1||n>r.state.pageCount)throw new Error("页码超出文档范围。");
              await r.editor.canvas.jumpToPage(n-1);
            }
          },false,false).catch(error=>r.report(error));
        }}>
          <div className="wb-word-find-row">
            <select aria-label="定位目标" value={targetKind} onChange={event=>{setTargetKind(event.currentTarget.value);setDestination(event.currentTarget.value==="bookmark"?"":"1");}}>
              <option value="page">页码</option><option value="heading">标题序号</option><option value="bookmark">书签名</option>
            </select>
            <input aria-label="定位内容" value={destination} type={targetKind==="bookmark"?"text":"number"} min={1} onChange={event=>setDestination(event.currentTarget.value)} />
            <button type="submit" disabled={disabled||!destination}>转到</button>
          </div>
        </form>:<form
          onSubmit={(event) => {
            event.preventDefault();
            void search();
          }}
        >
          <div className="wb-word-find-row">
            <input
              ref={input}
              type="text"
              aria-label="Word 查找内容"
              placeholder="查找内容"
              value={query}
              onChange={(event) => {
                clear();
                setQuery(event.currentTarget.value);
              }}
            />
            <button type="submit" disabled={disabled || !query}>
              查找
            </button>
          </div>
          <div className="wb-word-find-row">
            <label>
              <input
                type="checkbox"
                checked={full}
                onChange={(event) => {
                  clear();
                  setFull(event.currentTarget.checked);
                }}
              />
              全文检索
            </label>
            <label>
              <input
                type="checkbox"
                checked={sensitive}
                onChange={(event) => {
                  clear();
                  setSensitive(event.currentTarget.checked);
                }}
              />
              区分大小写
            </label>
            <button
              type="button"
              aria-expanded={r.replacing}
              onClick={() => {
                r.replacing = !r.replacing;
                r.refresh();
              }}
            >
              {r.replacing ? "收起替换" : "展开替换"}
            </button>
          </div>
          <div className="wb-word-find-row">
            <label><input type="checkbox" checked={wholeWord} onChange={e=>{clear();setWholeWord(e.currentTarget.checked);}}/>全字匹配</label>
            <label><input type="checkbox" checked={wildcards} onChange={e=>{clear();setWildcards(e.currentTarget.checked);}}/>使用通配符</label>
            <label><input type="checkbox" checked={specialChars} onChange={e=>{clear();setSpecialChars(e.currentTarget.checked);}}/>识别特殊字符</label>
          </div>
          <div className="wb-word-find-row">
            <select aria-label="特殊字符" value="" onChange={e=>{
              const code=e.currentTarget.value,at=input.current?.selectionStart??query.length,end=input.current?.selectionEnd??at;
              if(!code)return;
              clear();setSpecialChars(true);setQuery(query.slice(0,at)+code+query.slice(end));
              requestAnimationFrame(()=>{input.current?.focus();input.current?.setSelectionRange(at+code.length,at+code.length);});
            }}>
              <option value="">插入特殊字符</option><option value="^t">制表符</option><option value="^l">手动换行符</option>
              <option value="^s">不间断空格</option><option value="^^">脱字符</option>
            </select>
          </div>
          <p className="wb-word-muted">每次最多查找或替换 2000 项。{full?"全文检索会按需读取未打开的内容。":"仅查找已加载的内容。"}</p>
          <div className="wb-word-find-row" hidden={!r.replacing}>
            <input
              type="text"
              aria-label="Word 替换内容"
              placeholder="替换为"
              value={replacement}
              onChange={(event) => setReplacement(event.currentTarget.value)}
            />
            <button
              type="button"
              disabled={
                disabled || !r.editor.editable || !result?.matches.length
              }
              onClick={() => void replace(false)}
            >
              替换当前
            </button>
            <button
              type="button"
              disabled={disabled || !r.editor.editable || !query}
              onClick={() => void replace(true)}
            >
              全部替换
            </button>
          </div>
          <div className="wb-word-find-row">
            <span role="status">{message}</span>
            <button
              type="button"
              aria-label="上一个匹配"
              disabled={disabled || !query}
              onClick={() => void (result ? navigate(-1) : search(true))}
            >
              ↑
            </button>
            <button
              type="button"
              aria-label="下一个匹配"
              disabled={disabled || !query}
              onClick={() => void (result ? navigate(1) : search())}
            >
              ↓
            </button>
            <button
              type="button"
              hidden={!working}
              onClick={() => {
                clear();
                setMessage("已停止查找");
              }}
            >
              停止查找
            </button>
          </div>
          {!!result?.matches.length && <ol aria-label="查找结果">
            {result.matches.slice(Math.max(0,active-10),active+11).map((match,local)=>{
              const index = Math.max(0,active-10)+local;
              return <li key={index}><button type="button" disabled={disabled}
                aria-current={index===active ? "true" : undefined}
                onClick={()=>void navigate(index-active)}>{index+1} · {match.text.slice(0,100)}</button></li>;
            })}
          </ol>}
        </form>}
      </section>
    </>
  );
}
