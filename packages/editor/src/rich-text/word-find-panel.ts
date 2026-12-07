import {
  findWordText,
  getWordOutline,
  getWordTextStatistics,
  wordTextReplacementOperations,
} from "@doffi/core";
import type { DocumentEditingSession } from "@doffi/core";
import type { DocumentRenderReport } from "@doffi/render";
import { createWordDockedPane, replaceSameSideDock } from "../word-pane-chrome.js";
import { commitWordOperations } from "../word-dialog-kit.js";
import { scrollToWordPage } from "../viewport-zoom.js";
import type { WordRevisionDisplay } from "../word-review-controls.js";
import { bookmark, caretAt } from "./dom.js";
import type { SelectionBookmark } from "./dom.js";
import type { SourceProjection } from "./projection.js";

export type WordPanelAction = "find" | "replace" | "goTo" | "outline" | "wordCount";

export const MAX_WORD_FIND_RENDER_ITEMS = 200;
export const WORD_FIND_DEBOUNCE_MS = 150;

export interface WordFindPanelHost {
  readonly document: Document;
  readonly shadow: ShadowRoot | HTMLElement;
  readonly stage: HTMLElement;
  readonly before?: HTMLElement;
  readonly session: DocumentEditingSession;
  getPreviewElement(): HTMLIFrameElement;
  getRoot(): HTMLElement | undefined;
  getFrame(): Document | undefined;
  getProjection(): SourceProjection;
  getRevisionDisplay(): WordRevisionDisplay;
  getZoom(): number;
  getLayout(): DocumentRenderReport;
  setSavedSelection(selection: SelectionBookmark | undefined): void;
  notifyFormat(): void;
  ensureBodyEditable(): void;
  openOutlineView(): void;
  onError(reason: unknown): void;
}

export interface WordFindPanelController {
  open(action: WordPanelAction): void;
  close(): void;
  dispose(): void;
}

export function createWordFindPanel(host: WordFindPanelHost): WordFindPanelController {
  const { document, shadow, stage, session } = host;
  let currentPanel: HTMLElement | undefined;
  let panelController: AbortController | undefined;
  let searchTimer: number | undefined;

  const clearSearchTimer = (): void => {
    if (searchTimer !== undefined) {
      (document.defaultView ?? globalThis).clearTimeout(searchTimer);
      searchTimer = undefined;
    }
  };

  const close = (): void => {
    clearSearchTimer();
    panelController?.abort();
    panelController = undefined;
    currentPanel?.remove();
    currentPanel = undefined;
  };

  const focusNode = (nodeId: string, from?: number, to?: number, endNodeId = nodeId): void => {
    const root = host.getRoot();
    const frame = host.getFrame();
    const projection = host.getProjection();
    const node = root?.querySelector<HTMLElement>('[data-node-id="' + CSS.escape(nodeId) + '"]');
    if (!node || !root || !frame) return;
    root.focus();
    node.scrollIntoView({ block: "center" });
    const range = frame.createRange();
    if (from === undefined) range.selectNodeContents(node);
    else {
      range.setStart(...caretAt(node, from, projection.ignored, "forward"));
      range.setEnd(
        ...caretAt(
          root.querySelector<HTMLElement>('[data-node-id="' + CSS.escape(endNodeId) + '"]') ?? node,
          to ?? from,
          projection.ignored,
        ),
      );
    }
    const selected = frame.getSelection()!;
    selected.removeAllRanges();
    selected.addRange(range);
    host.setSavedSelection(bookmark(root, projection.ignored));
    host.notifyFormat();
  };

  const open = (action: WordPanelAction): void => {
    close();
    const dock = action === "wordCount" ? "floating" : "left";
    replaceSameSideDock(shadow, dock);
    const localController = new AbortController();
    panelController = localController;
    const signal = localController.signal;
    const chrome = createWordDockedPane(document, {
      ariaLabel:
        action === "outline"
          ? "文档大纲"
          : action === "wordCount"
            ? "字数统计"
            : action === "goTo"
              ? "定位"
              : "查找和替换",
      title:
        action === "outline"
          ? "导航"
          : action === "wordCount"
            ? "字数统计"
            : action === "goTo"
              ? "定位"
              : action === "replace"
                ? "查找和替换"
                : "在文档中查找",
      dock,
      closeLabel: "关闭",
      onClose: () => {
        if (panelController === localController) close();
        else localController.abort();
      },
      signal,
      width: action === "wordCount" ? "300px" : "292px",
    });
    const panel = chrome.panel;
    const body = chrome.body;
    currentPanel = panel;
    const addButton = (
      label: string,
      run: () => void,
      container: HTMLElement = body,
      primary = false,
    ): HTMLButtonElement => {
      const button = document.createElement("button");
      button.type = "button";
      button.textContent = label;
      if (primary) button.className = "word-btn-primary";
      button.addEventListener(
        "click",
        () => {
          try {
            run();
          } catch (error) {
            host.onError(error);
          }
        },
        { signal },
      );
      container.append(button);
      return button;
    };

    const currentRevisionView = (): "all" | "final" | "original" => {
      const display = host.getRevisionDisplay();
      return display === "simple" ? "final" : display;
    };

    if (action === "outline") {
      const navTabs = document.createElement("div");
      navTabs.className = "word-pane-tabs";
      const listArea = document.createElement("div");
      listArea.style.cssText = "display:flex;flex-direction:column;gap:4px";
      let listController: AbortController | undefined;
      signal.addEventListener("abort", () => listController?.abort(), { once: true });
      const resetListSignal = (): AbortSignal => {
        listController?.abort();
        listController = new AbortController();
        return listController.signal;
      };
      const setTabState = (mode: "headings" | "pages") => {
        headingTab.setAttribute("aria-selected", String(mode === "headings"));
        pagesTab.setAttribute("aria-selected", String(mode === "pages"));
      };
      const showHeadings = () => {
        setTabState("headings");
        const itemSignal = resetListSignal();
        listArea.replaceChildren();
        const headings = getWordOutline(session, { revisionView: currentRevisionView() });
        for (const heading of headings) {
          const btn = document.createElement("button");
          btn.type = "button";
          btn.textContent = heading.text || "空标题";
          btn.className = "word-style-item";
          btn.style.paddingLeft = 8 + (heading.level - 1) * 14 + "px";
          btn.addEventListener(
            "click",
            () => {
              try {
                focusNode(heading.nodeId);
              } catch (error) {
                host.onError(error);
              }
            },
            { signal: itemSignal },
          );
          listArea.append(btn);
        }
        if (!headings.length) {
          const empty = document.createElement("p");
          empty.className = "word-pane-muted";
          empty.textContent = "当前文档暂无标题。";
          listArea.append(empty);
        }
      };
      const showPages = () => {
        setTabState("pages");
        const itemSignal = resetListSignal();
        listArea.replaceChildren();
        const grid = document.createElement("div");
        grid.style.cssText = "display:grid;grid-template-columns:repeat(2,minmax(0,1fr));gap:10px";
        const report = host.getLayout();
        const total = Math.max(1, report.pages.length);
        for (let p = 1; p <= total; p++) {
          const btn = document.createElement("button");
          btn.type = "button";
          btn.textContent = `第 ${p} 页`;
          btn.style.cssText =
            "height:96px;border:1px solid #d0d7e2;border-radius:5px;background:#fff;box-shadow:0 2px 6px rgba(0,0,0,.06);font-weight:500";
          btn.addEventListener(
            "click",
            () => {
              try {
                scrollToWordPage(stage, host.getPreviewElement(), report, p, host.getZoom());
              } catch (error) {
                host.onError(error);
              }
            },
            { signal: itemSignal },
          );
          grid.append(btn);
        }
        listArea.append(grid);
      };
      const headingTab = addButton("标题", showHeadings, navTabs);
      const pagesTab = addButton("页面缩略", showPages, navTabs);
      addButton("查找", () => open("find"), navTabs);
      panel.insertBefore(navTabs, body);
      const foot = document.createElement("div");
      foot.className = "word-pane-row";
      addButton(
        "大纲编排…",
        () => {
          close();
          host.openOutlineView();
        },
        foot,
      );
      body.append(listArea, foot);
      showHeadings();
    } else if (action === "goTo") {
      const modeTabs = document.createElement("div");
      modeTabs.className = "word-pane-tabs";
      addButton("查找", () => open("find"), modeTabs).setAttribute("aria-selected", "false");
      addButton("替换", () => open("replace"), modeTabs).setAttribute("aria-selected", "false");
      addButton("定位", () => {}, modeTabs).setAttribute("aria-selected", "true");
      panel.insertBefore(modeTabs, body);
      const card = document.createElement("div");
      card.className = "word-pane-section";
      const kindLabel = document.createElement("label");
      kindLabel.textContent = "定位目标";
      const targetKind = document.createElement("select");
      targetKind.setAttribute("aria-label", "定位目标");
      for (const [val, label] of [
        ["page", "页码"],
        ["heading", "标题"],
        ["bookmark", "书签"],
      ] as const) {
        const opt = document.createElement("option");
        opt.value = val;
        opt.textContent = label;
        targetKind.append(opt);
      }
      kindLabel.append(targetKind);
      const pageLabel = document.createElement("label");
      pageLabel.textContent = "输入页号";
      const pageInput = document.createElement("input");
      pageInput.type = "number";
      pageInput.min = "1";
      pageInput.value = "1";
      pageInput.setAttribute("aria-label", "定位页码");
      pageLabel.append(pageInput);
      const itemLabel = document.createElement("label");
      itemLabel.textContent = "选择目标";
      itemLabel.hidden = true;
      const itemSelect = document.createElement("select");
      itemSelect.setAttribute("aria-label", "定位条目");
      itemSelect.hidden = true;
      itemLabel.append(itemSelect);
      const syncChoices = () => {
        const kind = targetKind.value;
        pageLabel.hidden = pageInput.hidden = kind !== "page";
        itemLabel.hidden = itemSelect.hidden = kind === "page";
        itemSelect.replaceChildren();
        if (kind === "heading") {
          for (const h of getWordOutline(session)) {
            const opt = document.createElement("option");
            opt.value = h.nodeId;
            opt.textContent = "  ".repeat(h.level - 1) + (h.text || "空标题");
            itemSelect.append(opt);
          }
        } else if (kind === "bookmark") {
          for (const bm of session.snapshot().metadata.word?.bookmarks ?? []) {
            const opt = document.createElement("option");
            opt.value = bm.startNodeId;
            opt.textContent = bm.name;
            itemSelect.append(opt);
          }
        }
      };
      targetKind.addEventListener("change", syncChoices, { signal });
      const goRow = document.createElement("div");
      goRow.className = "word-pane-row";
      goRow.style.justifyContent = "flex-end";
      addButton(
        "转到",
        () => {
          if (targetKind.value === "page") {
            const p = Math.max(1, Math.round(Number(pageInput.value) || 1));
            const report = host.getLayout();
            scrollToWordPage(
              stage,
              host.getPreviewElement(),
              report,
              Math.min(p, Math.max(1, report.pages.length)),
              host.getZoom(),
            );
          } else if (itemSelect.value) {
            focusNode(itemSelect.value);
          }
        },
        goRow,
        true,
      );
      card.append(kindLabel, pageLabel, itemLabel, goRow);
      body.append(card);
    } else if (action === "wordCount") {
      const stats = getWordTextStatistics(session, { revisionView: currentRevisionView() });
      const table = document.createElement("table");
      table.className = "word-stat-table";
      for (const [k, v] of [
        ["字数", String(stats.words)],
        ["字符数（计空格）", String(stats.characters)],
        ["字符数（不计空格）", String(stats.charactersWithoutSpaces)],
        ["段落数", String(stats.paragraphs)],
      ]) {
        const tr = document.createElement("tr");
        tr.innerHTML = `<td>${k}</td><td>${v}</td>`;
        table.append(tr);
      }
      const text = document.createElement("p");
      text.className = "word-pane-muted";
      text.textContent = `字数 ${stats.words} · 字符数 ${stats.characters} · 不计空格 ${stats.charactersWithoutSpaces} · 段落 ${stats.paragraphs}`;
      body.append(table, text);
    } else {
      const modeTabs = document.createElement("div");
      modeTabs.className = "word-pane-tabs";
      addButton("查找", () => open("find"), modeTabs).setAttribute(
        "aria-selected",
        String(action === "find"),
      );
      addButton("替换", () => open("replace"), modeTabs).setAttribute(
        "aria-selected",
        String(action === "replace"),
      );
      addButton("定位", () => open("goTo"), modeTabs).setAttribute("aria-selected", "false");
      panel.insertBefore(modeTabs, body);

      const card = document.createElement("div");
      card.className = "word-pane-section";
      const query = document.createElement("input"),
        replacement = document.createElement("input"),
        matchCase = document.createElement("input"),
        wholeWord = document.createElement("input"),
        wildcards = document.createElement("input"),
        specialChars = document.createElement("input"),
        results = document.createElement("div"),
        summary = document.createElement("p");
      summary.className = "word-pane-muted";
      results.style.cssText = "display:flex;flex-direction:column;gap:4px";
      query.setAttribute("aria-label", "查找内容");
      query.placeholder = "查找内容（支持通配符或 ^t/^l）";
      replacement.setAttribute("aria-label", "替换为");
      replacement.placeholder = "替换为";
      matchCase.type = wholeWord.type = wildcards.type = specialChars.type = "checkbox";
      specialChars.checked = true;
      card.append(query);
      if (action === "replace") card.append(replacement);
      const optGrid = document.createElement("div");
      optGrid.className = "word-pane-grid";
      for (const [input, label] of [
        [matchCase, "区分大小写"],
        [wholeWord, "全字匹配"],
        [wildcards, "使用通配符"],
        [specialChars, "特殊字符(^t/^l)"],
      ] as const) {
        const wrapper = document.createElement("label");
        wrapper.append(input, label);
        optGrid.append(wrapper);
      }
      card.append(optGrid);

      let matches: ReturnType<typeof findWordText> = [];
      let current = 0;
      let lastSearchKey = "";
      let resultsController: AbortController | undefined;
      signal.addEventListener("abort", () => resultsController?.abort(), { once: true });

      const buildSearchKey = (): string =>
        [
          session.snapshot().manifest.revision,
          currentRevisionView(),
          matchCase.checked ? "1" : "0",
          wholeWord.checked ? "1" : "0",
          wildcards.checked ? "1" : "0",
          specialChars.checked ? "1" : "0",
          query.value,
        ].join("\0");

      const search = (force = false): void => {
        clearSearchTimer();
        const key = buildSearchKey();
        if (!force && key === lastSearchKey) return;
        lastSearchKey = key;
        matches = findWordText(session, query.value, {
          matchCase: matchCase.checked,
          wholeWord: wholeWord.checked,
          wildcards: wildcards.checked,
          specialChars: specialChars.checked,
          revisionView: currentRevisionView(),
        });
        current = Math.min(current, Math.max(0, matches.length - 1));
        summary.textContent =
          matches.length > MAX_WORD_FIND_RENDER_ITEMS
            ? `${matches.length} 处匹配（列表显示前 ${MAX_WORD_FIND_RENDER_ITEMS} 处）`
            : matches.length + " 处匹配";
        resultsController?.abort();
        resultsController = new AbortController();
        const itemSignal = resultsController.signal;
        results.replaceChildren();
        const limit = Math.min(matches.length, MAX_WORD_FIND_RENDER_ITEMS);
        for (let index = 0; index < limit; index++) {
          const match = matches[index]!;
          const button = document.createElement("button");
          button.type = "button";
          button.className = "word-style-item";
          button.textContent = index + 1 + " · " + match.expectedText;
          button.addEventListener(
            "click",
            () => {
              current = index;
              focusNode(
                match.nodeId,
                match.from,
                match.ranges?.at(-1)?.to ?? match.to,
                match.ranges?.at(-1)?.nodeId,
              );
            },
            { signal: itemSignal },
          );
          results.append(button);
        }
      };

      const scheduleSearch = (): void => {
        clearSearchTimer();
        const win = document.defaultView ?? globalThis;
        searchTimer = win.setTimeout(() => {
          searchTimer = undefined;
          if (!signal.aborted) search();
        }, WORD_FIND_DEBOUNCE_MS) as unknown as number;
      };

      const next = (direction: number): void => {
        search();
        if (!matches.length) return;
        current = (current + direction + matches.length) % matches.length;
        const match = matches[current]!;
        focusNode(
          match.nodeId,
          match.from,
          match.ranges?.at(-1)?.to ?? match.to,
          match.ranges?.at(-1)?.nodeId,
        );
      };

      query.addEventListener("input", scheduleSearch, { signal });
      matchCase.addEventListener("change", () => search(), { signal });
      wholeWord.addEventListener("change", () => search(), { signal });
      wildcards.addEventListener("change", () => search(), { signal });
      specialChars.addEventListener("change", () => search(), { signal });
      query.addEventListener(
        "keydown",
        (event) => {
          if (event.key === "Enter") {
            event.preventDefault();
            next(event.shiftKey ? -1 : 1);
          }
        },
        { signal },
      );
      const navRow = document.createElement("div");
      navRow.className = "word-pane-row";
      addButton("上一处", () => next(-1), navRow);
      addButton("下一处", () => next(1), navRow, true);
      card.append(navRow);
      const replace = (all: boolean): void => {
        host.ensureBodyEditable();
        search();
        const selected = all ? matches : matches.slice(current, current + 1);
        if (!selected.length) return;
        commitWordOperations(session, [
          ...wordTextReplacementOperations(session, selected, replacement.value, {
            specialChars: specialChars.checked,
          }),
        ]);
        search(true);
      };
      if (action === "replace") {
        const repRow = document.createElement("div");
        repRow.className = "word-pane-row";
        addButton("替换当前", () => replace(false), repRow);
        addButton("全部替换", () => replace(true), repRow);
        card.append(repRow);
      }
      card.append(summary);
      body.append(card, results);
      queueMicrotask(() => {
        if (!signal.aborted) query.focus();
      });
    }
    shadow.insertBefore(panel, host.before ?? stage);
  };

  return {
    open,
    close,
    dispose: close,
  };
}
