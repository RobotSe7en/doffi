import { useEffect, useLayoutEffect, useMemo, useRef, useState } from "react";
import type { ReactElement, ReactNode, RefObject } from "react";
import type {
  WorkbenchCommandTarget,
  WorkbenchContextualTabSpec,
  WorkbenchKind,
  WorkbenchOptions,
  WorkbenchTabSpec,
} from "./contracts.js";
import { createWorkbenchId } from "./contracts.js";
import { useWorkbenchStyle } from "./style-inject.js";
import { workbenchChromeStyles } from "./styles.js";
import { RibbonTool, useWorkbenchCommands, WorkbenchCommandContext } from "./RibbonPrimitives.js";
import { OfficeMenu } from "./OfficeMenu.js";
import { CollaborationDrawer } from "./CollaborationDrawer.js";
import { OfficeIcon } from "./icons.js";
const useSafeLayoutEffect =
  typeof document === "undefined" ? useEffect : useLayoutEffect;
const wordInstances = new WeakMap<Document, Set<HTMLElement>>();
export interface OfficeChromeProps extends WorkbenchOptions {
  readonly kind: WorkbenchKind;
  readonly target?: WorkbenchCommandTarget | null;
  readonly tabs: readonly (WorkbenchTabSpec | WorkbenchContextualTabSpec)[];
  readonly composing?: boolean;
  readonly children?: ReactNode;
  readonly status?: ReactNode;
  readonly rootRef?: RefObject<HTMLElement | null>;
  readonly instanceId?: string;
  readonly onTabChange?: (id: string) => void;
  readonly onCompactChange?: (compact: boolean) => void;
}
export function OfficeChrome(props: OfficeChromeProps): ReactElement {
  const root = useRef<HTMLElement | null>(null),
    file = useRef<HTMLButtonElement | null>(null),
    latest = useRef(props);
  latest.current = props;
  const [id] = useState(() => props.instanceId ?? createWorkbenchId()),
    [active, setActive] = useState(props.activeTab ?? "home"),
    [compact, setCompact] = useState(false),
    [fileOpen, setFileOpen] = useState(false),
    [tips, setTips] = useState(false),
    prefix = useRef(""),
    altOnly = useRef(false);
  const mode = props.mode ?? "edit",
    contextual = (
      tab: WorkbenchTabSpec | WorkbenchContextualTabSpec,
    ): boolean => "contextual" in tab;
  const visible = (
    tab: WorkbenchTabSpec | WorkbenchContextualTabSpec,
  ): boolean =>
    tab.visible !== false &&
    (!contextual(tab) ||
      (mode !== "readonly" &&
        (!("isVisible" in tab) || !tab.isVisible || tab.isVisible())));
  const allowed = (
    tab: WorkbenchTabSpec | WorkbenchContextualTabSpec,
  ): boolean => visible(tab) && (!tab.editOnly || mode !== "readonly");
  const requested = props.activeTab ?? active,
    current = props.tabs.find((tab) => tab.id === requested),
    selected = current && allowed(current) ? requested : "home",
    collapsed = mode === "readonly" && selected === "home";
  const select = (value: string): void => {
    const tab = latest.current.tabs.find((item) => item.id === value);
    if (!tab || !allowed(tab)) return;
    setActive(value);
    latest.current.onTabChange?.(value);
    setTips(false);
    prefix.current = "";
  };
  useWorkbenchStyle(root, "doffi-workbench-chrome", workbenchChromeStyles);
  useSafeLayoutEffect(() => {
    if (props.activeTab) setActive(props.activeTab);
  }, [props.activeTab]);
  useSafeLayoutEffect(() => {
    if (selected !== active) setActive(selected);
    if (selected !== requested) props.onTabChange?.(selected);
  }, [selected, active, requested]);
  useEffect(() => {
    const element = root.current!;
    const view = element.ownerDocument.defaultView!,
      measure = (): void => {
        const value = element.clientWidth <= (latest.current.kind === "document" ? 1400 : 960);
        setCompact(value);
        latest.current.onCompactChange?.(value);
      };
    measure();
    const observer = new view.ResizeObserver(measure);
    observer.observe(element);
    return () => observer.disconnect();
  }, []);
  useEffect(() => {
    if (props.kind !== "document") return;
    const element = root.current!,
      document = element.ownerDocument,
      view = document.defaultView!;
    let instances = wordInstances.get(document);
    if (!instances) {
      instances = new Set();
      wordInstances.set(document, instances);
    }
    instances.add(element);
    const inside = (event: Event): boolean => {
      if (event.composedPath().includes(element)) return true;
      const focused = (element.getRootNode() as Document | ShadowRoot)
        .activeElement;
      return (
        (!!focused && element.contains(focused)) ||
        (wordInstances.get(document)?.size === 1 &&
          (!document.activeElement || document.activeElement === document.body))
      );
    };
    const blocked = (): boolean =>
      !!latest.current.composing ||
      !!(element.getRootNode() as Document | ShadowRoot).querySelector(
        "dialog[open]",
      );
    const close = (): void => {
      altOnly.current = false;
      setTips(false);
      prefix.current = "";
    };
    let shown = false;
    const keydown = (event: KeyboardEvent): void => {
      if (!inside(event)) return;
      if (
        event.key === "Alt" &&
        !event.ctrlKey &&
        !event.metaKey &&
        !event.shiftKey &&
        !event.repeat &&
        !blocked()
      ) {
        altOnly.current = true;
        return;
      }
      altOnly.current = false;
      if (!shown) return;
      if (
        blocked() ||
        event.key === "Escape" ||
        event.ctrlKey ||
        event.metaKey ||
        event.altKey
      ) {
        shown = false;
        close();
        return;
      }
      const candidate = prefix.current + event.key.toUpperCase(),
        mode = latest.current.mode ?? "edit",
        matches = latest.current.tabs.filter(
          (tab) =>
            tab.visible !== false &&
            (!tab.editOnly || mode !== "readonly") &&
            (!("contextual" in tab) ||
              (mode !== "readonly" && (!tab.isVisible || tab.isVisible()))) &&
            tab.keyTip?.startsWith(candidate),
        );
      event.preventDefault();
      if (!matches.length || candidate.length > 2) {
        shown = false;
        close();
        return;
      }
      const match = matches.find((tab) => tab.keyTip === candidate);
      if (match) {
        setActive(match.id);
        latest.current.onTabChange?.(match.id);
        shown = false;
        close();
      } else prefix.current = candidate;
    };
    const keyup = (event: KeyboardEvent): void => {
      if (event.key !== "Alt" || !altOnly.current || !inside(event)) return;
      event.preventDefault();
      altOnly.current = false;
      shown = !shown && !blocked();
      prefix.current = "";
      setTips(shown);
    };
    const blur = (): void => {
      shown = false;
      close();
    };
    document.addEventListener("keydown", keydown);
    document.addEventListener("keyup", keyup);
    document.addEventListener("pointerdown", blur, true);
    view.addEventListener("blur", blur);
    return () => {
      instances?.delete(element);
      document.removeEventListener("keydown", keydown);
      document.removeEventListener("keyup", keyup);
      document.removeEventListener("pointerdown", blur, true);
      view.removeEventListener("blur", blur);
    };
  }, [props.kind]);
  const [reviewOpen, setReviewOpen] = useState(false);
  const collaboration = props.hostActions?.collaboration;
  const commands = useWorkbenchCommands(props.target);
  const commandContext = useMemo(() => ({ target: props.target, commands }), [props.target, commands]);
  const command = (id: string) => commands.find((item) => item.id === id);
  const invoke = (id: string): void => {
    void props.target?.executeCommand(id).catch(props.onError ?? (() => {}));
  };
  const extension =
    props.kind === "document"
      ? "DOCX"
      : props.kind === "workbook"
        ? "XLSX"
        : "PPTX";
  return (
    <WorkbenchCommandContext.Provider value={commandContext}>
    <section
      ref={(element) => {
        root.current = element;
        if (props.rootRef) props.rootRef.current = element;
      }}
      id={id}
      className={
        "doffi-wb-root" + (props.className ? " " + props.className : "")
      }
      data-kind={props.kind}
      data-doffi-workbench={props.kind}
      data-mode={mode}
      data-compact={compact ? "true" : undefined}
    >
      <header className="wb-titlebar">
        <div className="wb-qat" role="toolbar" aria-label="快速访问">
          <span className="wb-autosave">
            自动保存
            <button
              type="button"
              role="switch"
              aria-label="自动保存"
              aria-checked={props.hostActions?.autosave?.enabled ?? false}
              disabled={
                props.busy ||
                !props.hostActions?.autosave ||
                props.hostActions.autosave.disabled
              }
              onClick={() =>
                props.hostActions?.autosave?.onChange(
                  !props.hostActions.autosave.enabled,
                )
              }
            >
              <i />
            </button>
          </span>
          {props.hostActions?.onBack && (
            <button
              type="button"
              aria-label="返回首页"
              title="返回首页"
              disabled={props.busy}
              onClick={() => {
                void Promise.resolve()
                  .then(() => props.hostActions?.onBack?.())
                  .catch(props.onError ?? (() => {}));
              }}
            >
              <OfficeIcon name="home" size={16} />
            </button>
          )}
          <RibbonTool
            commandId="deferred:package"
            label="下载文档包"
            icon="save"
            disabled
          />
          {[
            ["undo", "撤销"],
            ["redo", "重做"],
            ["print", "打印预览"],
            ["export-native", "下载 " + extension],
          ].map(([commandId, label]) => (
            <RibbonTool
              key={commandId}
              commandId={commandId!}
              label={label!}
              {...(commandId === "export-native"
                ? { icon: "saveAs" as const }
                : commandId === "print"
                  ? { icon: "print" as const }
                  : {})}
              {...(props.target ? { target: props.target } : {})}
              {...(props.onError ? { onError: props.onError } : {})}
            />
          ))}
          <button
            ref={file}
            type="button"
            className="wb-file-menu"
            aria-label="文件菜单"
            title="文件菜单"
            disabled={props.busy}
            aria-haspopup="menu"
            aria-expanded={fileOpen}
            onMouseDown={(event) => event.preventDefault()}
            onClick={() => setFileOpen(!fileOpen)}
          >
            •••
          </button>
          {fileOpen && (
            <OfficeMenu
              open
              anchorRef={file}
              onClose={() => setFileOpen(false)}
              label="文件菜单"
              items={() =>
                commands
                  .filter((item) =>
                    [
                      "new",
                      "open",
                      "export-native",
                      "export-pdf",
                      "export-png",
                      "print",
                      "print-system",
                    ].includes(item.id),
                  )
                  .map((item) => ({
                    ...item,
                    run: () => props.target?.executeCommand(item.id),
                  }))
              }
              {...(props.onError ? { onError: props.onError } : {})}
            >
              {props.kind !== "document" && (
                <button
                  type="button"
                  role="menuitem"
                  disabled={props.busy || props.composing}
                  onClick={() => {
                    setFileOpen(false);
                    props.onModeChange?.(mode === "edit" ? "readonly" : "edit");
                  }}
                >
                  {mode === "edit" ? "切换查看" : "切换编辑"}
                </button>
              )}
              <div className="wb-header-extras">
                {props.hostActions?.headerExtras}
              </div>
            </OfficeMenu>
          )}
        </div>
        <div className="wb-title-heading">
          <OfficeIcon
            name={
              props.kind === "document"
                ? "word"
                : props.kind === "workbook"
                  ? "excel"
                  : "powerPoint"
            }
            size={16}
            className="wb-document-icon"
          />
          <h1>{props.title ?? "未命名"}</h1>
        </div>
        <div className="wb-header-actions">
          {collaboration && <button type="button" aria-label="协作审阅" title="协作审阅" aria-expanded={reviewOpen}
            disabled={props.busy || props.composing} onClick={() => setReviewOpen(open => !open)}>
            <OfficeIcon name="collaboration" size={17} />
          </button>}
          <button
            type="button"
            aria-label="批注"
            title="批注"
            disabled={props.busy || !command("comments")?.enabled}
            onClick={() => invoke("comments")}
          >
            <OfficeIcon name="comment" size={17} />
          </button>
          <button
            type="button"
            className="wb-mode"
            hidden={props.kind !== "document"}
            aria-label={mode === "edit" ? "切换查看" : "切换编辑"}
            disabled={props.busy || props.composing}
            onClick={() =>
              props.onModeChange?.(mode === "edit" ? "readonly" : "edit")
            }
          >
            <OfficeIcon name={mode === "edit" ? "edit" : "book"} size={14} />
            {mode === "edit" ? "编辑" : "查看"}
            <span>⌄</span>
          </button>
          <button
            type="button"
            className="wb-open"
            aria-label="选择本地文件"
            disabled={props.busy || !command("open")?.enabled}
            onClick={() => invoke("open")}
          >
            <OfficeIcon name="folder" size={16} />
            打开文件
          </button>

          <button
            type="button"
            aria-label="查找"
            title="查找"
            disabled={props.busy || !command("find")?.enabled}
            onClick={() => invoke("find")}
          >
            <OfficeIcon name="search" size={16} />
          </button>
        </div>
      </header>
      <div className="wb-tabs" role="tablist" aria-label="功能区">
        {props.tabs.map((tab) => (
          <button
            key={tab.id}
            type="button"
            role="tab"
            id={id + "-tab-" + tab.id}
            aria-controls={id + "-panel-" + tab.id}
            aria-selected={selected === tab.id}
            tabIndex={selected === tab.id ? 0 : -1}
            hidden={!visible(tab)}
            disabled={!allowed(tab)}
            onPointerDown={(event) => event.preventDefault()}
            onClick={() => select(tab.id)}
            onKeyDown={(event) => {
              if (
                !["ArrowLeft", "ArrowRight", "Home", "End"].includes(event.key)
              )
                return;
              event.preventDefault();
              const choices = props.tabs.filter(allowed),
                at = choices.indexOf(tab),
                next =
                  choices[
                    event.key === "Home"
                      ? 0
                      : event.key === "End"
                        ? choices.length - 1
                        : (at +
                            (event.key === "ArrowRight" ? 1 : -1) +
                            choices.length) %
                          choices.length
                  ];
              if (next) {
                select(next.id);
                root.current
                  ?.querySelector<HTMLElement>(
                    '[id="' + id + "-tab-" + next.id + '"]',
                  )
                  ?.focus();
              }
            }}
          >
            {tab.label}
            {tips && tab.keyTip && allowed(tab) && (
              <span className="office-keytip" aria-hidden="true">
                {tab.keyTip}
              </span>
            )}
          </button>
        ))}
      </div>
      <div
        className="office-ribbon-panel wb-ribbon"
        hidden={collapsed}
        data-collapsed={String(collapsed)}
      >
        {props.tabs.map((tab) => (
          <div
            key={tab.id}
            role="tabpanel"
            id={id + "-panel-" + tab.id}
            aria-labelledby={id + "-tab-" + tab.id}
            hidden={selected !== tab.id}
          >
            {selected === tab.id && tab.render()}
          </div>
        ))}
      </div>
      <div className="wb-content">
        {props.children}
        {collaboration && reviewOpen && <CollaborationDrawer collaboration={collaboration}
          disabled={mode === "readonly" || !!props.busy || !!props.composing}
          onClose={() => setReviewOpen(false)} {...(props.onError ? { onError: props.onError } : {})} />}
      </div>
      <footer className="wb-status" role="status">
        {props.status}
      </footer>
    </section>
    </WorkbenchCommandContext.Provider>
  );
}
