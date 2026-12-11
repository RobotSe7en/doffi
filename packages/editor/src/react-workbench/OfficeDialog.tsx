import { useEffect, useLayoutEffect, useRef, useState } from "react";
import type { ReactElement, ReactNode, RefObject } from "react";
import { createWorkbenchId } from "./contracts.js";
import { useWorkbenchStyle } from "./style-inject.js";
import { workbenchChromeStyles } from "./styles.js";
export interface OfficeDialogTab {
  readonly label: string;
  readonly content: ReactNode;
  readonly hidden?: boolean;
  readonly disabled?: boolean;
}
export interface OfficeDialogFooterButton {
  readonly label: string;
  readonly run: () => void | Promise<unknown>;
  readonly disabled?: boolean;
}
export interface OfficeDialogProps {
  readonly open: boolean;
  readonly title: string;
  readonly width?: string;
  readonly children?: ReactNode;
  readonly tabs?: readonly OfficeDialogTab[];
  readonly activeTab?: number;
  readonly onTabChange?: (index: number) => void;
  readonly hiddenTabs?: readonly (number | string)[];
  readonly disabledTabs?: readonly (number | string)[];
  readonly onClose: () => void;
  readonly onSubmit?: () => void | Promise<unknown>;
  readonly submitLabel?: string;
  readonly extraFooterButtons?: readonly OfficeDialogFooterButton[];
  readonly trigger?: HTMLElement | null;
  readonly triggerRef?: RefObject<HTMLElement | null>;
  readonly selectionKey?: () => unknown;
  readonly restoreFocus?: (
    submitted: boolean,
    userChangedSelection: boolean,
  ) => void;
  readonly onCleanup?: () => void;
  readonly className?: string;
}
const useSafeLayoutEffect =
  typeof document === "undefined" ? useEffect : useLayoutEffect;
export function OfficeDialog(props: OfficeDialogProps): ReactElement | null {
  return props.open ? <MountedDialog {...props} /> : null;
}
function MountedDialog(props: OfficeDialogProps): ReactElement {
  const ref = useRef<HTMLDialogElement | null>(null),
    latest = useRef(props),
    closed = useRef(false),
    pending = useRef(false),
    [busy, setBusy] = useState(false),
    [error, setError] = useState<string | null>(null),
    [active, setActive] = useState(props.activeTab ?? 0),
    [forced, setForced] = useState<number | null>(null),
    [id] = useState(createWorkbenchId);
  latest.current = props;
  useWorkbenchStyle(ref, "doffi-workbench-chrome", workbenchChromeStyles);
  const tabs = props.tabs ?? [],
    hidden = (i: number): boolean =>
      i !== forced &&
      (!!tabs[i]?.hidden ||
        !!props.hiddenTabs?.some(
          (value) => value === i || value === tabs[i]?.label,
        )),
    disabled = (i: number): boolean =>
      i !== forced &&
      (!!tabs[i]?.disabled ||
        !!props.disabledTabs?.some(
          (value) => value === i || value === tabs[i]?.label,
        ));
  const requested = active,
    selected =
      tabs.length &&
      (requested < 0 ||
        !tabs[requested] ||
        hidden(requested) ||
        disabled(requested))
        ? tabs.findIndex((_, i) => !hidden(i) && !disabled(i))
        : requested;
  const select = (i: number): void => {
    setActive(i);
    props.onTabChange?.(i);
  };
  useSafeLayoutEffect(() => {
    if (props.activeTab !== undefined) setActive(props.activeTab);
  }, [props.activeTab]);
  useSafeLayoutEffect(() => {
    if (
      tabs.length &&
      (active < 0 || !tabs[active] || hidden(active) || disabled(active))
    ) {
      const next = tabs.findIndex((_, i) => !hidden(i) && !disabled(i));
      setActive(next);
    }
  }, [tabs, props.hiddenTabs, props.disabledTabs, active]);
  const restore = useRef<((submitted: boolean) => void) | null>(null);
  const close = (submitted = false): void => {
    if (closed.current || pending.current) return;
    closed.current = true;
    latest.current.onCleanup?.();
    ref.current?.close();
    const restoreFocus = restore.current;
    latest.current.onClose();
    restoreFocus?.(submitted);
  };
  useEffect(() => {
    const dialog = ref.current;
    if (!dialog) return;
    closed.current = false;
    const initial = latest.current,
      root = dialog.getRootNode() as Document | ShadowRoot,
      trigger =
        initial.trigger ??
        initial.triggerRef?.current ??
        (root.activeElement as HTMLElement | null),
      selection = initial.selectionKey?.();
    restore.current = (submitted) => {
      const changed = initial.selectionKey
        ? initial.selectionKey() !== selection
        : false;
      if (initial.restoreFocus) initial.restoreFocus(submitted, changed);
      else if (!changed && trigger?.isConnected)
        trigger.focus({ preventScroll: true });
    };
    const cancel = (event: Event): void => {
        event.preventDefault();
        close();
      },
      nativeClose = (): void => {
        if (!dialog.open && !closed.current) close();
      };
    dialog.addEventListener("cancel", cancel);
    dialog.addEventListener("close", nativeClose);
    dialog.showModal();
    const field = Array.from(
      dialog.querySelectorAll<HTMLElement>(
        "input:not(:disabled),select:not(:disabled),textarea:not(:disabled)",
      ),
    ).find((element) => !element.closest("[hidden]"));
    (
      field ??
      dialog.querySelector<HTMLElement>("button.primary") ??
      dialog
    ).focus();
    return () => {
      if (!closed.current) latest.current.onCleanup?.();
      closed.current = true;
      restore.current = null;
      dialog.removeEventListener("cancel", cancel);
      dialog.removeEventListener("close", nativeClose);
      if (dialog.open) dialog.close();
    };
  }, []);
  const submit = (): void => {
    if (pending.current || closed.current || !props.onSubmit) return;
    const dialog = ref.current!,
      invalid = Array.from(
        dialog.querySelectorAll<
          HTMLInputElement | HTMLSelectElement | HTMLTextAreaElement
        >("input,select,textarea"),
      ).find((field) => !field.checkValidity());
    if (invalid) {
      const panel = invalid.closest<HTMLElement>("[data-dialog-tab]"),
        index = panel ? Number(panel.dataset.dialogTab) : -1;
      if (index >= 0) {
        setForced(index);
        select(index);
        panel!.hidden = false;
      }
      invalid.focus();
      invalid.reportValidity();
      setError(invalid.validationMessage);
      return;
    }
    pending.current = true;
    setBusy(true);
    setError(null);
    void Promise.resolve()
      .then(props.onSubmit)
      .then(
        () => {
          pending.current = false;
          if (!closed.current) {
            setBusy(false);
            close(true);
          }
        },
        (reason) => {
          pending.current = false;
          if (!closed.current) {
            setBusy(false);
            setError(reason instanceof Error ? reason.message : String(reason));
          }
        },
      );
  };
  return (
    <dialog
      ref={ref}
      className={
        "doffi-wb-dialog" + (props.className ? " " + props.className : "")
      }
      aria-labelledby={id + "-title"}
      style={props.width ? { width: props.width } : {}}
      onKeyDown={(event) => {
        if (
          event.key === "Enter" &&
          !event.defaultPrevented &&
          !event.nativeEvent.isComposing &&
          !(event.target as Element).matches("textarea,select,button")
        ) {
          event.preventDefault();
          submit();
        }
      }}
    >
      <h2 id={id + "-title"} className="wb-dialog-title">
        {props.title}
      </h2>
      {tabs.length > 0 && (
        <div
          className="wb-dialog-tabs"
          role="tablist"
          aria-label={props.title + "选项"}
        >
          {tabs.map((tab, i) => (
            <button
              key={i}
              type="button"
              role="tab"
              id={id + "-tab-" + i}
              aria-controls={id + "-panel-" + i}
              aria-selected={i === selected}
              tabIndex={i === selected ? 0 : -1}
              hidden={hidden(i)}
              disabled={disabled(i) || busy}
              onClick={() => select(i)}
              onKeyDown={(event) => {
                if (
                  !["ArrowLeft", "ArrowRight", "Home", "End"].includes(
                    event.key,
                  )
                )
                  return;
                event.preventDefault();
                const choices = tabs
                    .map((_, at) => at)
                    .filter((at) => !hidden(at) && !disabled(at)),
                  at = choices.indexOf(i),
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
                if (next !== undefined) {
                  select(next);
                  ref.current
                    ?.querySelector<HTMLElement>(
                      '[id="' + id + "-tab-" + next + '"]',
                    )
                    ?.focus();
                }
              }}
            >
              {tab.label}
            </button>
          ))}
        </div>
      )}
      <div className="wb-dialog-content">
        {props.children}
        {tabs.map((tab, i) => (
          <div
            key={i}
            role="tabpanel"
            data-dialog-tab={i}
            id={id + "-panel-" + i}
            aria-labelledby={id + "-tab-" + i}
            hidden={selected !== i}
          >
            {tab.content}
          </div>
        ))}
      </div>
      {error && <p role="alert">{error}</p>}
      <div className="wb-dialog-footer">
        {props.extraFooterButtons?.map((button, i) => (
          <button
            key={i}
            type="button"
            className="wb-dialog-extra"
            disabled={busy || button.disabled}
            onClick={() => {
              void Promise.resolve()
                .then(button.run)
                .catch((reason) => {
                  if (!closed.current) setError(String(reason));
                });
            }}
          >
            {button.label}
          </button>
        ))}
        <button type="button" disabled={busy} onClick={() => close()}>
          {props.onSubmit ? "取消" : "关闭"}
        </button>
        {props.onSubmit && (
          <button
            type="button"
            className="primary"
            disabled={busy}
            onClick={submit}
          >
            {props.submitLabel ?? "确定"}
          </button>
        )}
      </div>
    </dialog>
  );
}
