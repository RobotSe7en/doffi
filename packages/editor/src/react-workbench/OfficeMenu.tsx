import { OfficeIcon, workbenchCommandIcon } from "./icons.js";
import { useEffect, useLayoutEffect, useRef, useState } from "react";
import type { ReactElement, ReactNode, RefObject } from "react";
import type { WorkbenchContextMenuItem } from "./contracts.js";
import { useWorkbenchStyle } from "./style-inject.js";
import { workbenchChromeStyles } from "./styles.js";
import { captureWorkbenchScroll } from "./scroll-state.js";
export interface OfficeMenuProps {
  readonly open: boolean;
  readonly onClose: () => void;
  readonly anchorRef?: RefObject<HTMLElement | null>;
  readonly position?: { readonly x: number; readonly y: number };
  readonly items?:
    | readonly WorkbenchContextMenuItem[]
    | (() => readonly WorkbenchContextMenuItem[]);
  readonly label?: string;
  readonly className?: string;
  readonly children?: ReactNode;
  readonly onError?: (error: unknown) => void;
  readonly focusFirst?: boolean;
}
const useSafeLayoutEffect =
  typeof document === "undefined" ? useEffect : useLayoutEffect;
export function OfficeMenu(props: OfficeMenuProps): ReactElement | null {
  const ref = useRef<HTMLDivElement | null>(null),
    latest = useRef(props);
  latest.current = props;
  const [position, setPosition] = useState({ left: 8, top: 8 });
  useWorkbenchStyle(ref, "doffi-workbench-chrome", workbenchChromeStyles);
  useSafeLayoutEffect(() => {
    const menu = ref.current;
    if (!menu || !props.open) return;
    const document = menu.ownerDocument,
      view = document.defaultView!,
      anchor = props.anchorRef?.current,
      rect = anchor?.getBoundingClientRect(),
      box = menu.getBoundingClientRect();
    const x = props.position?.x ?? rect?.left ?? 8,
      y = props.position?.y ?? rect?.bottom ?? 8;
    setPosition({
      left: Math.max(8, Math.min(x, view.innerWidth - box.width - 8)),
      top: Math.max(
        8,
        Math.min(
          y + box.height > view.innerHeight - 8 && rect && !props.position
            ? rect.top - box.height
            : y,
          view.innerHeight - box.height - 8,
        ),
      ),
    });
    if (props.focusFirst !== false)
      menu
        .querySelector<HTMLElement>("button:not(:disabled)")
        ?.focus({ preventScroll: true });
    const outside = (event: Event): void => {
      if (
        !event.composedPath().includes(menu) &&
        (!anchor || !event.composedPath().includes(anchor))
      )
        latest.current.onClose();
    };
    const root = menu.getRootNode(),
      changed = captureWorkbenchScroll(anchor ?? menu);
    const scroll = (event: Event): void => {
      if (
        !menu.contains(event.target as Node) &&
        !(
          event.target instanceof view.Element &&
          event.target.matches("input,textarea")
        ) &&
        changed(event)
      )
        latest.current.onClose();
    };
    const close = (): void => latest.current.onClose();
    document.addEventListener("pointerdown", outside, true);
    document.addEventListener("focusin", outside, true);
    document.addEventListener("scroll", scroll, true);
    if (root !== document) {
      root.addEventListener("scroll", scroll, true);
      root.addEventListener("focusin", outside, true);
    }
    view.addEventListener("blur", close);
    view.addEventListener("resize", close);
    return () => {
      document.removeEventListener("pointerdown", outside, true);
      document.removeEventListener("focusin", outside, true);
      document.removeEventListener("scroll", scroll, true);
      if (root !== document) {
        root.removeEventListener("scroll", scroll, true);
        root.removeEventListener("focusin", outside, true);
      }
      view.removeEventListener("blur", close);
      view.removeEventListener("resize", close);
    };
  }, [props.open]);
  if (!props.open) return null;
  const cleaned: WorkbenchContextMenuItem[] = [];
  for (const item of typeof props.items === "function"
    ? props.items()
    : (props.items ?? [])) {
    if (
      item.separator &&
      (!cleaned.length || cleaned[cleaned.length - 1]?.separator)
    )
      continue;
    cleaned.push(item);
  }
  if (cleaned[cleaned.length - 1]?.separator) cleaned.pop();
  return (
    <div
      ref={ref}
      className={
        "doffi-wb-menu" + (props.className ? " " + props.className : "")
      }
      role="menu"
      aria-label={props.label ?? "操作菜单"}
      tabIndex={-1}
      style={{ position: "fixed", ...position }}
      onPointerDown={(event) => {
        if (!(event.target as Element).matches("input,textarea,select"))
          event.preventDefault();
      }}
      onMouseDown={(event) => {
        if (!(event.target as Element).matches("input,textarea,select"))
          event.preventDefault();
      }}
      onKeyDown={(event) => {
        if (event.key === "Escape") {
          event.preventDefault();
          event.stopPropagation();
          props.onClose();
          props.anchorRef?.current?.focus({ preventScroll: true });
          return;
        }
        if ((event.target as Element).matches("input,textarea,select")) return;
        const buttons = Array.from(
            event.currentTarget.querySelectorAll<HTMLButtonElement>(
              "button:not(:disabled)",
            ),
          ),
          at = buttons.indexOf(
            (event.currentTarget.getRootNode() as Document | ShadowRoot)
              .activeElement as HTMLButtonElement,
          );
        if (["ArrowDown", "ArrowUp", "Home", "End"].includes(event.key)) {
          event.preventDefault();
          event.stopPropagation();
          const next =
            event.key === "Home"
              ? 0
              : event.key === "End"
                ? buttons.length - 1
                : (at + (event.key === "ArrowDown" ? 1 : -1) + buttons.length) %
                  buttons.length;
          buttons[next]?.focus({ preventScroll: true });
          const chosen = buttons[next];
          if (chosen) {
            const box = chosen.getBoundingClientRect(),
              viewport = event.currentTarget.getBoundingClientRect();
            if (box.top < viewport.top)
              event.currentTarget.scrollTop -= viewport.top - box.top;
            else if (box.bottom > viewport.bottom)
              event.currentTarget.scrollTop += box.bottom - viewport.bottom;
          }
        }
      }}
    >
      {cleaned.map((item, index) =>
        item.separator ? (
          <div key={index} role="separator" />
        ) : (
          <button
            key={index}
            type="button"
            role={item.active === undefined ? "menuitem" : "menuitemcheckbox"}
            aria-checked={item.active}
            data-command-id={item.id}
            title={item.reason}
            disabled={item.enabled === false}
            onClick={() => {
              props.onClose();
              try {
                void Promise.resolve(item.run?.()).catch(
                  props.onError ?? (() => {}),
                );
              } catch (error) {
                props.onError?.(error);
              }
            }}
          >
            {item.id && workbenchCommandIcon(item.id) && (
              <OfficeIcon name={workbenchCommandIcon(item.id)!} size={16} />
            )}
            {item.label ?? item.id}
          </button>
        ),
      )}
      {props.children}
    </div>
  );
}
