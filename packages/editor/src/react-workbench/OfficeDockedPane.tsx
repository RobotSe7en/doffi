import { useEffect, useRef } from "react";
import type { ReactElement, ReactNode } from "react";
import { useWorkbenchStyle } from "./style-inject.js";
import { workbenchChromeStyles } from "./styles.js";
export interface OfficeDockedPaneProps {
  readonly open: boolean;
  readonly title: string;
  readonly ariaLabel?: string;
  readonly dock?: "left" | "right" | "floating";
  readonly width?: string;
  readonly closeLabel?: string;
  readonly children?: ReactNode;
  readonly onClose: () => void;
  readonly trigger?: HTMLElement | null;
  readonly restoreFocus?: () => void;
}
const panes = new WeakMap<HTMLElement, () => void>();
export function OfficeDockedPane(
  props: OfficeDockedPaneProps,
): ReactElement | null {
  return props.open ? <MountedPane {...props} /> : null;
}
function MountedPane(props: OfficeDockedPaneProps): ReactElement {
  const ref = useRef<HTMLElement | null>(null),
    latest = useRef(props),
    restore = useRef<(() => void) | null>(null);
  latest.current = props;
  useWorkbenchStyle(ref, "doffi-workbench-chrome", workbenchChromeStyles);
  const close = (): void => {
    latest.current.onClose();
    restore.current?.();
  };
  useEffect(() => {
    const panel = ref.current!;
    const root = panel.getRootNode() as Document | ShadowRoot,
      trigger = props.trigger ?? (root.activeElement as HTMLElement | null);
    restore.current = () => {
      if (latest.current.restoreFocus) latest.current.restoreFocus();
      else if (trigger?.isConnected) trigger.focus({ preventScroll: true });
    };
    for (const sibling of panel.parentElement?.querySelectorAll<HTMLElement>(
      '.wb-dock-pane[data-dock="' + (props.dock ?? "right") + '"]',
    ) ?? [])
      if (sibling !== panel) panes.get(sibling)?.();
    panes.set(panel, close);
    return () => {
      panes.delete(panel);
      restore.current = null;
    };
  }, []);
  return (
    <section
      ref={ref}
      role="region"
      aria-label={props.ariaLabel ?? props.title}
      className="wb-dock-pane"
      data-dock={props.dock ?? "right"}
      style={props.width ? { width: props.width } : {}}
      onKeyDown={(event) => {
        if (event.key === "Escape" && !event.defaultPrevented) {
          event.preventDefault();
          event.stopPropagation();
          close();
        }
      }}
    >
      <div className="wb-dock-header">
        <h3>{props.title}</h3>
        <button
          type="button"
          aria-label={props.closeLabel ?? "关闭" + props.title}
          onClick={close}
        >
          ×
        </button>
      </div>
      <div className="wb-dock-body">{props.children}</div>
    </section>
  );
}
