import { createContext, useContext, useEffect, useRef, useState } from "react";
import type { Context, ReactElement, ReactNode } from "react";
import type {
  WorkbenchCommandState,
  WorkbenchCommandTarget,
  WorkbenchContextMenuItem,
} from "./contracts.js";
import { OfficeIcon, workbenchCommandIcon } from "./icons.js";
import type { OfficeIconName } from "./icons.js";
import { OfficeMenu } from "./OfficeMenu.js";
interface WorkbenchCommands {
  readonly target: WorkbenchCommandTarget | null | undefined;
  readonly commands: readonly WorkbenchCommandState[];
}
export const WorkbenchCommandContext: Context<WorkbenchCommands | null> = createContext<WorkbenchCommands | null>(null);
export function useWorkbenchCommands(
  target?: WorkbenchCommandTarget | null,
): readonly WorkbenchCommandState[] {
  const context = useContext(WorkbenchCommandContext);
  const shared = context?.target === target ? context : null;
  const [commands, setCommands] = useState<readonly WorkbenchCommandState[]>(() => shared ? [] : target?.commands() ?? []);
  useEffect(() => {
    if (shared) return;
    if (!target) {
      setCommands([]);
      return;
    }
    return target.subscribeCommands(setCommands);
  }, [target, !!shared]);
  return shared?.commands ?? commands;
}
export interface RibbonToolProps {
  readonly target?: WorkbenchCommandTarget | null;
  readonly commandId: string;
  readonly label?: string;
  readonly ariaLabel?: string;
  readonly command?: WorkbenchCommandState;
  readonly icon?: OfficeIconName;
  readonly glyph?: ReactNode;
  readonly large?: boolean;
  readonly className?: string;
  readonly disabled?: boolean;
  readonly active?: boolean | "mixed";
  readonly onClick?: () => void;
  readonly onDoubleClick?: () => void;
  readonly onError?: (error: unknown) => void;
}
export function RibbonTool(props: RibbonToolProps): ReactElement {
  const commands = useWorkbenchCommands(
      props.command ? undefined : props.target,
    ),
    command =
      props.command ?? commands.find((item) => item.id === props.commandId),
    label = props.label ?? command?.label ?? props.commandId,
    icon = props.icon ?? workbenchCommandIcon(props.commandId);
  return (
    <button
      type="button"
      className={
        "ribbon-tool" +
        (props.large ? " large" : "") +
        (props.className ? " " + props.className : "")
      }
      data-command-id={props.commandId}
      data-icon={icon}
      aria-label={props.ariaLabel ?? label}
      title={command?.reason ?? label}
      aria-pressed={props.active ?? command?.active}
      disabled={props.disabled ?? (command ? !command.enabled : !props.onClick)}
      onPointerDown={(event) => event.preventDefault()}
      onMouseDown={(event) => event.preventDefault()}
      onDoubleClick={props.onDoubleClick}
      onClick={() => {
        if (props.onClick) props.onClick();
        else
          void props.target
            ?.executeCommand(props.commandId)
            .catch(props.onError ?? (() => {}));
      }}
    >
      {props.glyph ? (
        <span className="ribbon-glyph">{props.glyph}</span>
      ) : icon ? (
        <OfficeIcon name={icon} size={props.large ? 32 : 17} />
      ) : (
        <span className="ribbon-glyph">{label.slice(0, 1)}</span>
      )}
      <span className="wb-ribbon-label">{label}</span>
      {props.className?.includes("wb-ribbon-menu-tool") && (
        <i className="wb-menu-arrow" aria-hidden="true">
          ⌄
        </i>
      )}
    </button>
  );
}
export interface RibbonGroupLauncher {
  readonly id: string;
  readonly label: string;
  readonly target?: WorkbenchCommandTarget | null;
  readonly onClick?: () => void;
  readonly disabled?: boolean;
  readonly onError?: (error: unknown) => void;
}
export interface RibbonGroupProps {
  readonly title: string;
  readonly className?: string;
  readonly children?: ReactNode;
  readonly launcher?: RibbonGroupLauncher;
}
export function RibbonGroup({
  title,
  className = "",
  children,
  launcher,
}: RibbonGroupProps): ReactElement {
  return (
    <div
      role="group"
      aria-label={title}
      className={"ribbon-group " + className}
      data-has-launcher={!!launcher}
    >
      {launcher && (
        <RibbonTool
          commandId={launcher.id}
          label={launcher.label}
          className="ribbon-dialog-launcher wb-group-launcher"
          icon="launcher"
          {...(launcher.target ? { target: launcher.target } : {})}
          {...(launcher.onClick ? { onClick: launcher.onClick } : {})}
          {...(launcher.disabled === undefined
            ? {}
            : { disabled: launcher.disabled })}
          {...(launcher.onError ? { onError: launcher.onError } : {})}
        />
      )}
      <div className="ribbon-group-content">{children}</div>
      <span className="ribbon-group-caption">{title}</span>
    </div>
  );
}
export interface RibbonSplitButtonProps extends RibbonToolProps {
  readonly items:
    | readonly WorkbenchContextMenuItem[]
    | (() => readonly WorkbenchContextMenuItem[]);
  readonly menuLabel?: string;
}
export function RibbonSplitButton(props: RibbonSplitButtonProps): ReactElement {
  const [open, setOpen] = useState(false),
    anchor = useRef<HTMLButtonElement | null>(null),
    commands = useWorkbenchCommands(props.command ? undefined : props.target),
    command =
      props.command ?? commands.find((item) => item.id === props.commandId),
    label = props.label ?? command?.label ?? props.commandId;
  return (
    <span className="wb-split-button">
      <RibbonTool {...props} />
      <button
        ref={anchor}
        type="button"
        className="ribbon-tool wb-split-toggle"
        data-command-id={props.commandId}
        aria-haspopup="menu"
        aria-expanded={open}
        aria-label={props.menuLabel ?? "展开" + label}
        title={props.menuLabel ?? "展开" + label}
        disabled={props.disabled ?? !command?.enabled}
        onPointerDown={(event) => event.preventDefault()}
        onMouseDown={(event) => event.preventDefault()}
        onClick={() => setOpen(!open)}
      >
        ▾
      </button>
      {open && (
        <OfficeMenu
          open
          onClose={() => setOpen(false)}
          anchorRef={anchor}
          label={props.menuLabel ?? label}
          items={props.items}
          {...(props.onError ? { onError: props.onError } : {})}
        />
      )}
    </span>
  );
}
export interface RibbonLayoutProps {
  readonly children?: ReactNode;
  readonly className?: string;
}
export function RibbonRow({
  children,
  className = "",
}: RibbonLayoutProps): ReactElement {
  return <div className={"ribbon-icon-row " + className}>{children}</div>;
}
export function RibbonStack({
  children,
  className = "",
}: RibbonLayoutProps): ReactElement {
  return <div className={"ribbon-tool-stack " + className}>{children}</div>;
}
export function RibbonDivider(): ReactElement {
  return <span className="ribbon-divider" role="separator" />;
}
