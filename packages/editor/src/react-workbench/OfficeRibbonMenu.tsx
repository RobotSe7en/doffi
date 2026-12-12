import { useRef, useState } from "react";
import type { ReactElement, ReactNode } from "react";
import { OfficeIcon } from "./icons.js";
import type { OfficeIconName } from "./icons.js";
import { OfficeMenu } from "./OfficeMenu.js";
export interface OfficeRibbonMenuProps {
  readonly label: string;
  readonly icon: OfficeIconName;
  readonly disabled?: boolean;
  readonly large?: boolean;
  readonly children: ReactNode;
}
/** UI-only disclosure; editing stays with the supplied current command controls. */
export function OfficeRibbonMenu(props: OfficeRibbonMenuProps): ReactElement {
  const [open, setOpen] = useState(false),
    anchor = useRef<HTMLButtonElement | null>(null);
  return (
    <span className="wb-menu-button">
      <button
        ref={anchor}
        type="button"
        className={"ribbon-tool" + (props.large ? " large" : "")}
        aria-label={props.label}
        title={props.label}
        aria-haspopup="menu"
        aria-expanded={open}
        disabled={props.disabled}
        onMouseDown={(event) => event.preventDefault()}
        onClick={() => setOpen(!open)}
      >
        <OfficeIcon name={props.icon} size={props.large ? 32 : 17} />
        <span className="wb-ribbon-label">{props.label}</span>
        <i className="wb-menu-arrow" aria-hidden="true">
          ⌄
        </i>
      </button>
      {open && (
        <OfficeMenu
          open
          anchorRef={anchor}
          label={props.label}
          focusFirst={false}
          onClose={() => setOpen(false)}
        >
          <div
            className="wb-menu-form"
            onClick={(event) => {
              if ((event.target as Element).closest("button[data-command-id]"))
                setOpen(false);
            }}
          >
            {props.children}
          </div>
        </OfficeMenu>
      )}
    </span>
  );
}
