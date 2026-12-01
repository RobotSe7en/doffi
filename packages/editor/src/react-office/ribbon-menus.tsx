import type { ReactElement } from "react";
import type { DocumentTextCommand } from "../index.js";
import { OfficeMenu } from "./OfficeMenu.js";
import { OfficeIcon as Icon } from "./icons.js";
import type { Glyph } from "./ribbon-controls.js";

export function WordWrapMenu({
  label,
  icon = "arrange",
  large = false,
  disabled,
  onWordCommand,
}: {
  label: string;
  icon?: Glyph;
  large?: boolean;
  disabled: boolean;
  onWordCommand(command: Extract<DocumentTextCommand, { type: "word" }>): void;
}): ReactElement {
  return (
    <OfficeMenu
      label={label}
      icon={<Icon name={icon} size={large ? 32 : 17} />}
      large={large}
      disabled={disabled}
    >
      {(close) => (
        <>
          <button
            role="menuitem"
            type="button"
            onClick={() => {
              onWordCommand({ type: "word", action: "setDrawingWrap", mode: "inline" });
              close();
            }}
          >
            嵌入型
          </button>
          <button
            role="menuitem"
            type="button"
            onClick={() => {
              onWordCommand({
                type: "word",
                action: "setDrawingWrap",
                mode: "floating",
                wrap: "square",
                behindText: false,
              });
              close();
            }}
          >
            四周型环绕
          </button>
          <button
            role="menuitem"
            type="button"
            onClick={() => {
              onWordCommand({
                type: "word",
                action: "setDrawingWrap",
                mode: "floating",
                wrap: "tight",
                behindText: false,
              });
              close();
            }}
          >
            紧密型环绕
          </button>
          <button
            role="menuitem"
            type="button"
            onClick={() => {
              onWordCommand({
                type: "word",
                action: "setDrawingWrap",
                mode: "floating",
                wrap: "through",
                behindText: false,
              });
              close();
            }}
          >
            穿越型环绕
          </button>
          <button
            role="menuitem"
            type="button"
            onClick={() => {
              onWordCommand({
                type: "word",
                action: "setDrawingWrap",
                mode: "floating",
                wrap: "topAndBottom",
                behindText: false,
              });
              close();
            }}
          >
            上下型环绕
          </button>
          <button
            role="menuitem"
            type="button"
            onClick={() => {
              onWordCommand({
                type: "word",
                action: "setDrawingWrap",
                mode: "floating",
                wrap: "none",
                behindText: true,
              });
              close();
            }}
          >
            衬于文字下方
          </button>
          <button
            role="menuitem"
            type="button"
            onClick={() => {
              onWordCommand({
                type: "word",
                action: "setDrawingWrap",
                mode: "floating",
                wrap: "none",
                behindText: false,
              });
              close();
            }}
          >
            浮于文字上方
          </button>
          <div className="office-menu-divider" />
          <button
            role="menuitem"
            type="button"
            onClick={() => {
              onWordCommand({ type: "word", action: "drawingSettings" });
              close();
            }}
          >
            其他布局选项…
          </button>
        </>
      )}
    </OfficeMenu>
  );
}

export function WordRotateMenu({
  label = "旋转",
  icon = "refresh",
  disabled,
  onWordCommand,
}: {
  label?: string;
  icon?: Glyph;
  disabled: boolean;
  onWordCommand(command: Extract<DocumentTextCommand, { type: "word" }>): void;
}): ReactElement {
  return (
    <OfficeMenu label={label} icon={<Icon name={icon} size={17} />} disabled={disabled}>
      {(close) => (
        <>
          <button
            role="menuitem"
            type="button"
            onClick={() => {
              onWordCommand({ type: "word", action: "transformDrawing", mode: "rotateRight" });
              close();
            }}
          >
            向右旋转 90°
          </button>
          <button
            role="menuitem"
            type="button"
            onClick={() => {
              onWordCommand({ type: "word", action: "transformDrawing", mode: "rotateLeft" });
              close();
            }}
          >
            向左旋转 90°
          </button>
          <button
            role="menuitem"
            type="button"
            onClick={() => {
              onWordCommand({ type: "word", action: "transformDrawing", mode: "flipV" });
              close();
            }}
          >
            垂直翻转
          </button>
          <button
            role="menuitem"
            type="button"
            onClick={() => {
              onWordCommand({ type: "word", action: "transformDrawing", mode: "flipH" });
              close();
            }}
          >
            水平翻转
          </button>
          <div className="office-menu-divider" />
          <button
            role="menuitem"
            type="button"
            onClick={() => {
              onWordCommand({ type: "word", action: "drawingSettings" });
              close();
            }}
          >
            其他旋转选项…
          </button>
        </>
      )}
    </OfficeMenu>
  );
}
