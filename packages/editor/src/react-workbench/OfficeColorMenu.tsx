import { useEffect, useRef, useState } from "react";
import type { ReactElement } from "react";
import { wordColorLuminance } from "@doffi/core";
import { defaultThemeColors, standardColors, wordHighlightColors } from "./font-presets.js";
import { OfficeMenu } from "./OfficeMenu.js";
import { OfficeIcon } from "./icons.js";
export type WorkbenchValues<T> = readonly T[] | (() => readonly T[]);
export interface OfficeColorMenuProps {
  readonly label: string; readonly value?: string; readonly mixed?: boolean; readonly disabled?: boolean; readonly commandId?: string;
  readonly split?: boolean; readonly highlight?: boolean; readonly fill?: boolean; readonly themeColors?: WorkbenchValues<string>;
  readonly apply: (color: string) => void | Promise<unknown>; readonly onHover?: (color: string | null) => void; readonly onError?: (error: unknown) => void; readonly openRequest?: number;
}
export function themeVariation(color: string, row: number): string {
  const hex = color.replace(/^#/, ""); if (!/^[0-9a-f]{6}$/i.test(hex) || row < 0 || row > 4) return color;
  const channels = [0, 2, 4].map(at => parseInt(hex.slice(at, at + 2), 16)), lum = (Math.max(...channels) + Math.min(...channels)) / 510;
  const spec: readonly (readonly [number | undefined, number | undefined])[] = lum >= .99 ? [[undefined, 0xf2], [undefined, 0xd9], [undefined, 0xbf], [undefined, 0xa6], [undefined, 0x80]] : lum <= .01 ? [[0x80, undefined], [0xa6, undefined], [0xbf, undefined], [0xd9, undefined], [0xf2, undefined]] : lum >= .8 ? [[undefined, 0xe6], [undefined, 0xbf], [undefined, 0x80], [undefined, 0x40], [undefined, 0x1a]] : [[0x33, undefined], [0x66, undefined], [0x99, undefined], [undefined, 0xbf], [undefined, 0x80]];
  const [tint, shade] = spec[row]!; return "#" + wordColorLuminance(hex, tint?.toString(16).padStart(2, "0"), shade?.toString(16).padStart(2, "0")).toLowerCase();
}
export function OfficeColorMenu(props: OfficeColorMenuProps): ReactElement {
  const [open, setOpen] = useState(false), [recent, setRecent] = useState(props.value ?? (props.highlight ? "#ffff00" : "#000000")), [custom, setCustom] = useState("#000000"), anchor = useRef<HTMLButtonElement | null>(null), latest = useRef(props); latest.current = props;
  const end = (): void => latest.current.onHover?.(null), close = (): void => { end(); setOpen(false); };
  useEffect(() => { if (props.openRequest) setOpen(true); }, [props.openRequest]);
  useEffect(() => { if (props.disabled) close(); }, [props.disabled]);
  useEffect(() => () => end(), []);
  const apply = (color: string): void => { close(); setRecent(color); void Promise.resolve().then(() => props.apply(color)).catch(props.onError ?? (() => {})); }, value = props.value ?? recent, mixed = props.mixed || value === "mixed" || value === "混合";
  const colors = typeof props.themeColors === "function" ? props.themeColors() : props.themeColors ?? defaultThemeColors;
  const swatch = (color: string, name?: string): ReactElement => <button type="button" role="menuitem" key={color + (name ?? "")} className="wb-color-swatch" style={{ backgroundColor: color }} aria-label={name ?? color} title={name ?? color} onPointerEnter={() => props.onHover?.(color)} onFocus={() => props.onHover?.(color)} onPointerLeave={end} onBlur={end} onClick={() => apply(color)} />;
  return <span className="wb-color-picker wb-split-button"><button ref={anchor} type="button" className="ribbon-tool" data-command-id={props.commandId} aria-label={props.label} title={props.label} aria-valuetext={mixed ? "混合" : value} style={{ borderBottomWidth: 3, borderBottomStyle: mixed ? "dashed" : "solid", borderBottomColor: mixed ? "#777777" : value }} disabled={props.disabled} onPointerDown={event => event.preventDefault()} onMouseDown={event => event.preventDefault()} onClick={() => props.split ? apply(recent) : setOpen(!open)}><OfficeIcon name={props.highlight ? "highlight" : props.fill ? "fill" : "palette"} size={15} /><span>{props.label}</span></button><button type="button" className="ribbon-tool" data-command-id={props.commandId} aria-label={"展开" + props.label} title={"展开" + props.label} aria-haspopup="menu" aria-expanded={open} disabled={props.disabled} onPointerDown={event => event.preventDefault()} onMouseDown={event => event.preventDefault()} onClick={() => setOpen(!open)}>▾</button>{open && <OfficeMenu open anchorRef={anchor} onClose={close} label={props.label} className="wb-color-menu" focusFirst={false}><button type="button" role="menuitem" onClick={() => apply(props.fill || props.highlight ? "transparent" : "#000000")}>{props.fill ? "无填充" : props.highlight ? "无颜色" : "自动"}</button>{props.highlight ? <div className="wb-highlight-grid">{wordHighlightColors.map(([color, name]) => swatch(color, name))}</div> : <><div>主题颜色</div><div className="wb-color-grid">{colors.slice(0, 10).map(color => swatch(color))}{[0, 1, 2, 3, 4].flatMap(row => colors.slice(0, 10).map(color => swatch(themeVariation(color, row), "主题 " + color + " " + (row + 1))))}</div><div>标准色</div><div className="wb-color-grid">{standardColors.map(color => swatch(color))}</div><div className="wb-custom-color"><input type="text" aria-label="自定义颜色" value={custom} onChange={event => setCustom(event.currentTarget.value)} /><input type="color" aria-label="选择自定义颜色" value={/^#[0-9a-f]{6}$/i.test(custom) ? custom : "#000000"} onChange={event => setCustom(event.currentTarget.value)} /><button type="button" disabled={!/^#[0-9a-f]{6}$/i.test(custom)} onClick={() => apply(custom)}>应用</button></div></>}</OfficeMenu>}</span>;
}
