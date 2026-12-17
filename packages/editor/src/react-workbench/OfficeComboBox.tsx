import { useEffect, useLayoutEffect, useMemo, useRef, useState } from "react";
import type { ReactElement, RefObject } from "react";
import { loadWordWebFonts, resolveWordWebFontPreview } from "@doffi/render";
import type { WordWebFont } from "@doffi/render";
import { CJK_FONTS } from "./font-presets.js";
import { createWorkbenchId } from "./contracts.js";
import { OfficeMenu } from "./OfficeMenu.js";
import type { WorkbenchValues } from "./OfficeColorMenu.js";
export type { WorkbenchValues } from "./OfficeColorMenu.js";
export interface OfficeComboBoxProps {
  readonly label: string;
  readonly value?: string;
  readonly options: WorkbenchValues<string>;
  readonly disabled?: boolean;
  readonly hint?: string;
  readonly placeholder?: string;
  readonly mixed?: boolean;
  readonly onInput?: (value: string) => void;
  readonly inputType?: "text" | "number";
  readonly min?: number | string;
  readonly max?: number | string;
  readonly step?: number | string;
  readonly required?: boolean;
  readonly pattern?: string;
  readonly className?: string;
  readonly commandId?: string;
  readonly commit: (value: string) => void | string | Promise<void | string>;
  readonly section?: (value: string) => string;
  readonly displayValue?: (value: string) => string;
  readonly previewFamily?: (value: string) => string;
  readonly fontPreview?: boolean;
  readonly fonts?: WorkbenchValues<WordWebFont>;
  readonly missingFonts?: WorkbenchValues<string>;
  readonly themeFonts?: WorkbenchValues<string>;
  readonly recentFonts?: WorkbenchValues<string>;
  readonly onHover?: (value: string | null) => void;
  readonly onError?: (error: unknown) => void;
  readonly more?: {
    readonly label: string;
    readonly run: () => void | Promise<unknown>;
  };
  readonly queryLocalFonts?: boolean;
  readonly openRequest?: number;
  readonly inputRef?: RefObject<HTMLInputElement | null>;
  readonly nextField?: RefObject<HTMLInputElement | null>;
  readonly previousField?: RefObject<HTMLInputElement | null>;
}
const useSafeLayoutEffect =
  typeof document === "undefined" ? useEffect : useLayoutEffect;
function values<T>(source: WorkbenchValues<T> | undefined): readonly T[] {
  return typeof source === "function" ? source() : (source ?? []);
}
/** Recreated value arrays should not invalidate the catalog's grouping and sorting. */
function useStableValues<T>(
  source: WorkbenchValues<T> | undefined,
): readonly T[] {
  const next = values(source);
  const stable = useRef(next);
  if (
    stable.current.length !== next.length ||
    !stable.current.every((value, index) => Object.is(value, next[index]))
  ) {
    stable.current = next;
  }
  return stable.current;
}
export function OfficeComboBox(props: OfficeComboBoxProps): ReactElement {
  const [id] = useState(createWorkbenchId),
    input = useRef<HTMLInputElement | null>(null),
    holder = useRef<HTMLSpanElement | null>(null),
    latest = useRef(props),
    epoch = useRef(0),
    transfer = useRef<HTMLInputElement | null>(null),
    dirty = useRef(false),
    mounted = useRef(false),
    [text, setText] = useState(
      props.displayValue?.(props.value ?? "") ?? props.value ?? "",
    ),
    [open, setOpen] = useState(false),
    [filter, setFilter] = useState(""),
    [active, setActive] = useState(-1),
    [error, setError] = useState<string | null>(null),
    [pending, setPending] = useState(false),
    [recent, setRecent] = useState<readonly string[]>([]),
    [local, setLocal] = useState<readonly string[]>([]);
  latest.current = props;
  const end = (): void => {
      epoch.current++;
      latest.current.onHover?.(null);
    },
    close = (): void => {
      end();
      setOpen(false);
      setActive(-1);
    };
  useSafeLayoutEffect(() => {
    if (pending || !transfer.current) return;
    const target = transfer.current;
    transfer.current = null;
    if (!dirty.current) target.focus();
  }, [pending]);
  useSafeLayoutEffect(() => {
    if (!dirty.current)
      setText(props.displayValue?.(props.value ?? "") ?? props.value ?? "");
  }, [props.value, props.displayValue]);
  useEffect(() => {
    if (props.disabled) close();
  }, [props.disabled]);
  useEffect(() => {
    if (props.openRequest) {
      setFilter("");
      setOpen(true);
      input.current?.focus();
      input.current?.select();
    }
  }, [props.openRequest]);
  useEffect(() => {
    mounted.current = true;
    return () => {
      mounted.current = false;
      end();
    };
  }, []);
  const options = useStableValues(props.options),
    theme = useStableValues(props.themeFonts),
    recentGiven = useStableValues(props.recentFonts),
    faces = useStableValues(props.fonts),
    missingGiven = useStableValues(props.missingFonts);
  const catalog = useMemo(() => {
    const missing = new Set(missingGiven.map((value) => value.toLowerCase())),
      font = props.fontPreview || !!props.previewFamily,
      themeSet = new Set(theme.map((value) => value.toLowerCase())),
      recentSet = new Set(
        [...recentGiven, ...recent].map((value) => value.toLowerCase()),
      );
    const all = Array.from(
      new Set([
        ...(font ? [...theme, ...recentGiven, ...recent, ...CJK_FONTS] : []),
        ...options,
        ...local,
      ]),
    );
    const groups = new Map(
      all.map((value) => [
        value,
        props.section?.(value) ??
          (font
            ? themeSet.has(value.toLowerCase())
              ? "主题字体"
              : recentSet.has(value.toLowerCase())
                ? "最近使用的字体"
                : (CJK_FONTS as readonly string[]).some(
                      (cjk) => cjk.toLowerCase() === value.toLowerCase(),
                    )
                  ? "常用中文字体"
                  : "西文与系统字体"
            : ""),
      ]),
    );
    const priority = [
      "主题字体",
      "最近使用的字体",
      "常用中文字体",
      "西文与系统字体",
    ];
    if (font && !props.section)
      all.sort(
        (a, b) =>
          priority.indexOf(groups.get(a)!) - priority.indexOf(groups.get(b)!),
      );
    return { all, groups, faces, missing };
  }, [
    options,
    theme,
    recentGiven,
    faces,
    missingGiven,
    props.fontPreview,
    props.previewFamily,
    props.section,
    recent,
    local,
  ]);
  const choices = catalog.all.filter((value) =>
      value.toLowerCase().includes(filter.toLowerCase()),
    ),
    fonts = catalog.faces,
    missing = catalog.missing;
  const hover = (value: string): void => {
    const generation = ++epoch.current;
    latest.current.onHover?.(value);
    if (!props.fontPreview && !props.previewFamily) return;
    const element = input.current;
    if (!element) return;
    const document = element.ownerDocument;
    document.defaultView!.setTimeout(() => {
      if (generation !== epoch.current) return;
      void loadWordWebFonts(
        document,
        resolveWordWebFontPreview(fonts, props.previewFamily?.(value) ?? value)
          .faces,
      ).then(
        () => {},
        (reason) => {
          if (generation === epoch.current) latest.current.onError?.(reason);
        },
      );
    }, 60);
  };
  const apply = async (raw: string): Promise<void> => {
    if (pending || props.disabled) return;
    close();
    const value = raw.trim();
    setPending(true);
    try {
      const message = await props.commit(value);
      if (!mounted.current) return;
      if (typeof message === "string") {
        setError(message);
        return;
      }
      dirty.current = false;
      setText(props.displayValue?.(value) ?? value);
      setError(null);
      if (props.fontPreview)
        setRecent((previous) =>
          [value, ...previous.filter((item) => item !== value)].slice(0, 12),
        );
    } catch (reason) {
      setError(reason instanceof Error ? reason.message : String(reason));
      props.onError?.(reason);
    } finally {
      if (mounted.current) setPending(false);
    }
  };
  useEffect(() => {
    if (!open || active < 0) return;
    const item = holder.current?.querySelector<HTMLElement>(
        '[id="' + id + "-" + active + '"]',
      ),
      popup = holder.current?.querySelector<HTMLElement>(
        ".wb-combobox-options",
      );
    if (item && popup) {
      const box = item.getBoundingClientRect(),
        viewport = popup.getBoundingClientRect();
      if (box.top < viewport.top) popup.scrollTop -= viewport.top - box.top;
      else if (box.bottom > viewport.bottom)
        popup.scrollTop += box.bottom - viewport.bottom;
    }
  }, [open, active, id]);
  let previous = "";
  return (
    <span
      ref={holder}
      className={"wb-combobox " + (props.className ?? "")}
      aria-disabled={props.disabled || pending}
    >
      <input
        ref={(element) => {
          input.current = element;
          if (props.inputRef) props.inputRef.current = element;
        }}
        type={props.inputType ?? "text"}
        min={props.min}
        max={props.max}
        step={props.step}
        required={props.required}
        pattern={props.pattern}
        role="combobox"
        aria-label={props.label}
        data-mixed={props.mixed ? "true" : undefined}
        aria-valuetext={props.mixed ? "混合" : undefined}
        aria-autocomplete="list"
        aria-expanded={open}
        aria-controls={id}
        aria-activedescendant={active >= 0 ? id + "-" + active : undefined}
        aria-invalid={!!error}
        data-command-id={props.commandId}
        placeholder={props.placeholder ?? (props.mixed ? "混合" : props.label)}
        title={error ?? props.hint ?? props.label}
        disabled={props.disabled || pending}
        value={text}
        onChange={(event) => {
          dirty.current = true;
          props.onInput?.(event.currentTarget.value);
          setError(null);
          setText(event.currentTarget.value);
          setFilter(event.currentTarget.value);
          setActive(-1);
          setOpen(true);
        }}
        onCompositionStart={close}
        onBlur={(event) => {
          end();
          if (
            !event.relatedTarget ||
            !holder.current?.contains(event.relatedTarget as Node)
          ) {
            close();
            if (dirty.current) void apply(text);
          }
        }}
        onKeyDown={(event) => {
          if (event.nativeEvent.isComposing) return;
          if (event.key === "Escape") {
            // Once the list or draft is dismissed, let the native modal
            // receive its normal Escape/cancel interaction.
            if (!open && !dirty.current && !error && event.currentTarget.closest("dialog[open]")) return;
            event.preventDefault();
            event.stopPropagation();
            dirty.current = false;
            setText(
              props.displayValue?.(props.value ?? "") ?? props.value ?? "",
            );
            setError(null);
            close();
            return;
          }
          if (["ArrowDown", "ArrowUp", "Home", "End"].includes(event.key)) {
            if (!open && (event.key === "Home" || event.key === "End")) return;
            event.preventDefault();
            setOpen(true);
            const next =
              event.key === "Home"
                ? 0
                : event.key === "End"
                  ? choices.length - 1
                  : (active +
                      (event.key === "ArrowDown" ? 1 : -1) +
                      choices.length) %
                    choices.length;
            setActive(next);
            if (choices[next]) hover(choices[next]!);
          } else if (event.key === "Tab") {
            // The command may briefly disable both fields and focus the editor.
            // Complete the Tab transfer after its selection has been restored.
            const target = event.shiftKey ? props.previousField : props.nextField;
            if (dirty.current && target?.current) {
              event.preventDefault();
              transfer.current = target.current;
              void apply(text);
            } else if (dirty.current) void apply(text);
            close();
          } else if (event.key === "Enter") {
            event.preventDefault();
            void apply(open && active >= 0 ? (choices[active] ?? text) : text);
          }
        }}
      />
      <button
        type="button"
        aria-label={"展开" + props.label}
        title={"展开" + props.label}
        aria-expanded={open}
        tabIndex={-1}
        disabled={props.disabled || pending}
        onMouseDown={(event) => event.preventDefault()}
        onClick={() => {
          if (open) close();
          else {
            dirty.current = false;
            setText(
              props.displayValue?.(props.value ?? "") ?? props.value ?? "",
            );
            setFilter("");
            setOpen(true);
            input.current?.focus({ preventScroll: true });
          }
        }}
      >
        ⌄
      </button>
      {error && (
        <span role="alert" className="wb-combobox-error">
          {error}
        </span>
      )}
      {open && (
        <OfficeMenu
          open
          anchorRef={holder}
          onClose={close}
          label={props.label + "选项"}
          className="wb-combobox-options"
          focusFirst={false}
        >
          <div role="listbox" id={id} aria-label={props.label + "选项"}>
            {choices.map((value, i) => {
              const section = catalog.groups.get(value) ?? "",
                heading = section && section !== previous;
              previous = section;
              return (
                <span key={value}>
                  {heading && (
                    <div className="wb-option-section" role="presentation">
                      {section}
                    </div>
                  )}
                  <button
                    type="button"
                    role="option"
                    id={id + "-" + i}
                    tabIndex={-1}
                    aria-selected={
                      i === active || (active < 0 && value === props.value)
                    }
                    title={
                      missing.has(value.toLowerCase())
                        ? "字体缺失：" +
                          value +
                          "；预览使用替代字体，源字体名保持不变"
                        : value
                    }
                    aria-label={
                      missing.has(value.toLowerCase())
                        ? value + "（字体缺失）"
                        : value
                    }
                    style={
                      props.fontPreview
                        ? {
                            fontFamily: resolveWordWebFontPreview(
                              fonts,
                              props.previewFamily?.(value) ?? value,
                            ).stack,
                          }
                        : {}
                    }
                    onPointerEnter={() => {
                      setActive(i);
                      hover(value);
                    }}
                    onMouseDown={(event) => event.preventDefault()}
                    onClick={() => void apply(value)}
                  >
                    {value}
                    {missing.has(value.toLowerCase()) && (
                      <span className="wb-font-missing">缺失</span>
                    )}
                  </button>
                </span>
              );
            })}
            {!choices.length && <span>按 Enter 应用输入的{props.label}</span>}
          </div>
          {props.more && (
            <button
              type="button"
              className="wb-combobox-more"
              onClick={() => {
                close();
                void Promise.resolve()
                  .then(() => props.more?.run())
                  .catch(props.onError ?? (() => {}));
              }}
            >
              {props.more.label}
            </button>
          )}
          {props.queryLocalFonts && (
            <button
              type="button"
              className="wb-combobox-more"
              onClick={() => {
                const generation = epoch.current,
                  view = input.current?.ownerDocument.defaultView as
                    | (Window & {
                        queryLocalFonts?: () => Promise<
                          readonly { readonly family: string }[]
                        >;
                      })
                    | null;
                void (async () => {
                  if (!view?.queryLocalFonts)
                    throw new Error("此浏览器不支持本机字体枚举");
                  const permissions = view.navigator.permissions as unknown as
                    | {
                        query(options: {
                          name: string;
                        }): Promise<{ state: string }>;
                      }
                    | undefined;
                  if (permissions) {
                    let state: string | undefined;
                    try {
                      state = (await permissions.query({ name: "local-fonts" }))
                        .state;
                    } catch {}
                    if (state === "denied")
                      throw new Error("本机字体访问权限已被拒绝");
                  }
                  const found = await view.queryLocalFonts.call(view);
                  if (mounted.current && generation === epoch.current)
                    setLocal(
                      Array.from(new Set(found.map((font) => font.family))),
                    );
                })().catch((reason) => {
                  if (mounted.current && generation === epoch.current) {
                    setError(String(reason));
                    props.onError?.(reason);
                  }
                });
              }}
            >
              更多系统字体…
            </button>
          )}
        </OfficeMenu>
      )}
    </span>
  );
}
