import { useEffect, useRef } from "react";
import type { ReactElement, ReactNode } from "react";
export interface WordFieldProps {
  readonly label: string;
  readonly value: string;
  readonly onChange: (value: string) => void;
  readonly type?: string;
  readonly min?: number;
  readonly max?: number;
  readonly step?: string;
  readonly mixed?: boolean;
  readonly disabled?: boolean;
  readonly required?: boolean;
  readonly children?: ReactNode;
  readonly size?: number;
  readonly onBlur?: () => void;
}
export function WordField(props: WordFieldProps): ReactElement {
  const attrs = {
    "aria-label": props.label,
    "aria-valuetext": props.mixed ? "混合" : undefined,
    "data-mixed": props.mixed ? "true" : undefined,
    disabled: props.disabled,
    value: props.value,
  };
  return (
    <label>
      {props.label}
      {props.children ? (
        <select
          {...attrs}
          size={props.size}
          onChange={(event) => props.onChange(event.currentTarget.value)}
        >
          {props.mixed && <option value="">混合</option>}
          {props.children}
        </select>
      ) : (
        <input
          {...attrs}
          type={props.type ?? "text"}
          min={props.min}
          max={props.max}
          step={props.step ?? (props.type === "number" ? ".5" : undefined)}
          placeholder={props.mixed ? "混合" : undefined}
          required={props.required}
          onChange={(event) => props.onChange(event.currentTarget.value)}
          onInput={(event) => event.currentTarget.setCustomValidity("")}
          onBlur={props.onBlur}
        />
      )}
    </label>
  );
}
export interface WordFlagProps {
  readonly label: string;
  readonly checked: boolean;
  readonly onChange: (checked: boolean) => void;
  readonly mixed?: boolean;
  readonly disabled?: boolean;
}
export function WordFlag(props: WordFlagProps): ReactElement {
  const ref = useRef<HTMLInputElement | null>(null);
  useEffect(() => {
    if (ref.current) ref.current.indeterminate = !!props.mixed;
  }, [props.mixed]);
  return (
    <label className="office-checkbox-label">
      <input
        ref={ref}
        type="checkbox"
        aria-label={props.label}
        aria-valuetext={props.mixed ? "混合" : undefined}
        checked={props.checked}
        disabled={props.disabled}
        onChange={(event) => props.onChange(event.currentTarget.checked)}
      />
      {props.label}
    </label>
  );
}
export function wordOptions(
  values: readonly (readonly [string, string])[],
): ReactElement[] {
  return values.map(([value, label]) => (
    <option key={value} value={value}>
      {label}
    </option>
  ));
}
