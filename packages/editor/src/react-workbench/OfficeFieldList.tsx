import type { ReactElement, RefObject } from "react";
import type { OfficeComboBoxProps } from "./OfficeComboBox.js";
import { OfficeComboBox } from "./OfficeComboBox.js";
export interface OfficeFieldListProps extends Pick<
  OfficeComboBoxProps,
  | "placeholder"
  | "mixed"
  | "inputType"
  | "min"
  | "max"
  | "step"
  | "required"
  | "pattern"
> {
  readonly label: string;
  readonly displayLabel?: string;
  readonly values: readonly string[];
  readonly value: string;
  readonly onChange: (value: string) => void;
  readonly inputRef?: RefObject<HTMLInputElement | null>;
  readonly disabled?: boolean;
  readonly fontPreview?: boolean;
}
export function OfficeFieldList(props: OfficeFieldListProps): ReactElement {
  return (
    <label>
      {props.displayLabel ?? props.label}
      <OfficeComboBox
        {...props}
        onInput={props.onChange}
        label={props.label}
        options={props.values}
        value={props.value}
        commit={props.onChange}
        className="wb-field-list"
        {...(props.inputRef ? { inputRef: props.inputRef } : {})}
        {...(props.disabled === undefined ? {} : { disabled: props.disabled })}
        {...(props.fontPreview === undefined
          ? {}
          : { fontPreview: props.fontPreview })}
      />
    </label>
  );
}
