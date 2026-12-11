import type { ReactElement, RefObject } from "react";
/** File bytes and example selection belong to the Playground host. */
export interface V3HostControlsProps {
  readonly fileInputRef: RefObject<HTMLInputElement | null>;
  readonly kind: "Word" | "Workbook" | "Presentation";
  readonly extension: "docx" | "xlsx" | "pptx";
  readonly exampleLabel: string;
  readonly examples: readonly (readonly [string, string])[];
  readonly busy: boolean;
  readonly onFile: (file: File) => void;
  readonly onExample: (path: string) => void;
}
export function V3HostFileInput(props: Pick<V3HostControlsProps, "fileInputRef" | "kind" | "extension" | "busy" | "onFile">): ReactElement {
  return <input ref={props.fileInputRef} type="file" accept={"." + props.extension}
    disabled={props.busy} aria-label={`${props.kind} v3 打开 ${props.extension.toUpperCase()}`} hidden
    onChange={event => { const file = event.currentTarget.files?.[0]; event.currentTarget.value = ""; if (file) props.onFile(file); }} />;
}
export function V3HostControls(props: V3HostControlsProps): ReactElement {
  return (
    <div
      className="v3-host-controls"
      style={{
        display: "flex",
        gap: 5,
        alignItems: "center",
        minWidth: 0,
        flexWrap: "wrap",
      }}
    >
      <button type="button" className="v3-host-open" disabled={props.busy} onClick={() => props.fileInputRef.current?.click()}>
        打开 {props.extension.toUpperCase()}
      </button>
      <select
        aria-label={props.exampleLabel}
        disabled={props.busy}
        defaultValue=""
        style={{ maxWidth: 140 }}
        onChange={(event) => {
          const path = event.currentTarget.value;
          event.currentTarget.value = "";
          if (path) props.onExample(path);
        }}
      >
        <option value="">示例文档</option>
        {props.examples.map(([path, label]) => (
          <option key={path} value={path}>
            {label}
          </option>
        ))}
      </select>
    </div>
  );
}
