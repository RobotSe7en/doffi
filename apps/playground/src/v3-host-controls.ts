/** File I/O belongs to the Playground host. The SDK owns the workbench. */
export interface V3HostControlsOptions {
  readonly kind: "Word" | "Workbook" | "Presentation";
  readonly extension: "docx" | "xlsx" | "pptx";
  readonly exampleLabel: string;
  readonly examples: readonly (readonly [string, string])[];
  readonly busy: boolean;
  readonly onFile: (file: File) => void;
  readonly onExample: (path: string) => void;
  readonly onInput: (input: HTMLInputElement) => void;
}
export function createV3HostControls(options: V3HostControlsOptions): HTMLElement {
  const element = document.createElement("div"), label = document.createElement("label"), input = document.createElement("input"), examples = document.createElement("select");
  element.style.cssText = "display:flex;gap:5px;align-items:center;min-width:0;flex-wrap:wrap";
  label.textContent = "打开 " + options.extension.toUpperCase(); label.style.cursor = "pointer";
  input.type = "file"; input.accept = "." + options.extension; input.disabled = options.busy; input.setAttribute("aria-label", `${options.kind} v3 打开 ${options.extension.toUpperCase()}`); input.style.display = "none";
  input.addEventListener("change", () => { const file = input.files?.[0]; input.value = ""; if (file) options.onFile(file); }); label.append(input); options.onInput(input);
  examples.setAttribute("aria-label", options.exampleLabel); examples.disabled = options.busy; examples.style.maxWidth = "140px";
  const empty = document.createElement("option"); empty.value = ""; empty.textContent = "示例文档"; examples.append(empty);
  for (const [path, title] of options.examples) { const option = document.createElement("option"); option.value = path; option.textContent = title; examples.append(option); }
  examples.addEventListener("change", () => { const path = examples.value; examples.value = ""; if (path) options.onExample(path); }); element.append(label, examples); return element;
}
