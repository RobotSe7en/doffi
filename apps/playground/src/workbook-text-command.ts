import type { DocumentTextCommand, TextFormatState } from "@doffi/editor";

export function workbookTextCommandProperties(
  state: TextFormatState,
  command: DocumentTextCommand,
): Record<string, string> {
  const properties: Record<string, string> = {};
  if (command.type === "toggle") {
    const active = state[command.property] === true;
    properties[
      command.property === "bold"
        ? "font-weight"
        : command.property === "italic"
          ? "font-style"
          : "--office-font-underline"
    ] =
      command.property === "bold"
        ? active
          ? "normal"
          : "bold"
        : command.property === "italic"
          ? active
            ? "normal"
            : "italic"
          : active
            ? "none"
            : "single";
  } else if (command.type === "align") {
    properties["--office-cell-horizontal"] = command.value;
  } else if (command.type === "format") {
    properties[command.property] = command.value;
    if (command.property === "font-family") {
      for (const role of ["ascii", "h-ansi", "east-asia"]) {
        properties["--office-font-" + role] = command.value;
      }
    }
  } else {
    throw new Error("Word 文档命令不能应用到工作簿。");
  }
  return properties;
}
