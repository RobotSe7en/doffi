import { useRef, useState } from "react";
import { WelcomeScreen } from "./WelcomeScreen.js";
import { WordV3Playground } from "./WordV3Playground.js";
import { WorkbookV3Playground } from "./WorkbookV3Playground.js";
import { PresentationV3Playground } from "./PresentationV3Playground.js";
import type { PlaygroundKind } from "./WelcomeScreen.js";
const sampleNames = {
  Word: "文字与编号.docx",
  Workbook: "一万行工作簿.xlsx",
  Presentation: "多页演示文稿.pptx",
};
const samples = {
  Word: "01-text-numbering.docx",
  Workbook: "xlsx/15-ten-thousand-rows.xlsx",
  Presentation: "pptx/13-multi-slide.pptx",
};
export function App() {
  const input = useRef<HTMLInputElement>(null);
  const [opened, setOpened] = useState<
    { kind: PlaygroundKind; file?: File } | undefined
  >(() => {
    const q = new URLSearchParams(location.search);
    const kind = q.has("word-v3")
      ? "Word"
      : q.has("workbook-v3")
        ? "Workbook"
        : q.has("presentation-v3")
          ? "Presentation"
          : undefined;
    return kind ? { kind } : undefined;
  });
  const [error, setError] = useState(""),
    [busy, setBusy] = useState(false);
  function open(file: File): void {
    const kind = /\.docx$/i.test(file.name)
      ? "Word"
      : /\.xlsx$/i.test(file.name)
        ? "Workbook"
        : /\.pptx$/i.test(file.name)
          ? "Presentation"
          : undefined;
    if (!kind || file.size > 64 * 1024 * 1024) {
      setError("请选择不超过 64 MiB 的 DOCX、XLSX 或 PPTX 文件。");
      return;
    }
    setError("");
    setOpened({ kind, file });
  }
  async function sample(kind: PlaygroundKind): Promise<void> {
    setBusy(true);
    setError("");
    try {
      const response = await fetch(new URL(samples[kind], document.baseURI));
      if (!response.ok) throw new Error("示例文件无法读取。");
      open(new File([await response.arrayBuffer()], sampleNames[kind]));
    } catch (failure) {
      setError(failure instanceof Error ? failure.message : String(failure));
    } finally {
      setBusy(false);
    }
  }
  if (opened) {
    const props = {
      ...(opened.file ? { initialFile: opened.file } : {}),
      onBack: () => setOpened(undefined),
    };
    return opened.kind === "Word" ? (
      <WordV3Playground {...props} />
    ) : opened.kind === "Workbook" ? (
      <WorkbookV3Playground {...props} />
    ) : (
      <PresentationV3Playground {...props} />
    );
  }
  return (
    <>
      <input
        ref={input}
        type="file"
        accept=".docx,.xlsx,.pptx"
        hidden
        aria-label="打开 Office 文件"
        onChange={(event) => {
          const file = event.currentTarget.files?.[0];
          event.currentTarget.value = "";
          if (file) open(file);
        }}
      />
      <nav
        style={{
          position: "absolute",
          top: 20,
          right: 24,
          zIndex: 4,
          display: "flex",
          gap: 16,
        }}
      >
        <a href="?word-v3=1">试用 Word v3</a>
        <a href="?workbook-v3=1">试用 Workbook v3</a>
        <a href="?presentation-v3=1">试用 Presentation v3</a>
      </nav>
      <WelcomeScreen
        busy={busy}
        error={error}
        onNew={(kind) => setOpened({ kind })}
        onSample={(kind) => void sample(kind)}
        onChooseFile={() => input.current?.click()}
        onFile={open}
      />
    </>
  );
}
