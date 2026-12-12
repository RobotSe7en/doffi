import { useState, type ReactElement } from "react";
import { WordDialogFrame } from "./WordParagraphDialogs.js";
import { wordOptions, WordField } from "./WordFields.js";
import { wordParitySection } from "./word-parity-targets.js";
import type { WordWorkbenchRuntime } from "./WordWorkbench.js";

export function WordWatermarkDialog({ runtime: r }: { runtime: WordWorkbenchRuntime }): ReactElement {
  const section = wordParitySection(r),
    session = r.editor.session;
  const [mode, setMode] = useState("text"),
    [text, setText] = useState("草稿"),
    [angle, setAngle] = useState("-45"),
    [width, setWidth] = useState("320"),
    [image, setImage] = useState<File>();
  const submit = async () => {
    if (mode === "none") return session.setWordWatermark(section.sectionId, null);
    const frame = { width: Number(width), rotation: Number(angle) };
    if (mode === "text") return session.setWordWatermark(section.sectionId, { kind: "text", text, ...frame });
    if (!image) throw new Error("请选择图片。");
    return session.setWordWatermark(section.sectionId, {
      kind: "image",
      bytes: new Uint8Array(await image.arrayBuffer()),
      mimeType: image.type,
      ...frame,
    });
  };
  return (
    <WordDialogFrame runtime={r} title="水印" slot="word-watermark" onSubmit={submit}>
      <WordField
        label="水印类型"
        value={mode}
        onChange={(v) => {
          setMode(v);
          setAngle(v === "text" ? "-45" : "0");
        }}
      >
        {wordOptions([
          ["text", "文字水印"],
          ["image", "图片水印"],
          ["none", "删除水印"],
        ])}
      </WordField>
      {mode === "text" && <WordField label="水印文字" value={text} onChange={setText} required />}
      {mode === "image" && (
        <label>
          水印图片
          <input
            aria-label="水印图片"
            type="file"
            required
            accept="image/png,image/jpeg,image/gif,image/webp"
            onChange={(event) => setImage(event.currentTarget.files?.[0])}
          />
        </label>
      )}
      {mode !== "none" && (
        <>
          <WordField
            label="水印宽度 (pt)"
            type="number"
            min={1}
            max={10000}
            value={width}
            onChange={setWidth}
            required
          />
          <WordField
            label="旋转角度 (°)"
            type="number"
            min={-360}
            max={360}
            value={angle}
            onChange={setAngle}
            required
          />
        </>
      )}
      <p>应用于本节及与本节链接的页眉。</p>
    </WordDialogFrame>
  );
}
