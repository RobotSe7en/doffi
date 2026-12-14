import { useState, useEffect, useRef, type ReactElement } from "react";
import {
  DocumentError,
  parseWordMath,
  validateWordMath,
  type DeepReadonly,
  type WordMathTree,
  type WordEquationValue,
} from "@doffi/core";
import { previewWordEquation } from "@doffi/render";
import { wordParityPoint } from "./word-parity-targets.js";
import { WordDialogFrame } from "./WordParagraphDialogs.js";
import { WordField, wordOptions } from "./WordFields.js";
import type { WordWorkbenchRuntime } from "./WordWorkbench.js";

const templates = [
  ["分数", "\\frac{a}{b}"],
  ["上下标", "x_{i}^{2}"],
  ["根式", "\\sqrt{x}"],
  ["求和", "\\sum_{i=1}^{n}{i}"],
  ["积分", "\\int_{a}^{b}{x}"],
  ["矩阵", "\\matrix{a&b\\\\c&d}"],
] as const;
export function WordEquationDialog({ runtime: r }: { runtime: WordWorkbenchRuntime }): ReactElement {
  const id = r.equationId,
    session = r.editor.session,
    original = id ? session.getWordEquation(id) : undefined;
  const [linear, setLinear] = useState(""),
    [replace, setReplace] = useState(!original);
  const [text, setText] = useState<Record<string, string>>({}),
    [display, setDisplay] = useState<WordEquationValue["display"]>(original?.display ?? "inline");
  const [alignment, setAlignment] = useState<NonNullable<WordEquationValue["alignment"]>>(
    original?.alignment ?? "center",
  );
  const [family, setFamily] = useState(original?.fontFamily ?? "Cambria Math");
  const [error, setError] = useState("");
  const preview = useRef<HTMLDivElement>(null);
  const current = (): DeepReadonly<WordMathTree> => {
    if (replace || !original) return parseWordMath(linear);
    const tree = {
      rootMathId: original.rootMathId,
      nodes: original.nodes.map((node) =>
        node.kind === "text" ? { ...node, text: text[node.mathId] ?? node.text } : node,
      ),
    };
    validateWordMath(tree);
    return tree;
  };
  useEffect(() => {
    if (!preview.current) return;
    try {
      previewWordEquation(preview.current, { ...current(), nodeId: "preview", display, alignment, fontFamily: family });
      setError("");
    } catch (e) {
      preview.current.replaceChildren();
      setError(e instanceof Error ? e.message : "请检查公式。");
    }
  }, [linear, replace, text, display, alignment, family]);
  const submit = async () => {
    const math = current();
    if (replace && !linear.trim()) throw new DocumentError("InvalidOperation", "请输入公式。");
    const input = { math, display, alignment, fontFamily: family };
    if (id) await session.setWordEquation(id, input);
    else {
      const p = wordParityPoint(r);
      await session.insertWordEquation(p, p.offset, input);
    }
  };
  return (
    <WordDialogFrame
      runtime={r}
      title={id ? "编辑公式" : "插入公式"}
      slot={id ? "edit-equation" : "insert-equation"}
      onSubmit={submit}
    >
      <div
        ref={preview}
        role="img"
        aria-label="公式预览"
        style={{ minHeight: 80, padding: 16, fontSize: "18pt", overflow: "auto" }}
      />
      {error && <p role="alert">{error}</p>}
      {original && (
        <WordField label="编辑方式" value={replace ? "replace" : "edit"} onChange={(v) => setReplace(v === "replace")}>
          {wordOptions([
            ["edit", "编辑现有结构"],
            ["replace", "替换为新公式"],
          ])}
        </WordField>
      )}
      {replace ? (
        <>
          <div role="group" aria-label="公式模板">
            {templates.map(([name, code]) => (
              <button key={name} type="button" onClick={() => setLinear(linear + code)}>
                {name}
              </button>
            ))}
          </div>
          <label>
            线性公式
            <textarea
              required
              aria-label="线性公式"
              value={linear}
              placeholder="x^2 + y^2 = z^2"
              onChange={(e) => setLinear(e.currentTarget.value)}
            />
          </label>
        </>
      ) : (
        <div style={{ maxHeight: "30vh", overflow: "auto" }}>
          {original?.nodes
            .filter((node) => node.kind === "text")
            .map((node, i) => (
              <WordField
                key={node.mathId}
                label={"公式文本 " + (i + 1)}
                value={text[node.mathId] ?? node.text}
                onChange={(v) => setText({ ...text, [node.mathId]: v })}
              />
            ))}
        </div>
      )}
      <WordField label="公式显示" value={display} onChange={(v) => setDisplay(v as typeof display)}>
        {wordOptions([
          ["inline", "行内"],
          ["block", "独立显示"],
        ])}
      </WordField>
      {display === "block" && (
        <WordField label="公式对齐" value={alignment} onChange={(v) => setAlignment(v as typeof alignment)}>
          {wordOptions([
            ["left", "左对齐"],
            ["center", "居中"],
            ["right", "右对齐"],
            ["centerGroup", "公式组居中"],
          ])}
        </WordField>
      )}
      <WordField label="公式字体" value={family} onChange={setFamily} required />
    </WordDialogFrame>
  );
}
