import { useRef, useState } from "react";
import type { ReactElement } from "react";
import { SourceStyleResolver, DEFAULT_DOCUMENT_READ_LIMITS } from "@doffi/core";
import type { WordNumberingInput, WordNumberLevel } from "@doffi/core";
import { OfficeDockedPane } from "../OfficeDockedPane.js";
import { createWorkbenchId } from "../contracts.js";
import { WordField, WordFlag, wordOptions } from "./WordFields.js";
import type { WordWorkbenchRuntime } from "./WordWorkbench.js";
type Level = NonNullable<WordNumberingInput["levels"]>[number];
export interface WordListPaneProps {
  readonly runtime: WordWorkbenchRuntime;
}
export function WordListPane({ runtime: r }: WordListPaneProps): ReactElement {
  const e = r.editor,
    styles = e.session.getStyles(),
    definitions = styles.word.metadata.word!.numbering,
    selected = useRef(
      definitions.find((d) => d.numberingId === r.state.selection?.numberingId),
    ).current,
    resolver = useRef(
      new SourceStyleResolver([styles.themeCss], DEFAULT_DOCUMENT_READ_LIMITS),
    ).current;
  const readLevel = (value: WordNumberLevel): Level => {
    const css = resolver.classStyle(value.cssClass);
    return {
      ...value,
      indent: parseFloat(css["margin-left"] ?? "") || 0,
      hanging: -(parseFloat(css["text-indent"] ?? "") || 0),
      font: (css["font-family"] ?? "").replace(/^["']|["']$/g, ""),
      pictureBullet: !!value.pictureBulletAssetPath,
    } as Level;
  };
  const baseLevels = (): Level[] =>
    Array.from({ length: 9 }, (_, level) => ({
      level,
      start: 1,
      format: "decimal",
      text: `%${level + 1}.`,
      suffix: "tab",
      indent: (level + 1) * 18,
      hanging: 18,
    }));
  const [levels, setLevels] = useState<Level[]>(() => {
      const values = baseLevels();
      for (const level of selected?.levels ?? [])
        values[level.level] = readLevel(level);
      return values;
    }),
    [active, setActive] = useState(
      Math.max(0, Math.min(8, r.state.selection?.listLevel ?? 0)),
    ),
    [existing, setExisting] = useState(selected?.numberingId ?? ""),
    [includeFollowing, setIncludeFollowing] = useState(true),
    images = useRef(
      new Map<number, { bytes: Uint8Array; mimeType?: string }>(),
    ),
    value = levels[active]!;
  const update = (patch: Partial<Level>): void =>
    setLevels((previous) =>
      previous.map((value, i) =>
        i === active ? { ...value, ...patch } : value,
      ),
    );
  const clearImage = (): void => {
    images.current.delete(active);
    setLevels((previous) =>
      previous.map((value, i) => {
        if (i !== active) return value;
        const next = { ...value };
        for (const key of [
          "pictureBullet",
          "pictureBulletAssetPath",
          "pictureBulletWidthPt",
          "pictureBulletHeightPt",
        ] as const)
          delete (next as Record<string, unknown>)[key];
        return next;
      }),
    );
  };
  const setImage = (at: number, bytes: Uint8Array, mimeType: string): void => {
    images.current.set(at, { bytes, mimeType });
    setLevels((previous) =>
      previous.map((value, i) =>
        i === at
          ? { ...value, format: "bullet", text: "•", pictureBullet: true }
          : value,
      ),
    );
  };
  const builtin = async (id: number): Promise<void> => {
    const at = active,
      canvas = r.hostElement.ownerDocument.createElement("canvas");
    canvas.width = canvas.height = 32;
    const ctx = canvas.getContext("2d")!;
    ctx.fillStyle = ["#185abd", "#107c41", "#e6a800", "#c55a11"][id]!;
    ctx.strokeStyle = ctx.fillStyle;
    ctx.lineWidth = 4;
    ctx.beginPath();
    if (id === 0) {
      ctx.moveTo(16, 2);
      ctx.lineTo(30, 16);
      ctx.lineTo(16, 30);
      ctx.lineTo(2, 16);
      ctx.closePath();
      ctx.fill();
    } else if (id === 1) {
      ctx.moveTo(5, 17);
      ctx.lineTo(13, 25);
      ctx.lineTo(27, 7);
      ctx.stroke();
    } else if (id === 2) {
      for (let n = 0; n < 10; n++) {
        const radius = n % 2 ? 6 : 14,
          angle = (Math.PI * n) / 5 - Math.PI / 2,
          x = 16 + Math.cos(angle) * radius,
          y = 16 + Math.sin(angle) * radius;
        n ? ctx.lineTo(x, y) : ctx.moveTo(x, y);
      }
      ctx.closePath();
      ctx.fill();
    } else {
      ctx.moveTo(4, 10);
      ctx.lineTo(17, 10);
      ctx.lineTo(17, 4);
      ctx.lineTo(29, 16);
      ctx.lineTo(17, 28);
      ctx.lineTo(17, 22);
      ctx.lineTo(4, 22);
      ctx.closePath();
      ctx.fill();
    }
    const blob = await new Promise<Blob>((yes, no) =>
      canvas.toBlob(
        (blob) => (blob ? yes(blob) : no(new Error("无法生成图片项目符号。"))),
        "image/png",
      ),
    );
    if (!r.disposed)
      setImage(at, new Uint8Array(await blob.arrayBuffer()), "image/png");
  };
  const button = (
    label: string,
    work: () => Promise<unknown>,
  ): ReactElement => (
    <button
      type="button"
      onClick={() => void r.run(work).catch((error) => r.report(error))}
    >
      {label}
    </button>
  );
  const apply = async (restart: boolean): Promise<void> => {
    const id =
      restart || !existing ? "word-list-" + createWorkbenchId() : existing;
    await e.session.defineWordNumbering(
      { numberingId: id, levels },
      images.current,
      await e.commands.paragraphTargets(),
      active,
      { includeFollowingGroup: includeFollowing },
    );
  };
  return (
    <OfficeDockedPane
      open
      title="项目符号和编号"
      ariaLabel="列表设置"
      width="350px"
      onClose={() => {
        r.pane = null;
        r.refresh();
      }}
      restoreFocus={() => {
        e.canvas.stage.focus({ preventScroll: true });
        e.input.restore();
      }}
    >
      <div className="dialog-grid">
        <WordField
          label="已有列表"
          value={existing}
          onChange={(id) => {
            setExisting(id);
            images.current.clear();
            const values = baseLevels();
            for (const level of definitions.find((d) => d.numberingId === id)
              ?.levels ?? [])
              values[level.level] = readLevel(level);
            setLevels(values);
            setActive(0);
          }}
        >
          {wordOptions([
            ["", "新建列表"],
            ...definitions.map((d) => [d.numberingId, d.numberingId] as const),
          ])}
        </WordField>
        <WordField
          label="级别"
          value={String(active)}
          onChange={(v) => setActive(Number(v))}
        >
          {wordOptions(
            Array.from(
              { length: 9 },
              (_, n) => [String(n), String(n + 1)] as const,
            ),
          )}
        </WordField>
        <WordField
          label="起始编号"
          type="number"
          min={0}
          max={2147483647}
          step="1"
          value={String(value.start)}
          onChange={(v) => update({ start: Number(v) })}
        />
        <WordField
          label="编号格式"
          value={value.format}
          onChange={(format) => {
            if (format !== "bullet") clearImage();
            update({
              format: format as WordNumberLevel["format"],
              text:
                format === "bullet"
                  ? "•"
                  : format === "none"
                    ? ""
                    : `%${active + 1}.`,
            });
          }}
        >
          {wordOptions([
            ["decimal", "1, 2, 3"],
            ["lowerLetter", "a, b, c"],
            ["upperLetter", "A, B, C"],
            ["lowerRoman", "i, ii, iii"],
            ["upperRoman", "I, II, III"],
            ["bullet", "项目符号"],
            ["none", "无"],
          ])}
        </WordField>
        <WordField
          label="编号文字"
          value={value.text}
          onChange={(text) => update({ text })}
        />
        <WordField
          label="编号之后"
          value={value.suffix}
          onChange={(suffix) =>
            update({ suffix: suffix as WordNumberLevel["suffix"] })
          }
        >
          {wordOptions([
            ["tab", "制表符"],
            ["space", "空格"],
            ["nothing", "无"],
          ])}
        </WordField>
        <WordField
          label="编号字体"
          value={value.font ?? ""}
          onChange={(font) => update({ font })}
        />
        <WordField
          label="文本缩进（磅）"
          type="number"
          min={0}
          max={1000}
          value={String(value.indent ?? 18)}
          onChange={(v) => update({ indent: Number(v) })}
        />
        <WordField
          label="悬挂缩进（磅）"
          type="number"
          min={0}
          max={1000}
          value={String(value.hanging ?? 18)}
          onChange={(v) => update({ hanging: Number(v) })}
        />
        <WordField
          label="关联段落样式"
          value={value.pStyle ?? ""}
          onChange={(pStyle) => {
            if (pStyle) update({ pStyle });
            else
              setLevels((previous) =>
                previous.map((value, i) => {
                  if (i !== active) return value;
                  const next = { ...value };
                  delete (next as { pStyle?: string }).pStyle;
                  return next;
                }),
              );
          }}
        >
          {wordOptions([
            ["", "无"],
            ...styles.word.metadata
              .word!.styles.filter((s) => s.kind === "paragraph")
              .map((s) => [s.styleId, s.name ?? s.styleId] as const),
          ])}
        </WordField>
        <WordFlag
          label="法定编号"
          checked={!!value.isLgl}
          onChange={(isLgl) => update({ isLgl })}
        />
        <WordFlag
          label="包含后续同组列表"
          checked={includeFollowing}
          onChange={setIncludeFollowing}
        />
        <p role="status">
          {value.pictureBulletAssetPath || value.pictureBullet
            ? "当前级别：图片项目符号"
            : "当前级别：未使用图片"}
        </p>
        {button("应用已有列表", () =>
          e.commands.setSelectedList(existing || null, active, {
            includeFollowingGroup: includeFollowing,
          }),
        )}
        {button("继续前一列表", () =>
          e.commands.setSelectedList(
            existing || selected?.numberingId || "doffi-decimal",
            active,
            { continuePrevious: true, includeFollowingGroup: includeFollowing },
          ),
        )}
        {button("保存并应用", () => apply(false))}
        {button("应用并重新编号", () => apply(true))}
        <fieldset className="wide">
          <legend>图片项目符号</legend>
          {["蓝色菱形", "绿色对勾", "金色星标", "橙红箭头"].map((label, i) => (
            <button
              key={label}
              type="button"
              onClick={() => void builtin(i).catch((error) => r.report(error))}
            >
              {label}
            </button>
          ))}
          <button type="button" onClick={clearImage}>
            不使用图片
          </button>
          <button type="button" onClick={clearImage}>
            清除图片项目符号
          </button>
          <label>
            上传 PNG 项目符号
            <input
              type="file"
              aria-label="上传 PNG 项目符号"
              accept="image/png,image/jpeg,image/webp"
              onChange={(event) => {
                const file = event.currentTarget.files?.[0];
                if (file && file.size > 16 * 1024 * 1024) {
                  r.report(new Error("图片项目符号超过16MiB。"));
                  return;
                }
                if (file) {
                  const at = active;
                  void file.arrayBuffer().then(
                    (bytes) => {
                      if (!r.disposed)
                        setImage(at, new Uint8Array(bytes), file.type);
                    },
                    (error) => r.report(error),
                  );
                }
              }}
            />
          </label>
        </fieldset>
      </div>
    </OfficeDockedPane>
  );
}
