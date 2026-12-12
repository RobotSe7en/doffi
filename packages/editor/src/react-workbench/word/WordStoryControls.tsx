import { useState, type ReactElement } from "react";

import { WordFlag, WordField, wordOptions } from "./WordFields.js";
import { WordDialogFrame } from "./WordParagraphDialogs.js";
import type { WordWorkbenchRuntime } from "./WordWorkbench.js";
import { wordParitySection } from "./word-parity-targets.js";

type Props = { runtime: WordWorkbenchRuntime };
const variants = [
  ["default", "常规页"],
  ["first", "首页"],
  ["even", "偶数页"],
] as const;
export type StoryVariant = (typeof variants)[number][0];

export function StoryControls({ runtime: r }: Props): ReactElement {
  const session = r.editor.session,
    section = wordParitySection(r),
    metadata = session.getStyles().word.metadata;
  const kind = r.activeStoryKind ?? "header",
    variant = r.activeStoryVariant,
    key = kind === "header" ? "headers" : "footers";
  const prior = metadata.sections[metadata.sections.indexOf(section) - 1],
    current = section[key]?.[variant];
  const target = { kind, sectionId: section.sectionId, variant };
  const action = (run: () => Promise<unknown>): void => {
    void r.run(run).catch((error) => r.report(error));
  };
  return (
    <>
      <div className="ribbon-stack">
        <WordFlag
          label="首页不同"
          checked={!!section.differentFirstPage}
          onChange={(differentFirstPage) =>
            action(async () => {
              await session.setWordSection(section.sectionId, { differentFirstPage });
              if (!differentFirstPage && variant === "first") await r.openStory(kind, "default");
            })
          }
        />
        <WordFlag
          label="奇偶页不同"
          checked={!!metadata.word?.evenAndOddHeaders}
          onChange={(evenAndOddHeaders) =>
            action(async () => {
              await session.setWordOptions({ evenAndOddHeaders });
              if (!evenAndOddHeaders && variant === "even") await r.openStory(kind, "default");
            })
          }
        />
        <WordFlag
          label="链接到前一节"
          disabled={!prior}
          checked={!!current && current === prior?.[key]?.[variant]}
          onChange={(linked) =>
            action(async () => {
              await session.linkWordStoryToPrevious(target, linked);
              await r.openStory(kind, variant);
            })
          }
        />
      </div>
      <div className="ribbon-stack">
        <WordField
          label="页眉页脚类型"
          value={variant}
          onChange={(value) => action(() => r.openStory(kind, value as StoryVariant))}
        >
          {wordOptions([...variants].map(([id, label]) => [id, label]))}
        </WordField>
        <button type="button" onClick={() => r.openDialog("word-page-number")}>
          页码与位置
        </button>
        <button
          type="button"
          onClick={() =>
            action(async () => {
              await session.removeWordStory(target);
              r.closeStory();
            })
          }
        >
          {kind === "header" ? "删除页眉" : "删除页脚"}
        </button>
      </div>
    </>
  );
}
export function PageNumberDialog({ runtime: r }: Props): ReactElement {
  const section = wordParitySection(r),
    session = r.editor.session;
  const [kind, setKind] = useState(r.activeStoryKind ?? "footer"),
    [variant, setVariant] = useState(r.activeStoryVariant);
  const [field, setField] = useState<"PAGE" | "NUMPAGES" | "none">(r.activeStoryKind ? "none" : "PAGE");
  const [format, setFormat] = useState(section.pageNumberFormat ?? "decimal");
  const [restart, setRestart] = useState(section.pageNumberStart !== undefined),
    [start, setStart] = useState(String(section.pageNumberStart ?? 1));
  const [header, setHeader] = useState(String(section.headerDistance ?? 36)),
    [footer, setFooter] = useState(String(section.footerDistance ?? 36));
  const submit = async (): Promise<void> => {
    const options = {
      sectionId: section.sectionId,
      kind,
      variant,
      format,
      start: restart ? Number(start) : null,
      headerDistance: Number(header),
      footerDistance: Number(footer),
    };
    await session.insertPageNumber({ ...options, field });
  };
  return (
    <WordDialogFrame runtime={r} slot="word-page-number" title="页码与页眉页脚位置" onSubmit={submit}>
      <WordField label="页码位置" value={kind} onChange={(v) => setKind(v as typeof kind)}>
        {wordOptions([
          ["header", "页眉"],
          ["footer", "页脚"],
        ])}
      </WordField>
      <WordField label="应用页面" value={variant} onChange={(v) => setVariant(v as StoryVariant)}>
        {wordOptions([...variants].map(([id, label]) => [id, label]))}
      </WordField>
      <WordField label="页码域" value={field} onChange={(v) => setField(v as typeof field)}>
        {wordOptions([
          ["PAGE", "当前页 PAGE"],
          ["NUMPAGES", "总页数 NUMPAGES"],
          ["none", "仅设置格式与位置"],
        ])}
      </WordField>
      <WordField label="编号格式" value={format} onChange={(v) => setFormat(v as typeof format)}>
        {wordOptions([
          ["decimal", "1, 2, 3"],
          ["upperRoman", "I, II, III"],
          ["lowerRoman", "i, ii, iii"],
          ["upperLetter", "A, B, C"],
          ["lowerLetter", "a, b, c"],
        ])}
      </WordField>
      <WordFlag label="重新编号" checked={restart} onChange={setRestart} />
      {restart && <WordField label="起始页码" type="number" min={0} value={start} onChange={setStart} />}
      <WordField label="页眉顶端距离 (pt)" type="number" min={0} step="any" value={header} onChange={setHeader} />
      <WordField label="页脚底端距离 (pt)" type="number" min={0} step="any" value={footer} onChange={setFooter} />
    </WordDialogFrame>
  );
}
