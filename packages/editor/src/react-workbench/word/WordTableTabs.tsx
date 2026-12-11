import type { ReactElement } from "react";
import { RibbonGroup, RibbonStack, RibbonTool } from "../RibbonPrimitives.js";
import { OfficeRibbonCatalog } from "../OfficeRibbonCatalog.js";
import type { RibbonCatalogSection } from "../ribbon-catalog.js";
import type { WordWorkbenchRuntime } from "./WordWorkbench.js";
const layout: readonly RibbonCatalogSection[] = [
  ["表", ["属性", "table"], ["删除表格", "close"]],
  ["绘制", ["绘制表格", "pen"], ["擦除", "eraser"]],
  [
    "行和列",
    {
      stack: [
        ["在上方插入行", "rowBefore", "table-row-before"],
        ["在下方插入行", "rowAfter", "table-row-after"],
        ["删除行", "rowDelete", "table-row-delete"],
      ],
    },
    {
      stack: [
        ["在左侧插入列", "columnBefore", "table-column-before"],
        ["在右侧插入列", "columnAfter", "table-column-after"],
        ["删除列", "columnDelete", "table-column-delete"],
      ],
    },
  ],
  [
    "合并",
    ["合并单元格", "merge", "table-merge"],
    ["拆分单元格", "splitCells", "table-split"],
    ["拆分表格", "columns"],
  ],
  [
    "单元格大小",
    {
      stack: [
        ["分布行", "lineSpacing"],
        ["分布列", "columns"],
        ["自动调整", "table"],
      ],
    },
  ],
  ["对齐方式", ["单元格对齐", "left"], ["文字方向", "textDirection"]],
  [
    "数据",
    ["排序", "sort"],
    ["重复标题行", "table"],
    ["转换为文本", "textBox"],
    ["公式", "numbering"],
  ],
];
export function WordTableLayout({
  runtime,
}: {
  readonly runtime: WordWorkbenchRuntime | null;
}): ReactElement {
  return (
    <OfficeRibbonCatalog
      kind="document"
      tab="表格布局"
      sections={layout}
      renderCommand={(id, label, icon, large) => (
        <RibbonTool
          commandId={id}
          label={label}
          icon={icon}
          large={large}
          {...(runtime
            ? {
                target: runtime,
                onError: (error: unknown) => runtime.report(error),
              }
            : { disabled: true })}
        />
      )}
    />
  );
}
export function WordTableDesign(): ReactElement {
  return (
    <>
      <RibbonGroup title="表格样式选项">
        {[
          ["标题行", "汇总行", "镶边行"],
          ["第一列", "最后一列", "镶边列"],
        ].map((labels, i) => (
          <RibbonStack key={i}>
            {labels.map((label) => (
              <label key={label}>
                <input
                  type="checkbox"
                  disabled
                  checked={label === "标题行" || label === "镶边行"}
                  readOnly
                />
                {label}
              </label>
            ))}
          </RibbonStack>
        ))}
      </RibbonGroup>
      <RibbonGroup title="表格样式">
        <div className="wb-table-style-gallery">
          {[
            ["普通网格", "#fff", "#fff", "#999", "#999"],
            ["蓝色表头", "#2f5496", "#edf2f8", "#8eaadb", "#8eaadb"],
            ["浅色条带", "#4472c4", "#f2f5fb", "#d0d7e5", "#d0d7e5"],
            ["三线表", "#fff", "#fff", "#111", "transparent"],
          ].map(([label, header, alternate, stroke, inner]) => (
            <button
              key={label}
              type="button"
              aria-label={label}
              title="暂不可用"
              disabled
            >
              <svg
                width="46"
                height="30"
                viewBox="0 0 46 30"
                aria-hidden="true"
              >
                <rect
                  x="1"
                  y="1"
                  width="44"
                  height="9"
                  fill={header}
                  stroke={stroke}
                />
                <rect
                  x="1"
                  y="10"
                  width="44"
                  height="9"
                  fill={alternate}
                  stroke={inner}
                />
                <rect
                  x="1"
                  y="19"
                  width="44"
                  height="10"
                  fill="#fff"
                  stroke={inner}
                />
                <path d="M1 1h44M1 29h44" stroke={stroke} />
                {inner !== "transparent" && (
                  <path d="M16 1v28M31 1v28" stroke={inner} strokeWidth=".7" />
                )}
              </svg>
              <small>{label}</small>
            </button>
          ))}
        </div>
        <RibbonTool
          commandId="deferred:table-properties"
          label="表格属性"
          icon="table"
          large
          disabled
        />
      </RibbonGroup>
      <RibbonGroup title="边框与底纹">
        {[
          ["单元格底纹", "fill"],
          ["斜线表头", "table"],
          ["边框和底纹", "table"],
        ].map(([label, icon]) => (
          <RibbonTool
            key={label}
            commandId={"deferred:" + label}
            label={label!}
            icon={icon as "fill" | "table"}
            large
            disabled
          />
        ))}
      </RibbonGroup>
    </>
  );
}
