import type { ReactElement } from "react";
import { RibbonGroup, RibbonStack, RibbonTool } from "../RibbonPrimitives.js";
import { wordV3TableCells } from "../../editors/word/state.js";
import { OfficeColorMenu } from "../OfficeColorMenu.js";
import { OfficeRibbonCatalog } from "../OfficeRibbonCatalog.js";
import type { RibbonCatalogSection } from "../ribbon-catalog.js";
import type { WordWorkbenchRuntime } from "./WordWorkbench.js";
const layout: readonly RibbonCatalogSection[] = [
  ["表", ["属性", "table", "table-properties"], ["删除表格", "close", "table-delete"]],
  ["绘制", ["绘制表格", "pen", "draw-table"], ["擦除", "eraser", "erase-table"]],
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
    ["拆分表格", "columns", "table-split-table"],
  ],
  [
    "单元格大小",
    {
      stack: [
        ["分布行", "lineSpacing", "table-distribute-rows"],
        ["分布列", "columns", "table-distribute-columns"],
        ["自动调整", "table", "table-autofit"],
      ],
    },
  ],
  ["对齐方式", ["单元格对齐", "left", "table-properties"], ["文字方向", "textDirection", "table-properties"]],
  [
    "数据",
    ["排序", "sort", "table-sort"],
    ["重复标题行", "table", "table-repeat-header"],
    ["转换为文本", "textBox", "table-to-text-dialog"],
    ["公式", "numbering", "table-formula"],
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
      renderCommand={(id, label, icon, large) => label === "单元格对齐" ? <div role="group" aria-label="单元格九宫格对齐" className="wb-word-cell-align-grid">{["top","middle","bottom"].flatMap(vertical=>["left","center","right"].map(horizontal=><button key={vertical+horizontal} type="button" aria-label={vertical+" "+horizontal} disabled={!runtime?.editor.editable||!runtime?.state.inTable} onClick={()=>{const cell=runtime?.state.inTable;if(runtime&&cell)void runtime.run(()=>runtime.editor.session.formatNode({chunkId:cell.chunkId,nodeId:cell.cellNodeId},{"vertical-align":vertical,"text-align":horizontal})).catch(error=>runtime.report(error));}}>{horizontal==="left"?"▤":horizontal==="center"?"≡":"▥"}</button>))}</div> : (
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
export function WordTableDesign({runtime}:{readonly runtime:WordWorkbenchRuntime|null}): ReactElement {
  const current=runtime?.state.inTable,table=current&&runtime?.editor.session.getChunk(current.chunkId)?.nodes.get(current.tableId),mask=Number(table?.properties.lookMask??0x4a0);
  const flagKeys=["firstRow","lastRow","bandedRows","firstColumn","lastColumn","bandedCols"] as const,bits=[0x20,0x40,0x200,0x80,0x100,0x400];
  return (
    <>
      <RibbonGroup title="表格样式选项">
        {[
          ["标题行", "汇总行", "镶边行"],
          ["第一列", "最后一列", "镶边列"],
        ].map((labels, i) => (
          <RibbonStack key={i}>
            {labels.map((label,col) => (
              <label key={label}>
                <input
                  type="checkbox"
                  disabled={!runtime?.editor.editable || !current}
                  checked={flagKeys[i*3+col]!.startsWith("banded") ? !(mask&bits[i*3+col]!) : !!(mask&bits[i*3+col]!)}
                  onChange={event=>{const checked=event.currentTarget.checked;if(runtime&&current)void runtime.run(()=>runtime.editor.session.setTableStyleOptions({chunkId:current.chunkId,nodeId:current.tableId},{[flagKeys[i*3+col]!]:checked})).catch(error=>runtime.report(error));}}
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
              title={label}
              disabled={!runtime?.editor.editable || !current}
              onClick={()=>{if(!runtime||!current||!table)return;const cells=wordV3TableCells(table).cells;void runtime.run(()=>runtime.editor.session.formatNodes(cells.map(cell=>({target:{chunkId:current.chunkId,nodeId:cell.node.nodeId},properties:{"background-color":cell.row===0?header!:cell.row%2?alternate!:"#ffffff",color:cell.row===0&&header!=="#fff"?"#ffffff":"#000000",border:"0.5pt solid "+(inner==="transparent"?"transparent":stroke)}})))).catch(error=>runtime.report(error));}}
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
          commandId="table-properties"
          label="表格属性"
          icon="table"
          large
          {...(runtime?{target:runtime,onError:(error:unknown)=>runtime.report(error)}:{disabled:true})}
        />
      </RibbonGroup>
      <RibbonGroup title="边框与底纹">
        <span className="wb-word-table-shading"><OfficeColorMenu label="单元格底纹" fill disabled={!runtime?.editor.editable||!current} themeColors={runtime?.state.selection?.themeColors??[]} apply={color=>{if(runtime&&current)return runtime.run(()=>runtime.editor.session.formatNode({chunkId:current.chunkId,nodeId:current.cellNodeId},{"background-color":color==="none"?"transparent":color}));return undefined;}} onError={error=>runtime?.report(error)}/></span>
        <button type="button" className="ribbon-tool large" disabled={!runtime?.editor.editable||!current} onClick={()=>{if(runtime&&current)void runtime.run(()=>runtime.editor.session.formatNode({chunkId:current.chunkId,nodeId:current.cellNodeId},{"--word-border-tl2br":"1pt solid #000000"})).catch(error=>runtime.report(error));}}>斜线表头</button>
        <RibbonTool commandId="table-properties" label="边框和底纹" icon="table" large {...(runtime?{target:runtime}:{disabled:true})}/>
      </RibbonGroup>
    </>
  );
}
