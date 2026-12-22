import { describe, expect, it, vi } from "vitest";
import { ColumnarWorkbookStore } from "../../../packages/core/src/workbook/columnar/columnar-store.js";
import type { WorkbookSharedData } from "../../../packages/core/src/workbook/columnar/types.js";

function store(rows = 1048576): ColumnarWorkbookStore {
  return new ColumnarWorkbookStore({ sheets: [{ sheetId: "s", name: "S", rowCount: rows, columnCount: 16384, tileIds: [], defaultRowHeight: 20, defaultColumnWidth: 64, metadata: { frozen: { rows: 2, columns: 1 }, rowDimensions: [], columnDimensions: [] } }], strings: [""], styles: [null], dateSystem: "1900" } as WorkbookSharedData);
}
describe("Worker-owned axis projections", () => {
  it("reaches the last millionth row without transferring full axis arrays", () => {
    const engine = store(), metrics = engine.querySheetAxisMetrics("s");
    expect(metrics.totalHeight).toBe(1048576 * 20);
    expect(metrics.totalWidth).toBe(16384 * 64);
    expect(engine.queryAxisPosition("s", 1048575, 16383)).toEqual({ top: 1048575 * 20, left: 16383 * 64, height: 20, width: 64 });
    const window = engine.resolveAxisWindow("s", metrics.totalHeight - 200, metrics.totalWidth - 300, 300, 200);
    expect(window.rows).toContain(1048575); expect(window.cols).toContain(16383);
    expect(window.rows.slice(0, 2)).toEqual([0, 1]); expect(window.cols[0]).toBe(0);
    expect(window.rows.length).toBeLessThan(20); expect(window.cols.length).toBeLessThan(10);
  });
  it("skips long zero-size spans and returns precise variable-size offsets", () => {
    const engine = store(100), rows = engine.rowHeights.get("s")!;
    for (let row = 2; row < 95; row++) rows.set(row, 0);
    rows.set(95, 35);
    const window = engine.resolveAxisWindow("s", 0, 0, 100, 90);
    expect(window.rows).toEqual([0, 1, 95, 96]);
    expect(window.rowOffsets).toEqual([0, 20, 40, 75]);
    expect(window.rowHeights).toEqual([20, 20, 35, 20]);
    expect(engine.resolveAxisWindow("s", 0, 0, 0, 0).rows).toEqual([]);
  });
  it("visits fractional row and column boundaries once across frozen and hidden ranges", () => {
    const engine = store(60), rows = engine.rowHeights.get("s")!, columns = engine.columnWidths.get("s")!;
    for (let i = 0; i < 60; i++) {
      rows.set(i, i >= 21 && i < 40 ? 0 : 14 / .75);
      columns.set(i, i >= 21 && i < 40 ? 0 : 16 / .75);
    }
    const visible = Array.from({ length: 60 }, (_, i) => i).filter(i => i < 21 || i >= 40);
    const view = engine.resolveAxisWindow("s", 0, 0, columns.prefix(60), rows.prefix(60));
    expect(view.rows).toEqual(visible);
    expect(view.cols).toEqual(visible);
    expect(view.rowOffsets).toEqual(visible.map(i => rows.prefix(i)));
    expect(view.colOffsets).toEqual(visible.map(i => columns.prefix(i)));
  });
  it("rejects invalid pixels, sheets and coordinates", () => {
    const engine = store(3);
    expect(() => engine.resolveAxisWindow("s", -1, 0, 30, 40)).toThrow();
    expect(() => engine.resolveAxisWindow("s", 0, 0, Infinity, 40)).toThrow();
    expect(() => engine.querySheetAxisMetrics("missing")).toThrow();
    expect(() => engine.queryAxisPosition("s", 3, 0)).toThrow();
  });
});

it("updates implicit axes in place while retaining live sizes, zero widths, measured rows and filters", () => {
  const engine = store(500000), rows = engine.rowHeights.get("s")!, columns = engine.columnWidths.get("s")!, strings = engine.strings, styles = engine.styles;
  engine.setAxisSize("s", "row", 2, 45);
  engine.setAxisSize("s", "column", 2, 120);
  engine.setAxisSize("s", "column", 3, 0);
  engine.setMeasuredRowHeight("s", 4, 30);
  engine.setAxisHidden("s", "row", 5, true);
  engine.setRowFiltered("s", 6, true);
  const visibilityReads = vi.spyOn(engine.hiddenRows.get("s")!, "get");
  engine.setLayoutMetrics(8, 24);
  expect(engine.rowHeights.get("s")).toBe(rows); expect(engine.columnWidths.get("s")).toBe(columns);
  expect(engine.strings).toBe(strings); expect(engine.styles).toBe(styles);
  expect(visibilityReads.mock.calls.length).toBeLessThan(20);
  expect(engine.queryAxisPosition("s", 0, 0)).toMatchObject({height:24,width:64});
  expect(engine.queryAxisPosition("s", 2, 2)).toMatchObject({height:45,width:120});
  expect(engine.queryAxisPosition("s", 4, 3)).toMatchObject({height:30,width:0});
  expect(engine.hiddenColumns.get("s")!.get(3)).toBe(true);
  expect(engine.queryAxisPosition("s", 5, 0).height).toBe(0); expect(engine.queryAxisPosition("s", 6, 0).height).toBe(0);
  engine.setLayoutMetrics(6, 18);
  engine.setAxisSize("s", "column", 7, 1785);
  expect(engine.queryAxisPosition("s", 2, 7)).toMatchObject({height:45,width:1785});
  engine.setAxisHidden("s", "column", 3, false);
  expect(engine.queryAxisPosition("s", 0, 3).width).toBe(64);
  engine.resetAxisSize("s", "row", 2); engine.resetAxisSize("s", "column", 2);
  expect(engine.queryAxisPosition("s", 2, 2)).toMatchObject({height:20,width:64});
});

it("preserves edited dimensions across measurement, history, flush and reopen", async () => {
  const {InMemoryWorkbookChunkStore,createWorkbookKernelSession} = await import("../../../packages/core/src/workbook/columnar/index.js");
  const shared = {sheets:[{sheetId:"s",name:"S",rowCount:10,columnCount:10,tileIds:[],defaultRowHeight:20,defaultColumnWidth:64}],strings:[""],styles:[null],dateSystem:"1900" as const};
  const host = new InMemoryWorkbookChunkStore({formatVersion:2,documentId:"live-axes",kind:"workbook",outline:[],chunkIndex:{},assetIndex:{},versionVector:{}});
  await host.writeStyles({colors:{},fonts:{},styles:{},numbering:{},workbook:{format:"doffi-workbook-chunks",version:1,data:shared}},"");
  const session = createWorkbookKernelSession({actorId:"axes",store:host,clientOptions:{inlineFallback:true}});
  await session.open();
  await session.setAxisSize("s","row",0,45); await session.setAxisSize("s","column",0,120); await session.setAxisSize("s","column",1,0);
  await session.flush(); await session.setLayoutMetrics(8,24);
  expect(await session.queryAxisPosition("s",0,0)).toMatchObject({height:45,width:120});
  expect((await session.queryAxisPosition("s",0,1)).width).toBe(0);
  await session.undo(); expect((await session.queryAxisPosition("s",0,1)).width).toBe(64);
  await session.redo(); await session.setLayoutMetrics(6,18);
  expect((await session.queryAxisPosition("s",0,1)).width).toBe(0);
  await session.setAxisSize("s","column",2,1785); await session.flush();
  const reopened = createWorkbookKernelSession({actorId:"reopen",store:host,clientOptions:{inlineFallback:true}}); await reopened.open();
  expect(await reopened.queryAxisPosition("s",0,0)).toMatchObject({height:45,width:120});
  expect((await reopened.queryAxisPosition("s",0,1)).width).toBe(0);
  expect((await reopened.queryAxisPosition("s",0,2)).width).toBe(1785);
  await reopened.dispose(); await session.dispose();
});

it("reprojects measured font axes without touching tiles, explicit sizes, hidden axes or filters",()=>{
 const shared:WorkbookSharedData={sheets:[{sheetId:"s",name:"S",rowCount:5,columnCount:4,tileIds:[],defaultRowHeight:20,metadata:{defaultColumnWidth:12,defaultColumnWidthUnit:"characters",defaultRowsHidden:false,rowDimensions:[{from:1,to:1,hidden:true},{from:2,to:2,heightPt:30}],columnDimensions:[{from:1,to:1,hidden:true}],frozen:{rows:0,columns:0}}}],strings:[""],styles:[null],dateSystem:"1900",axisSizes:[{sheetId:"s",axis:"column",index:2,pixels:111,opId:{actor:"view",seq:1},clock:1}]};
 const engine=new ColumnarWorkbookStore(shared),tiles=engine.tiles;
 engine.setLayoutMetrics(8.7,24);
 expect(engine.queryAxisPosition("s",0,0)).toEqual({top:0,left:0,width:104,height:24});
 expect(engine.queryAxisPosition("s",1,1)).toMatchObject({height:0,width:0});
 expect(engine.queryAxisPosition("s",2,2)).toMatchObject({top:24,left:104,height:40,width:111});
 expect(engine.tiles).toBe(tiles);expect(engine.shared).toBe(shared);
});

it("skips native column projection when only row metrics change and reprojects once digit width changes", () => {
  let nativeReads=0;
  const shared:WorkbookSharedData={sheets:[{sheetId:"s",name:"S",rowCount:5,columnCount:4,tileIds:[],defaultRowHeight:20,metadata:{defaultColumnWidth:12,defaultColumnWidthUnit:"characters",rowDimensions:[],get columnDimensions(){nativeReads++;return [{from:1,to:1,width:10},{from:3,to:3,width:9,hidden:true}];}}}],strings:[""],styles:[null],dateSystem:"1900"};
  const engine=new ColumnarWorkbookStore(shared),widths=engine.measurementColumnWidths.get("s")!,columns=engine.columnWidths.get("s")!;
  engine.setAxisSize("s","column",2,111);
  const project=vi.spyOn(widths,"setDefaultSize"),write=vi.spyOn(columns,"set");nativeReads=0;
  engine.setLayoutMetrics(7,24);engine.setLayoutMetrics(7,24);
  expect(nativeReads).toBe(0);expect(project).not.toHaveBeenCalled();expect(write).not.toHaveBeenCalled();
  expect(engine.queryAxisPosition("s",0,0)).toMatchObject({width:84,height:24});
  engine.setLayoutMetrics(8,24);
  expect(nativeReads).toBe(1);expect(project).toHaveBeenCalledTimes(1);
  expect(engine.queryAxisPosition("s",0,0)).toMatchObject({width:96,height:24});
  expect(engine.queryAxisPosition("s",0,1).width).toBe(80);
  expect(engine.queryAxisPosition("s",0,2).width).toBe(111);
  expect(engine.queryAxisPosition("s",0,3).width).toBe(0);expect(widths.get(3)).toBe(72);
});

it("uses Normal metrics for automatic rows only, retaining explicit, hidden and manually resized axes", () => {
  const sheet = {sheetId:"auto",name:"A",rowCount:8,columnCount:5,tileIds:[],defaultRowHeight:24,
    metadata:{defaultColumnWidth:10,rowDimensions:[{from:1,to:1,heightPt:9},{from:2,to:2,hidden:true}],columnDimensions:[],frozen:{rows:3,columns:0}}};
  const engine = new ColumnarWorkbookStore({sheets:[sheet,{...sheet,sheetId:"custom",name:"B",metadata:{...sheet.metadata,defaultRowHeightCustom:true}}],
    styles:[null],strings:[""],dateSystem:"1900"});
  engine.setAxisSize("auto","row",4,35);
  engine.setLayoutMetrics(8,18,true);
  const heights = (id:string) => [0,1,2,3,4].map(i=>engine.queryAxisPosition(id,i,0).height);
  expect(heights("auto")).toEqual([18,12,0,18,35]);
  expect(heights("custom")).toEqual([24,12,0,24,24]);
  expect(engine.querySheetAxisMetrics("auto").frozenHeight).toBe(30);
  engine.setMeasuredRowHeight("auto",3,27);
  engine.setLayoutMetrics(8,20,true);
  expect(heights("auto")).toEqual([20,12,0,27,35]);
  engine.setLayoutMetrics(8,20);
  expect(heights("auto")).toEqual([24,12,0,27,35]);
});
