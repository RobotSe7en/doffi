import { useRef, useState, type ReactElement } from "react";
import type { PresentationSlideTransition as Transition } from "@doffi/core";
import { OfficeIcon } from "../icons.js";
import { RibbonGroup, RibbonRow } from "../RibbonPrimitives.js";
import type { PresentationRuntime } from "./presentation-runtime.js";

type Effect = NonNullable<Transition["effect"]>;
const presets: readonly [string, Effect | "none" | "wipe" | undefined][] = [
  ["无", "none"], ["平滑", undefined], ["淡入/淡出", {kind:"fade", thruBlk:false}],
  ["推入", {kind:"push", dir:"u"}], ["擦除", "wipe"], ["分割", {kind:"split", orient:"vert", dir:"out"}],
  ["显示", undefined], ["切入", {kind:"cut", thruBlk:false}], ["随机线条", {kind:"randomBar", dir:"vert"}],
  ["形状", {kind:"circle"}], ["揭开", {kind:"pull", dir:"l"}], ["覆盖", {kind:"cover", dir:"l"}],
  ["棋盘", {kind:"checker", dir:"horz"}], ["百叶窗", {kind:"blinds", dir:"horz"}],
  ["梳理", {kind:"comb", dir:"horz"}], ["缩放", {kind:"zoom", dir:"out"}],
];
const shapes = { circle:"圆形", diamond:"菱形", plus:"十字形", wedge:"楔形" };
const directions = { r:"自左侧", l:"自右侧", d:"自顶部", u:"自底部" };
const diagonals = { ...directions, lu:"自右下角", ru:"自左下角", ld:"自右上角", rd:"自左上角" };
const orientation = { horz:"水平", vert:"垂直" };

function Options({ value, locked, change }: { value: Transition; locked: boolean; change: (patch: Partial<Transition>) => void }) {
  function menu<T extends string>(label: string, items: Record<T,string>, selected: T, patch: (key:T)=>Partial<Transition>) {
    return <label className="wb-transition-options">效果选项
      <select aria-label={label} disabled={locked} value={selected} onChange={e=>change(patch(e.currentTarget.value as T))}>
        {(Object.keys(items) as T[]).map(k=><option key={k} value={k}>{items[k]}</option>)}
      </select>
    </label>;
  }
  const effect = value.effect;
  if (!effect) {
    if (value.wipe === "none") return <button type="button" disabled>效果选项</button>;
    return menu("擦除方向", directions, value.wipe, wipe=>({wipe}));
  }
  switch (effect.kind) {
    case "push": return menu("推入方向", directions, effect.dir, dir=>({effect:{ ...effect, dir }}));
    case "cover": case "pull": return menu("移动方向", diagonals, effect.dir, dir=>({effect:{ ...effect, dir }}));
    case "fade": case "cut": return menu("过渡方式", { direct:"直接", black:"经黑色" }, effect.thruBlk ? "black" : "direct",
      key=>({effect:{...effect,thruBlk:key==="black"}}));
    case "split": return menu("分割方向", { horzin:"上下合拢", horzout:"上下展开", vertin:"左右合拢", vertout:"左右展开" },
      `${effect.orient}${effect.dir}` as const, key=>({effect:{kind:"split",orient:key.startsWith("horz")?"horz":"vert",dir:key.endsWith("in")?"in":"out"}}));
    case "comb": case "blinds": case "randomBar": case "checker":
      return menu("条纹方向", orientation, effect.dir, dir=>({ effect:{...effect,dir} }));
    case "zoom": return menu("缩放方向", { in:"向内",out:"向外" }, effect.dir, dir=>({effect:{kind:"zoom",dir}}));
    default: return menu("形状选项", shapes, effect.kind, kind=>({effect:{kind}}));
  }
}

function Swatch({ kind, dir }: { kind?: string | undefined; dir: string }) {
  const dark = "#5d81b0", light = "#bdd6ee";
  const angle = ({r:0, d:90, l:180, u:-90, lu:225, ru:-45, rd:45, ld:135} as Record<string, number>)[dir] ?? 0;
  return <svg viewBox="0 0 54 36" width="54" height="36" aria-hidden="true">
    <rect x="2" y="1" width="50" height="34" fill={light} stroke="#a7b6c3"/>
    {kind === "fade" || kind === "cut" ? <>
      <rect x="0" y="1" width="39" height="25" fill={dark} opacity={kind==="fade"?.65:1}/>
      <rect x="14" y="10" width="39" height="25" fill={light} stroke="#627e9a" opacity={kind==="fade"?.75:1}/>
    </> : kind === "split" ? <g transform={dir==="horz"?"rotate(90 27 18)":undefined}>
      <path d="M18 2H36V 34H18Z" fill={dark}/><path d="M13 16H7V13L2 18 7 23V20H13Z M41 16H47V13L52 18 47 23V20H41Z" fill="white" stroke="#667d91"/>
    </g> : kind === "circle" ? <circle cx="27" cy="18" r="12" fill={dark}/> :
    kind === "zoom" ? <rect x="14" y="9" width="26" height="18" fill={dark} /> :
    ["blinds","comb","randomBar","checker"].includes(kind ?? "") ?
      Array.from({length:10},(_,i)=><rect key={i} x={2+i*5} y="1" width={kind==="randomBar"?1+(i*7)%4:3} height="34" fill={dark}/>) :
    kind && kind !== "none" ? <g transform={"rotate("+angle+" 27 18)"}>
      <path d="M12 1H27V 35H12Z" fill={dark}/><path d="M18 16H23V13L29 18 23 23V20H18Z" fill="white" stroke="#53687e"/>
    </g> : null}
  </svg>;
}

function Seconds({ value, label, disabled, commit }: { value:number; label:string; disabled:boolean; commit:(ms:number)=>void }) {
  return <input type="number" aria-label={label} min={0} max={4294967.295} step={0.001} disabled={disabled}
    key={value} defaultValue={(value / 1000).toFixed(value % 10 ? 3 : 2)}
    onKeyDown={event=>{
      if (event.key === "Escape") event.currentTarget.value = String(value / 1000);
      if (event.key === "Enter" || event.key === "Escape") event.currentTarget.blur();
    }}
    onBlur={event=>{
      const input = event.currentTarget, ms = Math.round(input.valueAsNumber * 1000);
      if (!Number.isFinite(ms) || !input.validity.valid) input.value = String(value / 1000);
      else if (ms !== value) commit(ms);
    }}/>;
}

export function SlideTransitions({ runtime, disabled }: { runtime: PresentationRuntime | null; disabled: boolean }): ReactElement {
  const stage = runtime?.editor.stage, chunkId = stage?.activeChunkId;
  const current: Transition = stage?.transition ?? { wipe:"none", speed:"fast", advanceOnClick:true };
  const effect = current.effect, kind = effect?.kind ?? (current.wipe === "none" ? "none" : "wipe");
  const locked = disabled || !chunkId, timed = current.advanceAfterMs !== undefined;
  const gallery = useRef<HTMLDivElement>(null);
  const [back, setBack] = useState(false);
  const [custom, setCustom] = useState<string>();
  const duration = current.durationMs ?? (current.speed === "fast" ? 500 : current.speed === "med" ? 750 : 1000);
  function change(patch: Partial<Transition>, all = false) {
    if (!runtime || !stage || !chunkId || locked) return;
    void runtime.run(async () => {
      if (stage.activeChunkId !== chunkId) throw new Error("当前幻灯片已切换，请重新选择切换效果。");
      const session = runtime.editor.session;
      const target = all ? session.getSlides().map(slide => slide.chunkId) : chunkId;
      await session.setSlideTransition(target, { ...stage.transition, ...patch });
    }).catch(runtime.report);
  }
  return <>
    <RibbonGroup title="预览">
      <button type="button" className="wb-transition-action" disabled={kind==="none" || disabled} onClick={()=>stage?.previewTransition()}>
        <OfficeIcon name="slides" size={24}/>预览
      </button>
    </RibbonGroup>
    <RibbonGroup title="切换到此幻灯片">
      <div className="wb-transition-strip">
        <div className="wb-native-command-gallery transition" ref={gallery}
          onScroll={e=>setBack(e.currentTarget.scrollLeft + e.currentTarget.clientWidth >= e.currentTarget.scrollWidth - 1)}>
          {presets.map(([label, preset]) => {
            const id = typeof preset === "string" ? preset : preset?.kind;
            const selected = id === kind || (id === "circle" && kind in shapes);
            const sample = selected ? effect : typeof preset === "object" ? preset : undefined;
            const dir = sample?.kind === "split" ? sample.orient : sample && "dir" in sample ? sample.dir : selected ? current.wipe : "r";
            return <button type="button" key={label} aria-label={label} aria-pressed={selected}
              disabled={locked || !preset} title={preset ? label : label+"（暂不可用）"}
              onClick={()=>{if (preset && !selected) change({ wipe:preset==="wipe"?"r":"none", effect:typeof preset==="object"?preset:undefined });}}>
              <span><Swatch kind={id} dir={dir}/></span><small>{label}</small>
            </button>;
          })}
        </div>
        <button type="button" aria-label={back?"上一组切换":"下一组切换"} onClick={()=>{
          const rail = gallery.current;
          if (rail) rail.scrollLeft = back ? 0 : rail.scrollLeft + rail.clientWidth;
        }}>{back?"‹":"›"}</button>
      </div>
      <Options value={current} locked={locked} change={change}/>
    </RibbonGroup>
    <RibbonGroup title="计时" className="wb-ppt-two-rows wb-transition-time">
      <RibbonRow>
        <label>持续时间
          <select aria-label="持续时间" disabled={locked || kind==="none"} value={current.durationMs !== undefined || (chunkId && custom===chunkId) ? "custom" : current.speed}
            onChange={event=>{
              const key=event.currentTarget.value;
              setCustom(key==="custom" ? chunkId : undefined);
              if (key!=="custom") change({speed:key as Transition["speed"],durationMs:undefined});
            }}>
            <option value="fast">00.50</option><option value="med">00.75</option><option value="slow">01.00</option>
            <option value="custom">自定义</option>
          </select>
        </label>
        {(current.durationMs !== undefined || (chunkId && custom===chunkId)) &&
          <Seconds key={chunkId} label="自定义持续时间（秒）" disabled={locked || kind==="none"} value={duration} commit={durationMs=>change({durationMs})}/>}
        <label><input type="checkbox" disabled={locked} checked={current.advanceOnClick}
          onChange={event => change({ advanceOnClick: event.currentTarget.checked })}/>单击鼠标时</label>
      </RibbonRow>
      <RibbonRow>
        <label>声音<select disabled aria-label="声音"><option>[无声音]</option></select></label>
        <label><input type="checkbox" disabled={locked} checked={timed}
          onChange={e=>change({advanceAfterMs:e.currentTarget.checked ? 0 : undefined})}/>自动换片间隔</label>
        <Seconds key={chunkId} label="自动换片间隔（秒）" disabled={locked || !timed} value={current.advanceAfterMs ?? 0} commit={advanceAfterMs=>change({advanceAfterMs})}/>
      </RibbonRow>
    </RibbonGroup>
    <RibbonGroup title="应用">
      <button type="button" className="wb-transition-action" disabled={locked} onClick={()=>change({},true)}><OfficeIcon name="slides" size={24}/>应用到所有</button>
    </RibbonGroup>
  </>;
}
