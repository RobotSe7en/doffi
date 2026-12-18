import type { PresentationSlideTransition } from "@doffi/core";

interface Plan {
  readonly outgoing: Keyframe[];
  readonly incoming?: Keyframe[];
  readonly incomingOnTop?: boolean;
}
type Point = [number, number];
const polygon = (points: Point[]) => "polygon(" + points.map(([x, y]) => x + "% " + y + "%").join(",") + ")";
const rect = (x: number, y: number, w: number, h: number): Point[] =>
  [[0, 0], [x, y], [x + w, y], [x + w, y + h], [x, y + h], [x, y], [0, 0]];

/** Trace closed subpaths, returning to the same origin between strips.
 * Constant point counts let the compositor interpolate without per-frame DOM. */
function strips(kind: "blinds" | "comb" | "checker" | "randomBar" | "split", horizontal: boolean, inward = false): Plan {
  const count = kind === "split" ? 2 : kind === "randomBar" ? 32 : 8;
  const frame = (t: number) => {
    const points: Point[] = [], size = 100 / count;
    for (let i = 0; i < count; i++) {
      const offset = i * size;
      if (kind === "split") {
        points.push(...rect(0, offset + (inward === (i === 0) ? t * size : 0), 100, (1 - t) * size));
      } else if (kind === "checker" || kind === "comb") {
        const cells = kind === "comb" ? 1 : count;
        for (let j = 0; j < cells; j++) {
          const width = 100 / cells;
          const progress = kind === "comb" ? t : Math.max(0, Math.min(1, t * 2 - ((i + j) % 2)));
          points.push(...rect(j * width + (kind === "comb" && i % 2 ? 0 : width * progress), offset, width * (1 - progress), size));
        }
      } else {
        // A stable shuffle gives the thumbnail, preview and show the same sequence.
        const progress = kind === "blinds" ? t : Math.max(0, Math.min(1, t * count - (i * 13 % count)));
        points.push(...rect(0, offset + size * progress, 100, size * (1 - progress)));
      }
    }
    return { clipPath: polygon(horizontal ? points : points.map(([x, y]) => [y, x])) };
  };
  const steps = kind === "randomBar" ? count : kind === "checker" ? 2 : 1;
  return { outgoing: Array.from({length:steps + 1}, (_, i) => frame(i / steps)) };
}

function travel(page: HTMLElement, x: number, y: number): Keyframe {
  // Clip in page-local coordinates before translating the layer.
  const inset = [-y, x, y, -x].map(v => Math.max(0, v) * 100 + "%").join(" ");
  const scale = page.style.transform === "none" ? "" : page.style.transform;
  return { transform: scale + " translate(" + x * 100 + "%," + y * 100 + "%)", clipPath: "inset(" + inset + ")" };
}

export function transitionPlan(value: PresentationSlideTransition, page: HTMLElement): Plan | undefined {
  const { wipe, effect } = value;
  if (!effect) {
    if (wipe === "none") return;
    const end = wipe === "r" ? "0 0 0 100%" : wipe === "l" ? "0 100% 0 0" : wipe === "d" ? "100% 0 0 0" : "0 0 100% 0";
    return { outgoing: [{ clipPath: "inset(0 0 0 0)" }, { clipPath: "inset(" + end + ")" }] };
  }
  switch (effect.kind) {
    case "fade": case "cut": {
      if (!effect.thruBlk) return effect.kind === "cut" ? undefined : { outgoing: [{ opacity: 1 }, { opacity: 0 }] };
      const black = { filter: "brightness(0)" }, normal = { filter: "brightness(1)" };
      const at = effect.kind === "cut" ? 0 : .5;
      return { outgoing: [{ ...normal, opacity: 1 }, { ...black, opacity: 1, offset: at }, { ...black, opacity: 1 }],
        incoming: [{ ...black, opacity: 0 }, { ...black, opacity: 0, offset: .5 }, { ...black, opacity: 1, offset: .5 },
          { ...normal, opacity: 1, offset: effect.kind === "cut" ? .5 : 1 }], incomingOnTop: true };
    }
    case "push": case "cover": case "pull": {
      const x = effect.dir.includes("l") ? -1 : effect.dir.includes("r") ? 1 : 0;
      const y = effect.dir.includes("u") ? -1 : effect.dir.includes("d") ? 1 : 0;
      const rest = travel(page, 0, 0);
      return { outgoing: [rest, effect.kind === "cover" ? rest : travel(page, x, y)],
        ...(effect.kind !== "pull" ? { incoming: [travel(page, -x, -y), rest], incomingOnTop: true } : {}) };
    }
    case "split": return strips(effect.kind, effect.orient === "horz", effect.dir === "in");
    case "checker": case "blinds": case "comb": case "randomBar": return strips(effect.kind, effect.dir === "horz");
    case "zoom": {
      // Keep the stage's fit transform anchored at the top left.
      const fit = page.style.transform === "none" ? "" : page.style.transform;
      const frames = [0, 1].map(k => ({
        transform: fit + " translate(50%,50%) scale(" + k + ") translate(-50%,-50%)"
      }));
      return effect.dir === "in" ? { outgoing: frames.reverse() } : { outgoing: [{opacity:1},{opacity:1}], incoming: frames, incomingOnTop:true };
    }
    case "circle": case "diamond": case "plus": case "wedge": {
      const shape = (t: number) => {
        const r = t * 100;
        if (effect.kind === "circle") return "circle(" + r + "% at center)";
        if (effect.kind === "diamond") return polygon([[50-r,50],[50,50-r],[50+r,50],[50,50+r]]);
        if (effect.kind === "plus") {
          const a = 50 - r / 2, b = 50 + r / 2;
          return polygon([[a,0],[b,0],[b,a],[100,a],[100,b],[b,b],[b,100],[a,100],[a,b],[0,b],[0,a],[a,a]]);
        }
        const points: Point[] = [[50,50]];
        for (let i = -16; i <= 16; i++) points.push([50 + 80 * Math.sin(i*t*Math.PI/16),50 - 80 * Math.cos(i*t*Math.PI/16)]);
        return polygon(points);
      };
      const steps = effect.kind === "wedge" ? 16 : 1;
      return { outgoing: [{opacity:1},{opacity:1}], incomingOnTop:true,
        incoming: Array.from({length:steps + 1}, (_, i) => ({clipPath:shape(i / steps)})) };
    }
  }
}
