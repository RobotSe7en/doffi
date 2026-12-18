import { ownedViewStyle, ownViewStyle } from "./view-nodes.js";
import { parseFastCssColor } from "./drawing/color.js";

// Word simulates bold on single-weight faces by stroking the existing outline
// and reserving about 2% of an em per glyph. Measure in the face's units so
// rounding happens before tracking, including for compressed/expanded text.
interface SyntheticFace {
  readonly units: number;
  readonly stroke: string;
}

const profiles = new Map<string, SyntheticFace>();
function register(units: number, stroke: string, families: readonly string[]): void {
  const face = { units, stroke };
  for (const family of families) profiles.set(family.toLowerCase(), face);
}

// 96 dpi Mac Word samples. The px term compensates for the different coverage
// of small outlines in Blink. Large display sizes use a proportional stroke.
const fine = "max(0.0234em, calc(0.017em + 0.32px), min(0.047em, 0.615px))";
const standard = "min(0.042em, max(0.0226em, calc(0.016em + 0.34px), min(0.046em, 0.58px)))";
const heavy = "min(0.04em, max(0.021em, calc(0.014em + 0.36px), min(0.042em, 0.56px)))";
register(256, fine, ["SimSun", "宋体", "NSimSun", "新宋体", "FangSong", "仿宋", "FangSong_GB2312", "仿宋_GB2312"]);
register(256, standard, ["SimHei", "黑体", "KaiTi", "楷体", "SimKai", "KaiTi_GB2312", "楷体_GB2312"]);
register(2048, standard, [
  "DengXian Light", "等线 Light", "Microsoft YaHei Light", "微软雅黑 Light",
  "Microsoft YaHei UI Light", "微软雅黑 UI Light", "Hei", "Kai", "Aptos Light",
  "Symbol", "Wingdings 3", "Webdings",
]);
register(2048, heavy, ["Calibri Light"]);
register(2048, "max(0.023em, calc(0.014em + 0.41px), min(0.055em, 0.69px))", ["Wingdings", "Wingdings 2"]);
register(1000, fine, ["STSong", "华文宋体", "STFangsong", "华文仿宋"]);
register(1000, standard, [
  "STHeiti", "华文黑体", "STKaiti", "华文楷体", "STZhongsong", "华文中宋",
  "STXinwei", "华文新魏", "STXingkai", "华文行楷", "STLiti", "华文隶书",
  "Baoli SC", "Baoli TC", "BiauKaiTC", "BiauKaiHK", "Libian TC", "Libian SC",
  "Wawati SC", "Weibei SC", "Wawati TC", "Weibei TC", "LiSong Pro", "LiHei Pro", "Yuppy TC", "Yuppy SC",
]);
register(1000, heavy, ["STHupo", "华文琥珀"]);
register(2048, standard, [
  "Colonna MT", "Arabic Typesetting", "Segoe UI Symbol",
  "AppleGothic", "AppleMyungjo", "GungSeo", "PCMyungjo", "Osaka", "BM Kirang Haerang", "BIZ UDMincho",
  "Al Tarikh", "Beirut", "Diwan Kufi", "Diwan Thuluth", "Farisi", "Gurmukhi MT", "Mishafi Gold", "Sana", "Waseem",
  "Andale Mono", "Apple Chancery", "Apple Symbols", "Arial Rounded MT Bold", "Arial Unicode MS",
  "Ayuthaya", "BM Dohyeon", "BM Hanna 11yrs Old", "BM Hanna Air", "BM Hanna Pro", "BM Jua",
  "BM Yeonsung", "Bodoni Ornaments", "Bradley Hand", "Brush Script MT", "Chalkduster",
  "DIN Alternate", "DIN Condensed", "Geneva", "HeadLineA", "Herculanum", "Impact",
  "Khmer Sangam MN", "Krungthep", "Lao Sangam MN", "Luminari", "Microsoft Sans Serif",
  "Monaco", "Nanum Brush Script", "Nanum Pen Script", "Papyrus", "PilGi", "Plantagenet Cherokee",
  "PT Serif Caption", "Sathu", "Silom", "Skia", "STIX Two Math", "Zapfino", "Toppan Bunkyu Mincho",
]);

register(1000, "calc(0.012em + 0.28px)", ["Academy Engraved LET"]);
register(1000, "max(0.006em, calc(0.005em + 0.23px))", ["Trattatello"]);

// In Mac Word these particular system families use the normal or medium face
// plus a stroke even though CoreText offers a heavier weight to the browser.
const systemBaseWeights = new Map([
  ["avenir-roman", "400"], ["tsukushi a round gothic", "400"], ["tsukushi b round gothic", "400"], ["spot mono", "400"], ["comic sans ms", "400"],
  ["jetbrainsmononl nerd font propo", "500"],
]);

const defaultFace: SyntheticFace = { units: 2048, stroke: standard };
const fallbackSizes = { arabic: "1.12em", latin: "0.78em", symbols: "1.08em" };
const familyKey = (stack: string): string =>
  stack.split(",", 1)[0]!.trim().replace(/^["']|["']$/g, "").toLowerCase();

// Mac's optical edge boost fills the counters of light CJK glyphs. Use
// relative luminance of the resolved ink, including inherited/theme colors.
function lightInk(color: string): boolean {
  const rgb = parseFastCssColor(color);
  if (!rgb) return false;
  const linear = (c: number) => c <= 10 ? c / 3294.6 : ((c / 255 + 0.055) / 1.055) ** 2.4;
  return 0.2126 * linear(rgb.r) + 0.7152 * linear(rgb.g) + 0.0722 * linear(rgb.b) > 0.5;
}

// Use the host's actual font registrations ahead of the system family table.
// In particular a real bold or variable face must never get a second outline.
function registeredWeights(document: Document): Map<string, number> {
  const weights = new Map<string, number>();
  document.fonts?.forEach((face) => {
    if (face.status !== "loaded") return;
    const key = familyKey(face.family);
    const weight = face.weight === "bold" ? 700 : Number(face.weight.split(/\s+/).pop()) || 400;
    weights.set(key, Math.max(weights.get(key) ?? 0, weight));
  });
  return weights;
}

export function wordBoldProjection(document: Document, balance: boolean) {
  let weights: Map<string, number> | undefined;
  const mac = document.defaultView?.navigator.platform.startsWith("Mac");
  const pending: {
    node: HTMLElement;
    stroke: string | undefined;
    screenStroke: string;
    lightCjk: boolean;
    spacing: string | undefined;
    baseWeight: string | undefined;
    adjust: "bitmap" | keyof typeof fallbackSizes | undefined;
  }[] = [];
  return {
    measure(node: HTMLElement, css: CSSStyleDeclaration): void {
      if (Number(css.fontWeight) < 600 || parseFloat(css.webkitTextStrokeWidth) > 0 ||
          ownedViewStyle(node, "-webkit-font-smoothing")) return;
      const family = familyKey(css.fontFamily);
      const weight = (weights ??= registeredWeights(document)).get(family);
      const system = weight === undefined && mac && node.hasAttribute("data-sdk-word-script-view");
      const baseWeight = system ? systemBaseWeights.get(family) : undefined;
      // Mac Word prints Arabic Typesetting and Segoe UI Symbol for these
      // roles. Normalize the system outlines only if that preferred
      // face could not be resolved. Never scale an authored webfont.
      const symbols = system && family === "zapfdingbatsitc" && node.dataset.wordScript === "hAnsi";
      const mishafi = system && family === "mishafi";
      const latin = mishafi && node.dataset.wordScript === "ascii";
      const adjust = system && family === "apple color emoji" ? "bitmap" : symbols ? "symbols" :
        mishafi && node.dataset.wordScript === "cs" ? "arabic" : latin ? "latin" : undefined;
      const face = latin || (weight !== undefined && weight >= 600) ? undefined :
        profiles.get(family) ?? (weight !== undefined || baseWeight || adjust ? defaultFace : undefined);
      const width = Number(css.getPropertyValue("--word-run-native-w")) / 100;
      const scale = width >= 0.01 && width <= 6 ? width : 1;
      const tracking = parseFloat(css.letterSpacing) || 0;
      const double = balance && (node.dataset.wordScript === "eastAsia" ||
        (!node.dataset.wordScript && /[\u2e80-\uffef]|\p{Script=Han}/u.test(node.textContent ?? "")));
      let spacing: string | undefined;
      if (face) {
        const units = face.units;
        const base = Math.floor(scale * units / 2) * 2;
        const advance = Math.round(base * (1 + Math.round(units * 0.02) / units)) / units;
        spacing = `calc(${advance / scale - 1}em + ${tracking * (double ? 2 : 1) / scale}px)`;
      } else if (tracking && (scale !== 1 || double)) {
        spacing = tracking * (double ? 2 : 1) / scale + "px";
      }
      const stroke = symbols ? "max(0.044em, calc(0.034em + 0.31px))" : face?.stroke;
      let screenStroke = "--sdk-word-mac-stroke";
      if (face?.units === 256 && !/^(?:KaiTi|楷体|SimKai|FangSong|仿宋)/i.test(family))
        screenStroke = "--sdk-word-mac-cjk-stroke";
      else if (system && (family === "academy engraved let" || family === "zapfino"))
        screenStroke = "--sdk-word-mac-display-stroke";
      const lightCjk = !!mac && node.dataset.wordScript === "eastAsia" && lightInk(css.color);
      pending.push({ node, stroke, spacing, baseWeight, adjust, screenStroke, lightCjk });
    },
    apply(): void {
      for (const { node, stroke, spacing, baseWeight, adjust, screenStroke, lightCjk } of pending) {
        if (adjust === "bitmap") {
          // Apple bitmap strikes otherwise grow to 1.25 em at small sizes.
          ownViewStyle(node, "font-size-adjust");
          node.style.setProperty("font-size-adjust", "ch-width 1");
        } else if (adjust) {
          ownViewStyle(node, "font-size");
          node.style.fontSize = fallbackSizes[adjust];
        }
        if (baseWeight) {
          ownViewStyle(node, "font-weight");
          node.style.fontWeight = baseWeight;
        }
        if (stroke) {
          ownViewStyle(node, "font-synthesis-weight", "-webkit-text-stroke-width", "-webkit-font-smoothing");
          node.style.setProperty("-webkit-font-smoothing", lightCjk ? "var(--sdk-word-light-smoothing, auto)" : "auto");
          node.style.setProperty("font-synthesis-weight", "none");
          node.style.webkitTextStrokeWidth = lightCjk
            ? `var(--sdk-word-light-stroke, var(--sdk-word-hidpi-stroke, ${stroke}))`
            : adjust === "symbols"
            ? `var(--sdk-word-mac-symbol-stroke, ${stroke})`
            : `calc(var(--sdk-word-hidpi-stroke, ${stroke}) + var(${screenStroke}, 0px))`;
        } else {
          // Keep true bold in the chosen font. Only Mac's live low-density
          // screen needs the optical edge adjustment. Print uses the face alone.
          ownViewStyle(node, "-webkit-font-smoothing", "-webkit-text-stroke-width");
          node.style.setProperty("-webkit-font-smoothing", lightCjk ? "antialiased" : "var(--sdk-word-mac-smoothing, antialiased)");
          node.style.webkitTextStrokeWidth = lightCjk ? "0px" : adjust === "latin"
            ? "calc(0.2px + var(--sdk-word-mac-stroke, 0px))" : "var(--sdk-word-mac-edge, 0px)";
        }
        if (spacing !== undefined) {
          ownViewStyle(node, "letter-spacing");
          node.style.letterSpacing = spacing;
        }
      }
    },
  };
}
