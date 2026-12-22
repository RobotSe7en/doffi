import { z } from "zod";
import { DocumentError } from "../errors.js";
import { PresentationChartSchema } from "../contracts/presentation.js";

const opacity = z.number().min(0).max(1);
const paint = z.string().regex(/^#[a-fA-F0-9]{6}$|^theme:(?:accent[1-6]|lt[12]|dk[12]|hlink|folHlink)$/);
const stroke = z.strictObject({
  color: paint,
  width: z.number().min(0).max(1584),
  opacity: opacity.optional(),
  dash: z
    .enum([
      "solid",
      "dot",
      "dash",
      "lgDash",
      "dashDot",
      "lgDashDot",
      "lgDashDotDot",
      "sysDash",
      "sysDot",
      "sysDashDot",
    ])
    .optional(),
});
const dimension = z.number().positive().max(100000);
const fill = z.discriminatedUnion("kind", [
  z.strictObject({ kind: z.literal("solid"), color: paint, opacity: opacity.optional() }),
  z.strictObject({
    kind: z.literal("gradient"),
    angle: z.number(),
    stops: z
      .array(z.strictObject({ position: opacity, color: paint, opacity: opacity.optional() }))
      .min(2)
      .max(64),
  }),
  z.strictObject({ kind: z.literal("none") }),
]);
const direction = z.enum(["horizontal", "vertical", "vertical270"]);
export const layout = z.strictObject({
  direction: direction.nullable().optional(),
  columns: z.number().int().min(1).max(16).nullable().optional(),
  columnSpacing: z.number().min(0).max(10000).nullable().optional(),
});
export const list = z.strictObject({
  bullet: z
    .string()
    .regex(/^.[\uFE0F]?$/u)
    .optional(),
  numbering: z
    .enum([
      "arabicPeriod",
      "arabicParenR",
      "arabicParenBoth",
      "romanUcPeriod",
      "romanLcPeriod",
      "alphaLcPeriod",
      "alphaUcPeriod",
      "arabicPlain",
    ])
    .optional(),
  start: z.number().int().min(1).max(32767).optional(),
  indent: z.number().nonnegative().optional(),
  hanging: z.number().nonnegative().optional(),
});
export const appearance = z.strictObject({
  fill: fill.optional(),
  stroke: stroke.nullable().optional(),
  shadow: z
    .strictObject({
      color: paint,
      opacity,
      distance: z.number().nonnegative(),
      direction: z.number(),
      blur: z.number().nonnegative(),
    })
    .nullable()
    .optional(),
  crop: z.strictObject({ left: opacity, right: opacity, top: opacity, bottom: opacity }).optional(),
  scale: z.strictObject({ x: z.number().positive().max(100), y: z.number().positive().max(100) }).optional(),
});
export const tableCell = z.strictObject({
  fill: fill.optional(),
  tableFill: fill.optional(),
  borders: z.partialRecord(z.enum(["top", "right", "bottom", "left", "down", "up"]), stroke.nullable()).optional(),
  width: dimension.optional(),
  height: dimension.optional(),
  align: z.enum(["left", "center", "right", "justify"]).optional(),
  vertical: z.enum(["top", "middle", "bottom"]).optional(),
  direction: direction.optional(),
  options: z
    .partialRecord(z.enum(["firstRow", "lastRow", "firstCol", "lastCol", "bandRow", "bandCol"]), z.boolean())
    .optional(),
});
export const chart = PresentationChartSchema.pick({
  kind: true,
  title: true,
  titleVisible: true,
  legend: true,
  showLabels: true,
  showMajorGridlines: true,
  minimum: true,
  maximum: true,
  majorUnit: true,
  showCategoryAxis: true,
  showValueAxis: true,
  reverseValues: true,
  reverseCategories: true,
  labelContents: true,
  numberFormat: true,
  gapWidth: true,
  overlap: true,
  firstSliceAngle: true,
  blankAs: true,
}).partial();
export type PresentationChartEdit = z.infer<typeof chart>;
export type PresentationTableCellEdit = z.infer<typeof tableCell>;
export type PresentationAppearance = z.infer<typeof appearance>;
export type PresentationListOptions = z.infer<typeof list>;

export function command<T>(schema: z.ZodType<T>, value: unknown): T {
  const result = schema.safeParse(value);
  if (!result.success) throw new DocumentError("InvalidOperation", "Invalid presentation command values.");
  return result.data;
}
export const nativeDirection = { horizontal: "horz", vertical: "eaVert", vertical270: "vert270" };
export function color(value: string): string {
  return value.startsWith("theme:") ? "var(--office-theme-" + value.slice(6) + ")" : value;
}
export type Entries = [string, string][];
export function fillStyles(prefix: string, fill: NonNullable<PresentationAppearance["fill"]>): Entries {
  if (fill.kind === "none") return [[prefix + "-kind", "none"]];
  if (fill.kind === "solid")
    return [
      [prefix + "-kind", "solid"],
      [prefix + "-color", color(fill.color)],
      [prefix + "-alpha", String(fill.opacity ?? 1)],
    ];
  const result: Entries = [
    [prefix + "-kind", "linear"],
    [prefix + "-angle", String(fill.angle)],
    [prefix + "-stop-count", String(fill.stops.length)],
  ];
  fill.stops.forEach((stop, i) => {
    if (i > 0 && stop.position < fill.stops[i - 1]!.position)
      throw new DocumentError("InvalidOperation", "Gradient stops must be ordered.");
    const base = prefix + "-stop-" + i;
    result.push(
      [base + "-position", String(stop.position)],
      [base + "-color", color(stop.color)],
      [base + "-alpha", String(stop.opacity ?? 1)],
    );
  });
  return result;
}
export function lineStyles(prefix: string, stroke: PresentationAppearance["stroke"]): Entries {
  if (!stroke) return [[prefix + "-kind", "none"]];
  return [
    [prefix + "-kind", "solid"],
    [prefix + "-color", color(stroke.color)],
    [prefix + "-width", stroke.width + "pt"],
    [prefix + "-alpha", String(stroke.opacity ?? 1)],
    [prefix + "-dash", stroke.dash ?? "solid"],
  ];
}
