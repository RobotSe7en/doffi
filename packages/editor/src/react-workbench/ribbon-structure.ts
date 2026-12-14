import type { OfficeIconName } from "./icons.js";
/** V1 a0573aac command order and artwork, retained as presentation data only. */
export type RibbonCatalogItem = readonly [
  label: string,
  icon: OfficeIconName,
  command?: string,
];
export type RibbonCatalogColumn =
  | RibbonCatalogItem
  | { readonly stack: readonly RibbonCatalogItem[] }
  | {
      readonly gallery: readonly string[];
      readonly category?: "theme" | "transition" | "pen";
    }
  | { readonly wordIndentSpacing: true };
export type RibbonCatalogSection = readonly [
  title: string,
  ...columns: RibbonCatalogColumn[],
];
export const stack = (...items: RibbonCatalogItem[]): RibbonCatalogColumn => ({
  stack: items,
});
export const gallery = (
  names: readonly string[],
  category: "theme" | "transition" | "pen" = "theme",
): RibbonCatalogColumn => ({ gallery: names, category });

type TabGroups<T> = Readonly<Record<string, Readonly<Record<string, T>>>>;
export interface RibbonBindings {
  readonly commands: Readonly<Record<string, string>>;
  readonly galleries?: TabGroups<string>;
  readonly launchers?: TabGroups<{ readonly id: string; readonly label: string }>;
}
