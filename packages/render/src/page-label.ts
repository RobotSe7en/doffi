import { DocumentError } from "@doffi/core";

export function pageLabel(value: number, format = "decimal"): string {
  if (format === "upperLetter" || format === "lowerLetter") {
    let label = "";
    for (let n = value; n > 0; n = Math.floor((n - 1) / 26))
      label = String.fromCharCode(65 + ((n - 1) % 26)) + label;
    return format === "lowerLetter" ? label.toLowerCase() : label;
  }
  if (format === "upperRoman" || format === "lowerRoman") {
    if (value > 1_000_000)
      throw new DocumentError(
        "ResourceLimitExceeded",
        "Roman page numbering exceeds the rendering budget.",
      );
    let label = "",
      n = value;
    for (const [amount, letters] of [
      [1000, "M"],
      [900, "CM"],
      [500, "D"],
      [400, "CD"],
      [100, "C"],
      [90, "XC"],
      [50, "L"],
      [40, "XL"],
      [10, "X"],
      [9, "IX"],
      [5, "V"],
      [4, "IV"],
      [1, "I"],
    ] as const)
      while (n >= amount) {
        label += letters;
        n -= amount;
      }
    return format === "lowerRoman" ? label.toLowerCase() : label;
  }
  return String(value);
}
