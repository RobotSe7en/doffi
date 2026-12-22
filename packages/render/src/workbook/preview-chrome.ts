export function workbookColumnLabel(column: number): string {
  let label = "";
  for (let value = column + 1; value; value = Math.floor((value - 1) / 26)) label = String.fromCharCode(65 + (value - 1) % 26) + label;
  return label;
}
