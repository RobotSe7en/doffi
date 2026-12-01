export const MAX_WORKSHEET_ROWS = 1_048_576;
export const MAX_WORKSHEET_COLUMNS = 16_384;

const columnNameCache: string[] = [];

export function columnName(column: number): string {
  if (column >= 0 && column < MAX_WORKSHEET_COLUMNS) {
    const cached = columnNameCache[column];
    if (cached !== undefined) return cached;
  }
  let label = "";
  for (let index = column + 1; index > 0; index = Math.floor((index - 1) / 26)) {
    label = String.fromCharCode(65 + ((index - 1) % 26)) + label;
  }
  if (column >= 0 && column < MAX_WORKSHEET_COLUMNS) {
    columnNameCache[column] = label;
  }
  return label;
}

export function formatA1Coordinate(row: number, column: number, absolute = false): string {
  const marker = absolute ? "$" : "";
  return marker + columnName(column) + marker + (row + 1);
}

/** Parse an A1 address like "$AB$12" into 1-based { row, column }, or undefined on syntax error. */
export function parseA1Address1Based(source: string): { row: number; column: number } | undefined {
  const len = source.length;
  let i = 0;
  if (i < len && source.charCodeAt(i) === 36) i++;
  let column = 0;
  let letters = 0;
  while (i < len) {
    const code = source.charCodeAt(i);
    if (code >= 65 && code <= 90) {
      column = column * 26 + (code - 64);
    } else if (code >= 97 && code <= 122) {
      column = column * 26 + (code - 96);
    } else {
      break;
    }
    letters++;
    if (letters > 3) return undefined;
    i++;
  }
  if (letters === 0) return undefined;
  if (i < len && source.charCodeAt(i) === 36) i++;
  if (i >= len) return undefined;
  const firstDigit = source.charCodeAt(i);
  if (firstDigit < 49 || firstDigit > 57) return undefined;
  let row = firstDigit - 48;
  i++;
  while (i < len) {
    const code = source.charCodeAt(i);
    if (code < 48 || code > 57) return undefined;
    row = row * 10 + (code - 48);
    i++;
  }
  return { row, column };
}
