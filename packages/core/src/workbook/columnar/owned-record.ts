/** Take ownership of plain data leaves at the API boundary. Commands and
 * small records do not need a package codec or a serialized intermediate. */
export function ownWorkbookRecord<T>(value: T): T {
    if (Array.isArray(value)) return value.map(ownWorkbookRecord) as T;
    if (value !== null && typeof value === "object")
        return Object.fromEntries(Object.entries(value).map(([key, item]) => [key, ownWorkbookRecord(item)])) as T;
    return value;
}
export function areaKey(at: { sheetId: string; from: { row: number; column: number }; to: { row: number; column: number } }): string {
    return [at.sheetId, at.from.row, at.from.column, at.to.row, at.to.column].join(".");
}
