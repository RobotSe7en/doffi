import { CellValueType } from "./types.js";
import type { StringInternPool } from "./string-pool.js";
const punctuation = ' !"#$%&()*,./:;?@[\\]^_`{|}~+<=>';
/** The first-party Office sort rules shared semantically with the existing editor:
 * blanks last in either direction, equal errors, NFC text and locale collation. */
export function createColumnarSortComparison(types: Uint8Array, numbers: Float64Array, stringIds: Uint32Array, pool: StringInternPool, locale: string, caseSensitive = false): (a: number, b: number, descending: boolean) => number {
    const collator = new Intl.Collator(locale, { usage: "sort", sensitivity: caseSensitive ? "variant" : "accent", caseFirst: "lower", numeric: false }), rank = [4, 0, 1, 2, 3], parsed = new Map<number, readonly {
        group: number;
        value: string;
    }[]>();
    const parts = (id: number) => {
        let result = parsed.get(id);
        if (result)
            return result;
        result = [...pool.get(id).normalize("NFC").replace(/['-]/g, "")].map(value => ({ group: /[0-9]/.test(value) ? 0 : punctuation.includes(value) ? 1 : 2, value }));
        parsed.set(id, result);
        return result;
    };
    const text = (a: number, b: number) => {
        if (a === b)
            return 0;
        const left = parts(a), right = parts(b);
        for (let i = 0; i < Math.min(left.length, right.length); i++) {
            const x = left[i]!, y = right[i]!, order = x.group - y.group || (x.group === 1 ? punctuation.indexOf(x.value) - punctuation.indexOf(y.value) : x.group === 0 ? x.value.charCodeAt(0) - y.value.charCodeAt(0) : collator.compare(x.value, y.value));
            if (order)
                return order;
        }
        return left.length - right.length || Number(pool.get(a).includes("-")) - Number(pool.get(b).includes("-"));
    };
    return (a, b, descending) => {
        const at = types[a]!, bt = types[b]!;
        if (at === CellValueType.Blank || bt === CellValueType.Blank)
            return Number(at === CellValueType.Blank) - Number(bt === CellValueType.Blank);
        const result = at !== bt ? rank[at]! - rank[bt]! : at === CellValueType.Number || at === CellValueType.Boolean ? numbers[a]! - numbers[b]! : at === CellValueType.String ? text(stringIds[a]!, stringIds[b]!) : 0;
        return descending ? -result : result;
    };
}
