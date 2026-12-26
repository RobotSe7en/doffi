import { invalid } from "../../document/validation.js";
import { validateKernelValue } from "../../chunk-package/kernel-value.js";
import type { KernelValue } from "../../kernel/types.js";
/** Session-owned pool: IDs are stable and zero is the empty string. */
export class StringInternPool {
    private readonly ids = new Map<string, number>();
    private readonly values: string[] = [];
    constructor(values: readonly string[] = [""]) {
        for (const value of values) {
            if (typeof value !== "string" || value.length > 32767 || this.ids.has(value))
                invalid("Invalid string pool.");
            this.ids.set(value, this.values.length);
            this.values.push(value);
        }
        if (this.values[0] !== "")
            throw new Error("String pool requires empty ID zero.");
    }
    get size(): number { return this.values.length; }
    intern(value: string): number {
        if (typeof value !== "string" || value.length > 32767)
            throw new Error("Invalid string.");
        const existing = this.ids.get(value);
        if (existing !== undefined)
            return existing;
        const id = this.values.length;
        if (id >= 0xffffffff)
            throw new Error("String pool exhausted.");
        this.ids.set(value, id);
        this.values.push(value);
        return id;
    }
    get(id: number): string {
        const result = this.values[id];
        if (result === undefined)
            throw new Error("Unknown string ID.");
        return result;
    }
    snapshot(): readonly string[] { return this.values.slice(); }
}
export class StyleTable {
    private readonly ids = new Map<string, number>();
    private readonly values: KernelValue[] = [];
    constructor(styles: readonly KernelValue[] = [null]) {
        for (const style of styles) {
            const size = this.values.length;
            this.intern(style);
            if (size === this.values.length)
                throw new Error("Duplicate style ID.");
        }
    }
    intern(style: KernelValue): number {
        validateKernelValue(style);
        const owned = ownStyle(style), key = JSON.stringify(owned), existing = this.ids.get(key);
        if (existing !== undefined)
            return existing;
        const id = this.values.length;
        this.ids.set(key, id);
        this.values.push(owned);
        return id;
    }
    get size(): number { return this.values.length; }
    get(id: number): KernelValue {
        if (id >= this.values.length)
            throw new Error("Unknown style ID.");
        return this.values[id]!;
    }
    snapshot(): readonly KernelValue[] { return this.values.slice(); }
}
/** Small validated style records are immutable owned values, never cell planes. */
function ownStyle(value: KernelValue): KernelValue {
    if (value === null || typeof value !== "object")
        return value;
    if (Array.isArray(value))
        return Object.freeze(value.map(ownStyle));
    const result: Record<string, KernelValue> = Object.create(null) as Record<string, KernelValue>;
    for (const key of Object.keys(value).sort())
        result[key] = ownStyle((value as Record<string, KernelValue>)[key]!);
    return Object.freeze(result);
}

/** Stable cold-path identity for a small appearance record. */
export function workbookStyleKey(value: KernelValue): string { return JSON.stringify(ownStyle(value)); }
