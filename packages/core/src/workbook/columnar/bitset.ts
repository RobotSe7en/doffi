export class BitSet {
    readonly words: Uint32Array;
    constructor(readonly length: number, words?: Uint32Array) {
        if (!Number.isSafeInteger(length) || length < 0 || length > 1048576 || words && words.length !== Math.ceil(length / 32))
            throw new Error("Invalid bitset length.");
        this.words = words ?? new Uint32Array(Math.ceil(length / 32));
    }
    get(index: number): boolean { this.check(index); return !!(this.words[index >>> 5]! & 1 << (index & 31)); }
    set(index: number, value = true): void { this.check(index); const offset = index >>> 5, mask = 1 << (index & 31); this.words[offset] = value ? this.words[offset]! | mask : this.words[offset]! & ~mask; }
    clear(): void { this.words.fill(0); }
    *indices(): IterableIterator<number> {
        for (let word = 0; word < this.words.length; word++) {
            let bits = this.words[word]!;
            while (bits) {
                const bit = 31 - Math.clz32(bits & -bits), index = word * 32 + bit;
                if (index < this.length)
                    yield index;
                bits = (bits & (bits - 1)) >>> 0;
            }
        }
    }
    private check(i: number): void {
        if (!Number.isInteger(i) || i < 0 || i >= this.length)
            throw new Error("Bitset index out of range.");
    }
}

/** Each filter publication needs at most one copy for all of its readers. */
export class FilterRows extends BitSet {
    private saved: Uint32Array | undefined;
    snapshot(): Uint32Array { return this.saved ??= this.words.slice(); }
    override set(index: number, value = true): void {
        super.set(index, value);
        this.saved = undefined;
    }
    override clear(): void {
        super.clear();
        this.saved = undefined;
    }
}
