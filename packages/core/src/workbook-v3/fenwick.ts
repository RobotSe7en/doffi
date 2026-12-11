/** Delta Fenwick preserves a constant default without allocating per-row objects. */
export class FenwickTree {
    private readonly tree: Float64Array;
    private readonly deltas: Float64Array;
    private implicitSize: number;
    get defaultSize(): number { return this.implicitSize; }
    constructor(readonly length: number, defaultSize: number) {
        if (!Number.isSafeInteger(length) || length < 0 || length > 1048576 || !Number.isFinite(defaultSize) || defaultSize < 0)
            throw new Error("Invalid axis dimensions.");
        this.implicitSize = defaultSize;
        this.tree = new Float64Array(length + 1);
        this.deltas = new Float64Array(length);
    }
    /** Change implicit sizes in place; explicit entries keep their absolute size. */
    setDefaultSize(size: number, fixed: ReadonlySet<number>): void {
        if (!Number.isFinite(size) || size < 0)
            throw new Error("Invalid size.");
        const change = size - this.defaultSize;
        if (change === 0)
            return;
        this.implicitSize = size;
        for (const index of fixed)
            this.set(index, this.get(index) - change);
    }
    get(index: number): number { this.check(index); return this.defaultSize + this.deltas[index]!; }
    set(index: number, size: number): void {
        this.check(index);
        if (!Number.isFinite(size) || size < 0)
            throw new Error("Invalid size.");
        const delta = size - this.get(index);
        if (delta === 0)
            return;
        this.deltas[index] = this.deltas[index]! + delta;
        for (let i = index + 1; i <= this.length; i += i & -i)
            this.tree[i] = this.tree[i]! + delta;
    }
    prefix(end: number): number {
        if (!Number.isInteger(end) || end < 0 || end > this.length)
            throw new Error("Invalid axis endpoint.");
        let sum = end * this.defaultSize;
        for (let i = end; i > 0; i -= i & -i)
            sum += this.tree[i]!;
        return sum;
    }
    indexAt(pixel: number): number {
        if (!Number.isFinite(pixel) || pixel < 0)
            throw new Error("Invalid pixel position.");
        let index = 0, sum = 0, step = 1;
        while (step * 2 <= this.length)
            step *= 2;
        for (; step; step >>>= 1) {
            const next = index + step;
            if (next <= this.length) {
                const value = sum + this.tree[next]! + (next - index) * this.defaultSize;
                if (value <= pixel) {
                    index = next;
                    sum = value;
                }
            }
        }
        return Math.min(index, Math.max(0, this.length - 1));
    }
    private check(i: number): void {
        if (!Number.isInteger(i) || i < 0 || i >= this.length)
            throw new Error("Axis index out of range.");
    }
}
/** Excel character width to CSS pixels with the source maximum digit width. */
export function excelColumnWidthPixels(characters: number, maximumDigitWidth = 7, unit: "characters" | "baseCharacters" = "characters"): number {
    if (!Number.isFinite(characters) || characters < 0 || !Number.isFinite(maximumDigitWidth) || maximumDigitWidth <= 0)
        throw new Error("Invalid Excel width.");
    const stored = unit === "baseCharacters" ? Math.floor((characters * maximumDigitWidth + 5) / maximumDigitWidth * 256) / 256 : characters;
    return Math.floor((256 * stored + Math.floor(128 / maximumDigitWidth)) / 256 * maximumDigitWidth);
}
