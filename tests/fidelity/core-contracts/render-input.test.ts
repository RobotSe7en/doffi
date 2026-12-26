import { expect, it, vi } from "vitest";
import { assembleWorkbookForRender } from "../../../packages/node/src/chunked/assembly.js";
import { renderToPdfPng } from "../../../packages/node/src/chunked/render-pdf-png.js";
import { nativeStore } from "../shared/fixtures.js";
const fixtures = [["xlsx", "xlsx/08-images-shapes.xlsx"], ["pptx", "pptx/07-images.pptx"]] as const;
it.each(fixtures)("rejects oversized %s media pointers before invoking the host range reader or Chromium", async (kind, fixture) => {
    const store = await nativeStore(kind, fixture), styles = await store.readStyles(), tokens = JSON.parse(JSON.stringify(styles.tokens)), shared = tokens[kind === "xlsx" ? "workbook" : "presentation"].data;
    expect(Object.keys(shared.assets).length).toBeGreaterThan(0);
    for (const ref of Object.values(shared.assets) as { byteLength: number }[]) ref.byteLength = 2 * 1024 * 1024;
    await store.writeStyles(tokens, styles.themeCss);
    const read = vi.spyOn(store, "readRange").mockRejectedValue(new Error("Oversized media must never be read")), events: string[] = [];
    try {
        if (kind === "xlsx") await expect(assembleWorkbookForRender(store, { maxBytes: 1024 * 1024 })).rejects.toMatchObject({ code: "ResourceLimitExceeded" });
        await expect(renderToPdfPng(store, { maxInputBytes: 1024 * 1024, onLifecycle: event => events.push(event) })).rejects.toMatchObject({ code: "ResourceLimitExceeded" });
        expect(read).not.toHaveBeenCalled(); expect(events).toEqual([]);
    } finally { read.mockRestore(); }
});
it.each(fixtures)("rejects a truncated host %s media range before opening Chromium", async (kind, fixture) => {
    const store = await nativeStore(kind, fixture), read = vi.spyOn(store, "readRange").mockResolvedValue(new Uint8Array(1)), events: string[] = [];
    try {
        await expect(renderToPdfPng(store, { onLifecycle: event => events.push(event) })).rejects.toMatchObject({ code: "AssetUnavailable" });
        expect(read).toHaveBeenCalled(); expect(events).toEqual([]);
    } finally { read.mockRestore(); }
});
it.each(fixtures)("rejects inconsistent %s media declarations before host reads or Chromium", async (kind, fixture) => {
    const store = await nativeStore(kind, fixture), styles = await store.readStyles(), tokens = JSON.parse(JSON.stringify(styles.tokens));
    const refs = Object.values(tokens[kind === "xlsx" ? "workbook" : "presentation"].data.assets) as {byteLength: number}[];
    refs[0]!.byteLength += 1;
    await store.writeStyles(tokens, styles.themeCss);
    const read = vi.spyOn(store, "readRange"), events: string[] = [];
    try {
        await expect(renderToPdfPng(store, {onLifecycle: event => events.push(event)})).rejects.toMatchObject({code:"InvalidDocument"});
        expect(read).not.toHaveBeenCalled(); expect(events).toEqual([]);
    } finally { read.mockRestore(); }
});
