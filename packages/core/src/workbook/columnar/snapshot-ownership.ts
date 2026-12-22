/** One-use receipt for a full snapshot delivered by transferable storage RPC.
 * Public/inline byte inputs never receive this capability and must be copied.
 * This records transport ownership only; the Tile decoder still validates every
 * header, plane and metadata entry before publishing the snapshot. */
const received = new WeakSet<Uint8Array>();
export function markTransferredWorkbookSnapshot(value: unknown): void {
    if (value instanceof Uint8Array && value.buffer instanceof ArrayBuffer && value.byteOffset === 0 && value.byteLength === value.buffer.byteLength)
        received.add(value);
}
export function takeTransferredWorkbookSnapshot(value: Uint8Array): boolean { return received.delete(value); }
