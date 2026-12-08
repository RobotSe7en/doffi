/** Same-session clipboard: identities only; authoritative content stays in Kernel. */
export class PresentationV3ObjectClipboard {
  private snapshot: { sourceChunkId: string; nodeIds: readonly string[]; pasteCount: number; cut: boolean } | undefined;
  copy(sourceChunkId: string, nodeIds: readonly string[], cut = false): void {
    this.snapshot = nodeIds.length ? { sourceChunkId, nodeIds: [...nodeIds], pasteCount: 0, cut } : undefined;
  }
  read(): Readonly<{ sourceChunkId: string; nodeIds: readonly string[]; pasteCount: number; cut: boolean }> | undefined { return this.snapshot; }
  pasted(targetChunkId: string, nodeIds: readonly string[]): void {
    if (!this.snapshot) return;
    this.snapshot = this.snapshot.cut ? { sourceChunkId: targetChunkId, nodeIds: [...nodeIds], pasteCount: 0, cut: false } : { ...this.snapshot, pasteCount: this.snapshot.pasteCount + 1 };
  }
  clear(): void { this.snapshot = undefined; }
}
