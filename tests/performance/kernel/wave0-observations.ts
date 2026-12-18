/** Test-only samples. Heap and resident bytes are sampled high water marks,
 * not estimates of a document's retained size or whole-machine memory. */
export class CollaborationSamples {
  private readonly durations: number[] = [];
  private peakHeap = 0;
  private peakRss = 0;
  add(ms: number): void {
    this.durations.push(ms);
    if (this.durations.length % 20 === 0) {
      const sample = process.memoryUsage();
      this.peakHeap = Math.max(this.peakHeap, sample.heapUsed);
      this.peakRss = Math.max(this.peakRss, sample.rss);
    }
  }
  summary() {
    const p95 = (values: number[]) => values.sort((a, b) => a - b)[Math.ceil(values.length * .95) - 1]!;
    return { samples: this.durations.length, first100P95Ms: p95(this.durations.slice(0, 100)), last100P95Ms: p95(this.durations.slice(-100)),
      p95Ms: p95([...this.durations]), maxMs: Math.max(...this.durations), peakHeapBytes: this.peakHeap, peakRssBytes: this.peakRss };
  }
}
