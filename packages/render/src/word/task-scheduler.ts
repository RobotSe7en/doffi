/** A real task boundary without nested timer clamping on legacy browsers. */
export class WordTaskScheduler {
  private readonly channel: MessageChannel | undefined;
  private readonly callbacks: (() => void)[] = [];
  private readonly timers = new Map<number, () => void>();
  private readonly idleCallbacks = new Map<number, () => void>();
  constructor(private readonly view: Window) {
    const Channel = (view as unknown as { MessageChannel?: typeof MessageChannel }).MessageChannel;
    if (Channel) {
      this.channel = new Channel();
      this.channel.port1.onmessage = () => this.callbacks.shift()?.();
    }
  }
  post(callback: () => void): void {
    if (this.channel) { this.callbacks.push(callback); this.channel.port2.postMessage(0); }
    else { const timer = this.view.setTimeout(() => { this.timers.delete(timer); callback(); }, 0); this.timers.set(timer, callback); }
  }
  yield(): Promise<void> { return new Promise(resolve => this.post(resolve)); }
  idle(callback: () => void): void {
    if (typeof this.view.requestIdleCallback === "function") {
      const id = this.view.requestIdleCallback(() => { this.idleCallbacks.delete(id); callback(); }, { timeout: 50 });
      this.idleCallbacks.set(id, callback);
    } else {
      const id = this.view.setTimeout(() => { this.timers.delete(id); callback(); }, 16); this.timers.set(id, callback);
    }
  }
  dispose(): void {
    this.channel?.port1.close(); this.channel?.port2.close();
    for (const timer of this.timers.keys()) this.view.clearTimeout(timer);
    const pending = [...this.timers.values()]; this.timers.clear();
    for (const id of this.idleCallbacks.keys()) this.view.cancelIdleCallback(id);
    pending.push(...this.idleCallbacks.values()); this.idleCallbacks.clear();
    // Wake pending checkpoints so their cancellation checks can unwind.
    for (const callback of [...this.callbacks.splice(0), ...pending]) callback();
  }
}
