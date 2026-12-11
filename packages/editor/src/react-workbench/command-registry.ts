import { DocumentError } from "@doffi/core";
import type {
  WorkbenchCommandState,
  WorkbenchCommandTarget,
  WorkbenchMode,
} from "./contracts.js";
export interface WorkbenchQueueToken {
  readonly generation: number;
  current(): boolean;
  assertCurrent(): void;
}
export interface WorkbenchCommandQueue {
  readonly pending: number;
  run<T>(work: (token: WorkbenchQueueToken) => Promise<T> | T): Promise<T>;
  invalidate(): void;
  settled(): Promise<void>;
  dispose(): void;
}
export function createWorkbenchCommandQueue(
  onChange: () => void = () => {},
): WorkbenchCommandQueue {
  let tail: Promise<unknown> = Promise.resolve(),
    generation = 0,
    pending = 0,
    disposed = false;
  return {
    get pending(): number {
      return pending;
    },
    run<T>(work: (token: WorkbenchQueueToken) => Promise<T> | T): Promise<T> {
      if (disposed)
        return Promise.reject(
          new DocumentError("InvalidOperation", "工作台已卸载。"),
        );
      const at = generation,
        token: WorkbenchQueueToken = {
          generation: at,
          current: () => !disposed && generation === at,
          assertCurrent() {
            if (!this.current())
              throw new DocumentError(
                "InvalidOperation",
                "工作台上下文已切换。",
              );
          },
        };
      pending++;
      const task = tail.then(async () => {
        token.assertCurrent();
        const result = await work(token);
        token.assertCurrent();
        return result;
      });
      const finished = task.finally(() => {
        pending--;
        onChange();
      });
      tail = finished.catch(() => {});
      onChange();
      return finished;
    },
    invalidate(): void {
      generation++;
      onChange();
    },
    async settled(): Promise<void> {
      while (pending) await tail;
    },
    dispose(): void {
      disposed = true;
      generation++;
      onChange();
    },
  };
}
export interface WorkbenchCommandSpec {
  readonly id: string;
  readonly label: string;
  readonly editing?: boolean;
  readonly selection?: boolean;
  readonly enabled?: () => boolean;
  readonly active?: () => boolean | "mixed" | undefined;
  readonly reason?: () => string | undefined;
  /** Preserve the synchronous fullscreen/popup user gesture. */
  readonly immediate?: boolean;
  run(): void | Promise<unknown>;
}
export interface WorkbenchCommandGates {
  readonly mode: WorkbenchMode;
  readonly composing: boolean;
  readonly selection: boolean;
  readonly busy?: boolean;
}
export interface WorkbenchCommandRegistry extends WorkbenchCommandTarget {
  readonly queue: WorkbenchCommandQueue;
  refresh(): void;
  dispose(): void;
}
export function createWorkbenchCommandRegistry(
  specs: readonly WorkbenchCommandSpec[],
  gates: () => WorkbenchCommandGates,
): WorkbenchCommandRegistry {
  const seen = new Set<string>();
  for (const spec of specs) {
    if (seen.has(spec.id))
      throw new DocumentError("InvalidOperation", "重复命令：" + spec.id);
    seen.add(spec.id);
  }
  let immediatePending = false,
    disposed = false,
    snapshot: readonly WorkbenchCommandState[] = [];
  const listeners = new Set<
    (commands: readonly WorkbenchCommandState[]) => void
  >();
  const states = (): readonly WorkbenchCommandState[] => {
    const gate = disposed
      ? { mode: "readonly" as const, composing: false, selection: false }
      : gates();
    return specs.map((spec) => {
      const reason = disposed
        ? "工作台已卸载"
        : gate.composing
          ? "请先完成输入法组合输入"
          : gate.busy || queue.pending || immediatePending
            ? "请等待当前命令完成"
            : spec.editing && gate.mode === "readonly"
              ? "当前为查看模式"
              : spec.selection && !gate.selection
                ? "请先选择内容"
                : spec.enabled && !spec.enabled()
                  ? (spec.reason?.() ?? "当前选区不可用")
                  : undefined;
      const active = disposed ? undefined : spec.active?.();
      return {
        id: spec.id,
        label: spec.label,
        enabled: reason === undefined,
        ...(reason === undefined ? {} : { reason }),
        ...(active === undefined ? {} : { active }),
      };
    });
  };
  const sameCommands = (
    a: readonly WorkbenchCommandState[],
    b: readonly WorkbenchCommandState[],
  ): boolean =>
    a.length === b.length &&
    a.every((command, i) => {
      const previous = b[i]!;
      return (
        command.id === previous.id &&
        command.label === previous.label &&
        command.enabled === previous.enabled &&
        command.active === previous.active &&
        command.reason === previous.reason
      );
    });
  const refresh = (): void => {
    const next = states();
    if (sameCommands(next, snapshot)) return;
    snapshot = next;
    for (const listener of listeners) listener(snapshot);
  };
  const queue = createWorkbenchCommandQueue(refresh);
  refresh();
  return {
    queue,
    refresh,
    commands(): readonly WorkbenchCommandState[] {
      return states();
    },
    executeCommand(id: string): Promise<void> {
      refresh();
      const state = snapshot.find((value) => value.id === id),
        spec = specs.find((value) => value.id === id);
      if (!spec || !state?.enabled)
        return Promise.reject(
          new DocumentError(
            "InvalidOperation",
            state?.reason ?? "未知命令：" + id,
          ),
        );
      if (spec.immediate) {
        immediatePending = true;
        refresh();
        try {
          return Promise.resolve(spec.run())
            .then(() => {})
            .finally(() => {
              immediatePending = false;
              refresh();
            });
        } catch (error) {
          immediatePending = false;
          refresh();
          return Promise.reject(error);
        }
      }
      return queue.run(async () => {
        const gate = gates();
        if (
          disposed ||
          gate.composing ||
          (spec.editing && gate.mode === "readonly")
        )
          throw new DocumentError("InvalidOperation", "命令上下文已失效。");
        await spec.run();
      });
    },
    subscribeCommands(
      listener: (commands: readonly WorkbenchCommandState[]) => void,
    ): () => void {
      refresh();
      listeners.add(listener);
      listener(snapshot);
      return () => {
        listeners.delete(listener);
      };
    },
    dispose(): void {
      disposed = true;
      queue.dispose();
      refresh();
      listeners.clear();
    },
  };
}
