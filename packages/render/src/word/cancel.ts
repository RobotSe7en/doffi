import { DocumentError } from "@doffi/core";
export function wordMeasureCancelled(): DocumentError { return new DocumentError("OperationCancelled", "Word measurement was superseded."); }
/** Stop waiting without pretending that a host-owned store/font provider can
 * abort its underlying read. Its eventual result cannot resume the old DOM job. */
export function abortableWordRead<T>(read: Promise<T>, signal?: AbortSignal): Promise<T> {
  if (!signal) return read;
  if (signal.aborted) { void read.catch(() => {}); return Promise.reject(wordMeasureCancelled()); }
  return new Promise<T>((resolve, reject) => {
    const cleanup = (): void => signal.removeEventListener("abort", abort);
    const abort = (): void => { cleanup(); reject(wordMeasureCancelled()); };
    signal.addEventListener("abort", abort, { once: true });
    read.then(value => { cleanup(); resolve(value); }, error => { cleanup(); reject(error); });
  });
}
