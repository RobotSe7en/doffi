import { startPptxCodecWorker } from "@doffi/office";
import type { KernelMessageEndpoint } from "@doffi/core";
startPptxCodecWorker(globalThis as unknown as KernelMessageEndpoint);
