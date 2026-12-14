import { startDocxCodecWorker } from "@doffi/office";
import type { KernelMessageEndpoint } from "@doffi/core";
startDocxCodecWorker(globalThis as unknown as KernelMessageEndpoint);
