import { startXlsxCodecWorker } from "@doffi/office";
import type { KernelMessageEndpoint } from "@doffi/core";
startXlsxCodecWorker(globalThis as unknown as KernelMessageEndpoint);
